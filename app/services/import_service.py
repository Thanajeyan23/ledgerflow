"""Orchestration of PDF extraction, validation, duplicate checks, and safe Excel writing."""

import uuid
from datetime import datetime
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple, Union

from app.models import GSTR1Record, ImportBatchResult, PDFExtractionResult
from app.repositories.history_repository import HistoryRepository
from app.services.duplicate_service import DuplicateService
from app.services.excel_writer import safe_append_records
from app.services.pdf_extractor import extract_pdf
from app.utils.logging_config import get_logger

logger = get_logger("import_service")


class ImportService:
    """Coordinates the end-to-end import lifecycle."""

    def __init__(
        self,
        history_repo: Optional[HistoryRepository] = None,
        duplicate_service: Optional[DuplicateService] = None,
    ):
        self.history_repo = history_repo or HistoryRepository()
        self.duplicate_service = duplicate_service or DuplicateService(self.history_repo)

    def extract_batch(
        self,
        pdf_paths: List[Union[str, Path]],
        progress_callback: Optional[Callable[[int, int, str], None]] = None,
    ) -> List[PDFExtractionResult]:
        """Process a list of PDFs through extraction and validation."""
        results: List[PDFExtractionResult] = []
        total = len(pdf_paths)

        for idx, p in enumerate(pdf_paths, start=1):
            path = Path(p)
            if progress_callback:
                progress_callback(idx, total, f"Extracting {path.name}...")

            res = extract_pdf(path)
            results.append(res)

        return results

    def check_duplicates(
        self,
        results: List[PDFExtractionResult],
        destination_workbook: Union[str, Path],
    ) -> None:
        """Evaluate in-batch and persistent database duplicates."""
        self.duplicate_service.check_batch_duplicates(results, destination_workbook)

    def execute_import(
        self,
        destination_workbook: Union[str, Path],
        target_worksheet: str,
        results: List[PDFExtractionResult],
        explicit_mapping: Optional[Dict[str, int]] = None,
        explicit_header_row: Optional[int] = None,
    ) -> ImportBatchResult:
        """Execute the validated import sequence with atomic file updates and SQLite persistence."""
        dest_path = Path(destination_workbook)
        batch_id = f"batch_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}"

        batch_result = ImportBatchResult(
            batch_id=batch_id,
            destination_path=dest_path,
            worksheet_name=target_worksheet,
            total_files=len(results),
            valid_files=sum(1 for r in results if r.is_valid),
        )

        # Categorize duplicate and failed files for final reporting
        for r in results:
            if not r.is_valid:
                batch_result.failed_files.append((r.file_name, r.error_message or "Validation failed"))
            elif not r.selected_for_import:
                if r.duplicate_status in ("EXACT_DUPLICATE", "IN_BATCH_DUPLICATE"):
                    batch_result.duplicate_files.append(r.file_name)

        # Gather records from valid, selected files
        files_to_import: List[PDFExtractionResult] = [
            r for r in results if r.is_valid and r.selected_for_import
        ]

        if not files_to_import:
            batch_result.success = True
            batch_result.error_message = "No valid, non-duplicate files were selected for import."
            return batch_result

        records_to_append: List[GSTR1Record] = []
        for f in files_to_import:
            records_to_append.extend(f.records)

        # Create pending transaction in SQLite before touching filesystem
        files_info = [
            {"filename": f.file_name, "sha256": f.sha256, "records": len(f.records)}
            for f in files_to_import
        ]
        self.history_repo.create_pending_transaction(
            batch_id=batch_id,
            destination_workbook=dest_path,
            target_worksheet=target_worksheet,
            backup_path=None,
            files_info=files_info,
        )

        # Safe Excel write
        success, message, backup_path = safe_append_records(
            workbook_path=dest_path,
            sheet_name=target_worksheet,
            records=records_to_append,
            explicit_mapping=explicit_mapping,
            explicit_header_row=explicit_header_row,
        )

        batch_result.backup_path = backup_path

        if not success:
            logger.error("Batch %s failed during Excel append: %s", batch_id, message)
            batch_result.success = False
            batch_result.error_message = message

            # Record failed attempts in SQLite history
            for f in files_to_import:
                self.history_repo.record_failed_import(
                    batch_id=batch_id,
                    pdf_sha256=f.sha256,
                    original_filename=f.file_name,
                    destination_workbook=dest_path,
                    target_worksheet=target_worksheet,
                    error_message=message,
                )
            return batch_result

        # Success: commit records to SQLite import history
        try:
            for f in files_to_import:
                self.history_repo.record_successful_import(
                    batch_id=batch_id,
                    pdf_sha256=f.sha256,
                    original_filename=f.file_name,
                    destination_workbook=dest_path,
                    target_worksheet=target_worksheet,
                    rows_appended=len(f.records),
                )
                batch_result.imported_files.append(f.file_name)

            self.history_repo.complete_pending_transaction(batch_id)
            batch_result.rows_written = len(records_to_append)
            batch_result.success = True
            logger.info("Batch %s committed successfully. Appended %d rows.", batch_id, batch_result.rows_written)
        except Exception as exc:
            logger.exception("Failed to commit history for batch %s", batch_id)
            batch_result.success = False
            batch_result.error_message = f"Excel was updated, but database history recording failed: {exc}"

        return batch_result
