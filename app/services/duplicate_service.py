"""Duplicate detection service across batches and persistent SQLite history."""

from pathlib import Path
from typing import Dict, List, Optional, Set, Union

from app.models import PDFExtractionResult
from app.repositories.history_repository import HistoryRepository
from app.utils.logging_config import get_logger
from app.utils.path_utils import normalize_path

logger = get_logger("duplicate_service")


class DuplicateService:
    """Evaluates batch extraction results against in-batch duplicates and persistent history."""

    def __init__(self, history_repo: Optional[HistoryRepository] = None):
        self.history_repo = history_repo or HistoryRepository()

    def check_batch_duplicates(
        self,
        extraction_results: List[PDFExtractionResult],
        destination_workbook: Union[str, Path],
    ) -> None:
        """Analyze each PDF in the batch for in-batch duplicates and database history.
        
        Mutates each PDFExtractionResult's duplicate_status and selected_for_import.
        
        Rules:
        1. In-batch duplicate: same sha256 within the current selection -> IN_BATCH_DUPLICATE (deselected).
        2. Same sha256 + same destination workbook in history -> EXACT_DUPLICATE (blocked by default, deselected).
        3. Same sha256 + different destination workbook in history -> CROSS_WORKBOOK_DUPLICATE (allowed with warning).
        4. Fresh file -> NEW (selected).
        """
        norm_dest = normalize_path(destination_workbook)
        seen_sha256_in_batch: Set[str] = set()

        for res in extraction_results:
            if not res.is_valid:
                res.duplicate_status = "NEW"
                res.selected_for_import = False
                continue

            sha = res.sha256

            # Rule 1: Check duplicate within the current batch
            if sha in seen_sha256_in_batch:
                res.duplicate_status = "IN_BATCH_DUPLICATE"
                res.selected_for_import = False
                continue

            seen_sha256_in_batch.add(sha)

            # Query database history
            past_imports = self.history_repo.find_successful_imports_by_sha256(sha)

            if not past_imports:
                res.duplicate_status = "NEW"
                res.selected_for_import = True
            else:
                # Check if imported into the exact same normalized destination workbook
                same_dest_matches = [
                    rec for rec in past_imports if rec.destination_workbook == norm_dest
                ]
                if same_dest_matches:
                    res.duplicate_status = "EXACT_DUPLICATE"
                    res.selected_for_import = False
                else:
                    res.duplicate_status = "CROSS_WORKBOOK_DUPLICATE"
                    res.selected_for_import = True
