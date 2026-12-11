"""Unit tests for ImportService orchestration."""

from pathlib import Path
import openpyxl
import pytest
from app.models import GSTR1Record, PDFExtractionResult
from app.repositories.history_repository import HistoryRepository
from app.services.import_service import ImportService


@pytest.fixture
def temp_import_env(tmp_path):
    db_file = tmp_path / "history.db"
    repo = HistoryRepository(db_path=db_file)
    service = ImportService(history_repo=repo)

    # Create destination workbook
    dest_wb = tmp_path / "Monthly_Dest.xlsx"
    wb = openpyxl.Workbook()
    wb.active.title = "GSTR1_Returns"
    wb.save(str(dest_wb))
    wb.close()

    return service, repo, dest_wb


def test_import_service_successful_batch(temp_import_env):
    service, repo, dest_wb = temp_import_env

    # Mock extraction result
    rec1 = GSTR1Record("33AAAAK2722N1ZR", "4A", 1000.0, 0.0, 50.0, 50.0, "doc1.pdf")
    rec2 = GSTR1Record("33AAAAK2722N1ZR", "7", 2000.0, 0.0, 100.0, 100.0, "doc1.pdf")
    res1 = PDFExtractionResult(
        file_path=Path("doc1.pdf"),
        file_name="doc1.pdf",
        sha256="sha_valid_1",
        records=[rec1, rec2],
        gstin="33AAAAK2722N1ZR",
        is_valid=True,
        selected_for_import=True,
    )

    batch_result = service.execute_import(
        destination_workbook=dest_wb,
        target_worksheet="GSTR1_Returns",
        results=[res1],
    )

    assert batch_result.success is True
    assert batch_result.rows_written == 2
    assert "doc1.pdf" in batch_result.imported_files
    assert batch_result.backup_path.exists()

    # Verify history was recorded
    history = repo.find_successful_imports_by_sha256("sha_valid_1")
    assert len(history) == 1
    assert history[0].rows_appended == 2

    # Now run duplicate check on a new batch with same file
    service.check_duplicates([res1], dest_wb)
    assert res1.duplicate_status == "EXACT_DUPLICATE"
    assert res1.selected_for_import is False
