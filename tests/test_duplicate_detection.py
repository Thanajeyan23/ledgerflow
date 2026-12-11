"""Unit tests for SQLite history repository and duplicate detection rules."""

from pathlib import Path
import pytest
from app.models import GSTR1Record, PDFExtractionResult
from app.repositories.history_repository import HistoryRepository
from app.services.duplicate_service import DuplicateService


@pytest.fixture
def temp_repo(tmp_path):
    db_file = tmp_path / "test_history.db"
    return HistoryRepository(db_path=db_file)


def make_sample_result(filename: str, sha256: str, is_valid: bool = True):
    res = PDFExtractionResult(
        file_path=Path(filename),
        file_name=filename,
        sha256=sha256,
        is_valid=is_valid,
    )
    if is_valid:
        res.records = [
            GSTR1Record("33AAAAK2722N1ZR", "4A", 100.0, 0.0, 5.0, 5.0),
            GSTR1Record("33AAAAK2722N1ZR", "7", 200.0, 0.0, 10.0, 10.0),
        ]
    return res


def test_in_batch_duplicate_detection(temp_repo):
    dup_service = DuplicateService(temp_repo)
    res1 = make_sample_result("file1.pdf", "sha_abc123")
    res2 = make_sample_result("file2.pdf", "sha_abc123")  # Same fingerprint

    batch = [res1, res2]
    dup_service.check_batch_duplicates(batch, "C:/data/dest.xlsx")

    assert res1.duplicate_status == "NEW"
    assert res1.selected_for_import is True

    assert res2.duplicate_status == "IN_BATCH_DUPLICATE"
    assert res2.selected_for_import is False


def test_duplicate_across_sessions_same_workbook(temp_repo, tmp_path):
    dup_service = DuplicateService(temp_repo)
    dest_wb = tmp_path / "Monthly_July.xlsx"

    # Record first import
    temp_repo.record_successful_import(
        batch_id="batch-001",
        pdf_sha256="sha_hash_1",
        original_filename="return1.pdf",
        destination_workbook=dest_wb,
        target_worksheet="Sheet1",
        rows_appended=2,
    )

    # Simulate fresh session
    repo_restart = HistoryRepository(db_path=temp_repo.db_path)
    dup_service_restart = DuplicateService(repo_restart)

    res = make_sample_result("return1.pdf", "sha_hash_1")
    dup_service_restart.check_batch_duplicates([res], dest_wb)

    assert res.duplicate_status == "EXACT_DUPLICATE"
    assert res.selected_for_import is False


def test_same_pdf_different_workbook_warning(temp_repo, tmp_path):
    dup_service = DuplicateService(temp_repo)
    dest_wb1 = tmp_path / "Monthly_July.xlsx"
    dest_wb2 = tmp_path / "Monthly_August.xlsx"

    # Import into workbook 1
    temp_repo.record_successful_import(
        batch_id="batch-001",
        pdf_sha256="sha_hash_shared",
        original_filename="return.pdf",
        destination_workbook=dest_wb1,
        target_worksheet="Sheet1",
        rows_appended=2,
    )

    # Check for workbook 2
    res = make_sample_result("return.pdf", "sha_hash_shared")
    dup_service.check_batch_duplicates([res], dest_wb2)

    assert res.duplicate_status == "CROSS_WORKBOOK_DUPLICATE"
    assert res.selected_for_import is True


def test_same_filename_different_fingerprint(temp_repo, tmp_path):
    dup_service = DuplicateService(temp_repo)
    dest_wb = tmp_path / "Monthly.xlsx"

    temp_repo.record_successful_import(
        batch_id="batch-001",
        pdf_sha256="sha_hash_version1",
        original_filename="return.pdf",
        destination_workbook=dest_wb,
        target_worksheet="Sheet1",
        rows_appended=2,
    )

    # Same filename, different fingerprint (e.g. revised return)
    res = make_sample_result("return.pdf", "sha_hash_version2")
    dup_service.check_batch_duplicates([res], dest_wb)

    assert res.duplicate_status == "NEW"
    assert res.selected_for_import is True


def test_failed_import_not_marked_successful(temp_repo, tmp_path):
    dup_service = DuplicateService(temp_repo)
    dest_wb = tmp_path / "Monthly.xlsx"

    temp_repo.record_failed_import(
        batch_id="batch-err",
        pdf_sha256="sha_failed_pdf",
        original_filename="corrupt.pdf",
        destination_workbook=dest_wb,
        target_worksheet="Sheet1",
        error_message="File corrupt",
    )

    res = make_sample_result("corrupt.pdf", "sha_failed_pdf")
    dup_service.check_batch_duplicates([res], dest_wb)

    # Must NOT be marked as duplicate since past import failed
    assert res.duplicate_status == "NEW"
    assert res.selected_for_import is True
