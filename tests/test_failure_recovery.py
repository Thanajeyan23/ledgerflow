"""Unit tests for failure recovery and pending transaction reconciliation."""

from pathlib import Path
import pytest
from app.repositories.history_repository import HistoryRepository
from app.services.recovery_service import RecoveryService


def test_pending_transaction_reconciliation(tmp_path):
    db_file = tmp_path / "history.db"
    repo = HistoryRepository(db_path=db_file)
    recovery_service = RecoveryService(history_repo=repo)

    # Initially empty
    assert recovery_service.check_and_reconcile_crashes() == []

    # Simulate an incomplete transaction (e.g. app crashed during replacement)
    dest_wb = tmp_path / "Target.xlsx"
    dest_wb.write_text("simulated workbook")
    backup_file = tmp_path / "Target_backup.xlsx"
    backup_file.write_text("simulated backup")

    repo.create_pending_transaction(
        batch_id="batch_crash_test",
        destination_workbook=dest_wb,
        target_worksheet="Sheet1",
        backup_path=backup_file,
        files_info=[{"filename": "crash.pdf", "sha256": "hash_crash"}],
    )

    reconciled = recovery_service.check_and_reconcile_crashes()
    assert len(reconciled) == 1
    assert reconciled[0]["batch_id"] == "batch_crash_test"
    assert reconciled[0]["workbook_exists"] is True
    assert reconciled[0]["backup_exists"] is True

    # Mark completed
    repo.complete_pending_transaction("batch_crash_test")
    assert recovery_service.check_and_reconcile_crashes() == []
