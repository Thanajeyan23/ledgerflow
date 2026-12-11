"""Crash-recovery service to reconcile in-flight transactions."""

from pathlib import Path
from typing import Any, Dict, List, Optional

from app.repositories.history_repository import HistoryRepository
from app.utils.logging_config import get_logger

logger = get_logger("recovery_service")


class RecoveryService:
    """Detects and reconciles in-flight transactions from abnormal application terminations."""

    def __init__(self, history_repo: Optional[HistoryRepository] = None):
        self.history_repo = history_repo or HistoryRepository()

    def check_and_reconcile_crashes(self) -> List[Dict[str, Any]]:
        """Check for pending transactions from previous sessions and return summary."""
        pending_list = self.history_repo.get_unresolved_pending_transactions()
        if not pending_list:
            return []

        logger.warning("Found %d unresolved pending transaction(s) from prior session.", len(pending_list))
        reconciled = []

        for tx in pending_list:
            batch_id = tx["batch_id"]
            dest_wb = Path(tx["destination_workbook"])
            backup = Path(tx["backup_path"]) if tx.get("backup_path") else None

            status_info = {
                "batch_id": batch_id,
                "destination_workbook": str(dest_wb),
                "backup_path": str(backup) if backup else None,
                "workbook_exists": dest_wb.exists(),
                "backup_exists": backup.exists() if backup else False,
            }
            logger.info("Pending transaction details: %s", status_info)
            reconciled.append(status_info)

        return reconciled
