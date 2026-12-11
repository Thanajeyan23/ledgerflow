"""Persistent SQLite repository for import history and crash-recovery transactions."""

import json
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

from app.models import HistoryRecord
from app.utils.logging_config import get_logger
from app.utils.path_utils import get_db_path, normalize_path

logger = get_logger("history_repository")


class HistoryRepository:
    """Manages SQLite persistent storage for import history and pending transactions."""

    def __init__(self, db_path: Optional[Union[str, Path]] = None):
        self.db_path = Path(db_path) if db_path else get_db_path()
        self._init_db()

    def _get_connection(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path))
        conn.row_factory = sqlite3.Row
        # Enable WAL mode for reliable concurrency on Windows
        conn.execute("PRAGMA journal_mode=WAL;")
        return conn

    def _init_db(self) -> None:
        """Create database tables and indexes if they do not exist."""
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        with self._get_connection() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS import_history (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    batch_id TEXT NOT NULL,
                    pdf_sha256 TEXT NOT NULL,
                    original_filename TEXT NOT NULL,
                    destination_workbook TEXT NOT NULL,
                    target_worksheet TEXT NOT NULL,
                    import_timestamp TEXT NOT NULL,
                    rows_appended INTEGER NOT NULL,
                    status TEXT NOT NULL,
                    error_message TEXT
                );

                CREATE INDEX IF NOT EXISTS idx_history_sha256 
                ON import_history (pdf_sha256);

                CREATE INDEX IF NOT EXISTS idx_history_sha256_dest 
                ON import_history (pdf_sha256, destination_workbook);

                CREATE INDEX IF NOT EXISTS idx_history_batch 
                ON import_history (batch_id);

                CREATE TABLE IF NOT EXISTS pending_transactions (
                    batch_id TEXT PRIMARY KEY,
                    destination_workbook TEXT NOT NULL,
                    target_worksheet TEXT NOT NULL,
                    backup_path TEXT,
                    files_json TEXT NOT NULL,
                    created_at TEXT NOT NULL,
                    status TEXT NOT NULL
                );
                """
            )

    def record_successful_import(
        self,
        batch_id: str,
        pdf_sha256: str,
        original_filename: str,
        destination_workbook: Union[str, Path],
        target_worksheet: str,
        rows_appended: int,
    ) -> None:
        """Record a successful file import in a transactional write."""
        norm_dest = normalize_path(destination_workbook)
        now_iso = datetime.now().isoformat()
        with self._get_connection() as conn:
            conn.execute(
                """
                INSERT INTO import_history (
                    batch_id, pdf_sha256, original_filename, destination_workbook,
                    target_worksheet, import_timestamp, rows_appended, status
                ) VALUES (?, ?, ?, ?, ?, ?, ?, 'SUCCESS');
                """,
                (
                    batch_id,
                    pdf_sha256,
                    original_filename,
                    norm_dest,
                    target_worksheet,
                    now_iso,
                    rows_appended,
                ),
            )
            conn.commit()

    def record_failed_import(
        self,
        batch_id: str,
        pdf_sha256: str,
        original_filename: str,
        destination_workbook: Union[str, Path],
        target_worksheet: str,
        error_message: str,
    ) -> None:
        """Record a failed import attempt (never marked as SUCCESS)."""
        norm_dest = normalize_path(destination_workbook)
        now_iso = datetime.now().isoformat()
        with self._get_connection() as conn:
            conn.execute(
                """
                INSERT INTO import_history (
                    batch_id, pdf_sha256, original_filename, destination_workbook,
                    target_worksheet, import_timestamp, rows_appended, status, error_message
                ) VALUES (?, ?, ?, ?, ?, ?, 0, 'FAILED', ?);
                """,
                (
                    batch_id,
                    pdf_sha256,
                    original_filename,
                    norm_dest,
                    target_worksheet,
                    now_iso,
                    error_message,
                ),
            )
            conn.commit()

    def find_successful_imports_by_sha256(self, sha256: str) -> List[HistoryRecord]:
        """Look up all successful past imports with this exact SHA-256 fingerprint."""
        with self._get_connection() as conn:
            cursor = conn.execute(
                """
                SELECT * FROM import_history 
                WHERE pdf_sha256 = ? AND status = 'SUCCESS'
                ORDER BY import_timestamp DESC;
                """,
                (sha256,),
            )
            rows = cursor.fetchall()
            return [
                HistoryRecord(
                    id=row["id"],
                    batch_id=row["batch_id"],
                    pdf_sha256=row["pdf_sha256"],
                    original_filename=row["original_filename"],
                    destination_workbook=row["destination_workbook"],
                    target_worksheet=row["target_worksheet"],
                    import_timestamp=row["import_timestamp"],
                    rows_appended=row["rows_appended"],
                    status=row["status"],
                    error_message=row["error_message"],
                )
                for row in rows
            ]

    def create_pending_transaction(
        self,
        batch_id: str,
        destination_workbook: Union[str, Path],
        target_worksheet: str,
        backup_path: Optional[Union[str, Path]],
        files_info: List[Dict[str, Any]],
    ) -> None:
        """Create a pending transaction record before writing to Excel."""
        norm_dest = normalize_path(destination_workbook)
        files_json = json.dumps(files_info)
        now_iso = datetime.now().isoformat()
        backup_str = str(backup_path) if backup_path else None
        with self._get_connection() as conn:
            conn.execute(
                """
                INSERT OR REPLACE INTO pending_transactions (
                    batch_id, destination_workbook, target_worksheet,
                    backup_path, files_json, created_at, status
                ) VALUES (?, ?, ?, ?, ?, ?, 'PENDING');
                """,
                (batch_id, norm_dest, target_worksheet, backup_str, files_json, now_iso),
            )
            conn.commit()

    def complete_pending_transaction(self, batch_id: str) -> None:
        """Mark a pending transaction as COMMITTED."""
        with self._get_connection() as conn:
            conn.execute(
                """
                UPDATE pending_transactions 
                SET status = 'COMMITTED' 
                WHERE batch_id = ?;
                """,
                (batch_id,),
            )
            conn.commit()

    def get_unresolved_pending_transactions(self) -> List[Dict[str, Any]]:
        """Retrieve any pending transactions that never finished committing."""
        with self._get_connection() as conn:
            cursor = conn.execute(
                """
                SELECT * FROM pending_transactions 
                WHERE status = 'PENDING'
                ORDER BY created_at ASC;
                """
            )
            rows = cursor.fetchall()
            return [dict(row) for row in rows]
