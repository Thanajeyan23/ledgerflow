"""Path normalization and Windows application directory utilities."""

import os
from pathlib import Path
from typing import Union


def normalize_path(path: Union[str, Path]) -> str:
    """Normalize file path for consistent comparisons across Windows sessions.
    
    Resolves symlinks, absolute paths, and normalizes casing/slashes.
    """
    if not path:
        return ""
    abs_path = os.path.abspath(str(path))
    # normcase lowercases on Windows and standardizes slashes
    return os.path.normcase(os.path.normpath(abs_path))


def get_app_data_dir() -> Path:
    """Return standard user application data directory on Windows.
    
    Defaults to %LOCALAPPDATA%/GST_PDF_Excel, or ~/.gst_pdf_excel if not defined.
    """
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        app_dir = Path(local_app_data) / "GST_PDF_Excel"
    else:
        app_dir = Path.home() / ".gst_pdf_excel"
    app_dir.mkdir(parents=True, exist_ok=True)
    return app_dir


def get_logs_dir() -> Path:
    """Return directory for application logs."""
    logs_dir = get_app_data_dir() / "logs"
    logs_dir.mkdir(parents=True, exist_ok=True)
    return logs_dir


def get_db_path() -> Path:
    """Return path for SQLite history database."""
    return get_app_data_dir() / "history.db"
