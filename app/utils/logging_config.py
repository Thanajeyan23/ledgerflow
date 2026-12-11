"""Diagnostic logging configuration with rotating file handler."""

import logging
import logging.handlers
import sys
from pathlib import Path
from app.utils.path_utils import get_logs_dir


_LOGGER_INITIALIZED = False


def setup_logging(level: int = logging.INFO) -> logging.Logger:
    """Configure rotating file handler and console logger."""
    global _LOGGER_INITIALIZED
    root_logger = logging.getLogger("gst_pdf_excel")
    
    if _LOGGER_INITIALIZED:
        return root_logger

    root_logger.setLevel(level)

    formatter = logging.Formatter(
        "%(asctime)s [%(levelname)s] [%(name)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    # Rotating file handler (5MB per file, keeping 5 backups)
    log_file = get_logs_dir() / "app.log"
    file_handler = logging.handlers.RotatingFileHandler(
        filename=str(log_file),
        maxBytes=5 * 1024 * 1024,
        backupCount=5,
        encoding="utf-8",
    )
    file_handler.setLevel(level)
    file_handler.setFormatter(formatter)
    root_logger.addHandler(file_handler)

    # Console handler
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(level)
    console_handler.setFormatter(formatter)
    root_logger.addHandler(console_handler)

    _LOGGER_INITIALIZED = True
    root_logger.info("Application logging initialized. Log file: %s", log_file)
    return root_logger


def get_logger(name: str) -> logging.Logger:
    """Return child logger under root namespace."""
    if not _LOGGER_INITIALIZED:
        setup_logging()
    return logging.getLogger(f"gst_pdf_excel.{name}")
