"""Entry point for GST PDF-to-Excel Desktop Application."""

import sys
from app.gui.main_window import MainWindow
from app.utils.logging_config import setup_logging


def main() -> None:
    """Initialize logging and launch the native desktop application."""
    setup_logging()
    app = MainWindow()
    app.mainloop()


if __name__ == "__main__":
    main()
