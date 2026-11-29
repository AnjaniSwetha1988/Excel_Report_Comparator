"""Run this file to start Excel Report Comparator (works in Spyder, VS Code or a terminal)."""
import logging
import sys
from pathlib import Path

# Make sure sibling modules import correctly even when run from an IDE.
sys.path.insert(0, str(Path(__file__).resolve().parent))

from PySide6.QtWidgets import QApplication  # noqa: E402

from gui import MainWindow  # noqa: E402


def setup_logging():
    """Log to the console and to app.log next to this file."""
    log_file = Path(__file__).resolve().parent / "app.log"
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s: %(message)s",
        handlers=[logging.StreamHandler(), logging.FileHandler(log_file, encoding="utf-8")],
        force=True,
    )


def main():
    setup_logging()
    # Spyder keeps a QApplication alive, so reuse it if it exists.
    app = QApplication.instance() or QApplication(sys.argv)
    window = MainWindow()
    window.show()
    app.exec()
    return window


if __name__ == "__main__":
    main()
