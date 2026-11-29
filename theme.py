"""Shared look-and-feel helper (dark by default, with a Dark/Light toggle).

This file is intentionally copied into every project so each app stays
fully independent. Nothing here is project specific.

Usage in a window:
    header = HeaderBar("My App Title")      # title on the left, theme toggle top-right
    layout.addWidget(header)
"""
from PySide6.QtWidgets import QApplication, QHBoxLayout, QLabel, QPushButton, QWidget

PALETTES = {
    "dark": {
        "bg": "#14171c", "panel": "#1c2027", "input": "#242932", "border": "#313845",
        "text": "#e6e9ef", "muted": "#8b94a5", "accent": "#4c8dff", "accent_text": "#ffffff",
        "hover": "#2c3340", "danger": "#e5484d", "ok": "#3fb950", "warn": "#d29922",
    },
    "light": {
        "bg": "#f3f5f9", "panel": "#ffffff", "input": "#f7f8fb", "border": "#d5dae3",
        "text": "#1b2330", "muted": "#667085", "accent": "#2563eb", "accent_text": "#ffffff",
        "hover": "#e8ecf4", "danger": "#d92d20", "ok": "#1a7f37", "warn": "#9a6700",
    },
}


def build_stylesheet(mode: str) -> str:
    """Return a Qt stylesheet string for 'dark' or 'light'."""
    c = PALETTES[mode]
    return f"""
    QWidget {{ background-color: {c['bg']}; color: {c['text']}; font-family: 'Segoe UI', Arial; font-size: 10pt; }}
    QLabel {{ background: transparent; }}
    QLabel#title {{ font-size: 17pt; font-weight: 600; }}
    QLabel#muted {{ color: {c['muted']}; }}
    QGroupBox {{ background-color: {c['panel']}; border: 1px solid {c['border']}; border-radius: 8px;
                 margin-top: 14px; padding: 12px 10px 10px 10px; }}
    QGroupBox::title {{ subcontrol-origin: margin; left: 12px; padding: 0 6px; color: {c['muted']};
                        background-color: {c['bg']}; }}
    QPushButton {{ background-color: {c['input']}; border: 1px solid {c['border']}; border-radius: 6px;
                   padding: 7px 14px; }}
    QPushButton:hover {{ background-color: {c['hover']}; }}
    QPushButton:disabled {{ color: {c['muted']}; }}
    QPushButton#primary {{ background-color: {c['accent']}; color: {c['accent_text']}; border: none; font-weight: 600; }}
    QPushButton#primary:hover {{ background-color: {c['accent']}; }}
    QPushButton#primary:disabled {{ background-color: {c['border']}; color: {c['muted']}; }}
    QPushButton#danger {{ color: {c['danger']}; }}
    QLineEdit, QSpinBox, QDoubleSpinBox, QComboBox, QPlainTextEdit, QTextEdit {{
        background-color: {c['input']}; border: 1px solid {c['border']}; border-radius: 6px; padding: 5px; }}
    QComboBox QAbstractItemView {{ background-color: {c['panel']}; selection-background-color: {c['accent']}; }}
    QListWidget, QTableWidget, QTableView, QTreeWidget {{ background-color: {c['panel']}; border: 1px solid {c['border']};
        border-radius: 6px; alternate-background-color: {c['input']}; gridline-color: {c['border']}; }}
    QListWidget::item:selected, QTableWidget::item:selected, QTreeWidget::item:selected {{
        background-color: {c['accent']}; color: {c['accent_text']}; }}
    QHeaderView::section {{ background-color: {c['input']}; color: {c['muted']}; border: none;
        border-bottom: 1px solid {c['border']}; padding: 6px; }}
    QCheckBox, QRadioButton {{ background: transparent; spacing: 8px; }}
    QCheckBox::indicator, QTableView::indicator, QListView::indicator {{ width: 16px; height: 16px;
        border: 1px solid {c['muted']}; border-radius: 4px; background-color: {c['input']}; }}
    QCheckBox::indicator:checked, QTableView::indicator:checked, QListView::indicator:checked {{
        background-color: {c['accent']}; border-color: {c['accent']}; }}
    QProgressBar {{ background-color: {c['input']}; border: 1px solid {c['border']}; border-radius: 6px;
                    text-align: center; height: 18px; }}
    QProgressBar::chunk {{ background-color: {c['accent']}; border-radius: 5px; }}
    QTabWidget::pane {{ border: 1px solid {c['border']}; border-radius: 6px; }}
    QTabBar::tab {{ background: {c['input']}; padding: 8px 16px; border-top-left-radius: 6px; border-top-right-radius: 6px; }}
    QTabBar::tab:selected {{ background: {c['accent']}; color: {c['accent_text']}; }}
    QScrollBar:vertical {{ background: {c['bg']}; width: 12px; }}
    QScrollBar::handle:vertical {{ background: {c['border']}; border-radius: 5px; min-height: 24px; }}
    QScrollBar::add-line, QScrollBar::sub-line {{ height: 0; width: 0; }}
    QToolTip {{ background-color: {c['panel']}; color: {c['text']}; border: 1px solid {c['border']}; }}
    """


def apply_theme(mode: str) -> None:
    """Apply the theme to the running QApplication."""
    app = QApplication.instance()
    if app is not None:
        app.setStyleSheet(build_stylesheet(mode))


def status_color(kind: str, mode: str = "dark") -> str:
    """Colour for 'ok' / 'warn' / 'danger' text."""
    return PALETTES[mode][kind]


class HeaderBar(QWidget):
    """Title on the left and the Dark/Light toggle button at the top-right."""

    def __init__(self, title: str, subtitle: str = "", default_mode: str = "dark", on_change=None):
        super().__init__()
        self.mode = default_mode
        self.on_change = on_change  # optional callback(mode) for widgets that need to re-colour
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        text = QLabel(title)
        text.setObjectName("title")
        layout.addWidget(text)
        if subtitle:
            sub = QLabel(subtitle)
            sub.setObjectName("muted")
            layout.addWidget(sub)
        layout.addStretch(1)
        self.button = QPushButton()
        self.button.setToolTip("Switch between dark and light theme")
        self.button.clicked.connect(self.toggle)
        layout.addWidget(self.button)  # far right = top-right corner of the window
        self._refresh()

    def _refresh(self) -> None:
        self.button.setText("Light mode" if self.mode == "dark" else "Dark mode")
        apply_theme(self.mode)

    def toggle(self) -> None:
        self.mode = "light" if self.mode == "dark" else "dark"
        self._refresh()
        if self.on_change:
            self.on_change(self.mode)
