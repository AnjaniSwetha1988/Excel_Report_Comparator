"""Excel Report Comparator - PySide6 window."""
from pathlib import Path

import pandas as pd
from PySide6.QtGui import QColor
from PySide6.QtWidgets import (
    QAbstractItemView, QComboBox, QFileDialog, QFormLayout, QGroupBox, QHBoxLayout, QLabel, QLineEdit, QMessageBox,
    QPushButton, QTableWidget, QTableWidgetItem, QTabWidget, QVBoxLayout, QWidget,
)

import core
from theme import HeaderBar

MAX_ROWS_SHOWN = 2000  # keep the screen fast; the exported Excel file has everything
STATUS_COLOURS = {core.INCREASE: "#1f7a3a", core.DECREASE: "#b42318", core.TEXT: "#9a6700",
                  core.NEW_VALUE: "#9a6700", core.REMOVED_VALUE: "#9a6700"}
NO_KEY = "(match rows by position)"


def fill_table(table: QTableWidget, df: pd.DataFrame):
    """Show a DataFrame in a QTableWidget (first MAX_ROWS_SHOWN rows)."""
    df = df.head(MAX_ROWS_SHOWN)
    table.clear()
    table.setRowCount(len(df))
    table.setColumnCount(len(df.columns))
    table.setHorizontalHeaderLabels([str(c) for c in df.columns])
    for r, row in enumerate(df.itertuples(index=False)):
        for c, value in enumerate(row):
            text = "" if value is None or (isinstance(value, float) and pd.isna(value)) else (
                f"{value:,.2f}" if isinstance(value, float) else str(value))
            item = QTableWidgetItem(text)
            if df.columns[c] == "Status" and value in STATUS_COLOURS:
                item.setForeground(QColor(STATUS_COLOURS[value]))
            table.setItem(r, c, item)
    table.resizeColumnsToContents()


class MainWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Excel Report Comparator")
        self.resize(1050, 720)
        self.result = None
        root = QVBoxLayout(self)
        root.addWidget(HeaderBar("Excel Report Comparator", "Find what changed between two reports"))

        files = QGroupBox("Reports")
        form = QFormLayout(files)
        self.a_edit, self.b_edit = QLineEdit(), QLineEdit()
        self.a_edit.setPlaceholderText("File A - the original / older report")
        self.b_edit.setPlaceholderText("File B - the new report")
        form.addRow("File A:", self._row(self.a_edit, lambda: self.pick(self.a_edit)))
        form.addRow("File B:", self._row(self.b_edit, lambda: self.pick(self.b_edit)))
        self.key_combo = QComboBox()
        self.key_combo.setEditable(True)
        self.key_combo.addItem(NO_KEY)
        self.key_combo.setToolTip("Pick a column that identifies each row (e.g. Account), or type its name.")
        form.addRow("Key column:", self.key_combo)
        root.addWidget(files)

        buttons = QHBoxLayout()
        self.compare_btn = QPushButton("Compare")
        self.compare_btn.setObjectName("primary")
        self.compare_btn.clicked.connect(self.compare)
        self.export_btn = QPushButton("Export formatted Excel...")
        self.export_btn.setEnabled(False)
        self.export_btn.clicked.connect(self.export)
        buttons.addWidget(self.compare_btn)
        buttons.addWidget(self.export_btn)
        root.addLayout(buttons)

        self.tabs = QTabWidget()
        self.tables = {}
        for name in ("Summary", "Changes", "Added rows", "Deleted rows", "Missing values"):
            t = QTableWidget()
            t.setEditTriggers(QAbstractItemView.NoEditTriggers)
            t.setAlternatingRowColors(True)
            t.verticalHeader().setVisible(False)
            self.tables[name] = t
            self.tabs.addTab(t, name)
        root.addWidget(self.tabs, 1)
        self.status = QLabel("Choose two Excel files and press Compare.")
        self.status.setObjectName("muted")
        self.status.setWordWrap(True)
        root.addWidget(self.status)

    @staticmethod
    def _row(edit, slot):
        w = QWidget()
        h = QHBoxLayout(w)
        h.setContentsMargins(0, 0, 0, 0)
        h.addWidget(edit, 1)
        b = QPushButton("Browse...")
        b.clicked.connect(slot)
        h.addWidget(b)
        return w

    def pick(self, edit):
        path, _ = QFileDialog.getOpenFileName(self, "Choose Excel file", "", "Excel (*.xlsx *.xlsm)")
        if path:
            edit.setText(path)
            self._offer_keys()

    def _offer_keys(self):
        """Fill the key drop-down with columns common to both files."""
        a, b = self.a_edit.text().strip(), self.b_edit.text().strip()
        if not (a and b):
            return
        try:
            cols = core.common_columns(a, b)
        except core.ComparatorError:
            return
        current = self.key_combo.currentText()
        self.key_combo.clear()
        self.key_combo.addItems([NO_KEY] + cols)
        if current in cols:
            self.key_combo.setCurrentText(current)
        elif cols:
            self.key_combo.setCurrentIndex(1)  # first common column is a sensible default

    def compare(self):
        key = self.key_combo.currentText().strip()
        key = None if key in ("", NO_KEY) else key
        try:
            self.result = core.compare_workbooks(self.a_edit.text().strip(), self.b_edit.text().strip(), key)
        except core.ComparatorError as exc:
            QMessageBox.warning(self, "Cannot compare", str(exc))
            return
        except Exception as exc:
            QMessageBox.critical(self, "Unexpected error", f"{type(exc).__name__}: {exc}")
            return
        self.show_result()

    def show_result(self):
        r = self.result
        fill_table(self.tables["Summary"], r.summary())
        for name, attr in (("Changes", "changes"), ("Added rows", "added"),
                           ("Deleted rows", "deleted"), ("Missing values", "missing")):
            df = r.combined(attr)
            fill_table(self.tables[name], df if len(df) else pd.DataFrame({"Result": ["Nothing to report"]}))
            self.tabs.setTabText(self.tabs.indexOf(self.tables[name]), f"{name} ({len(df)})")
        total = r.summary().iloc[-1] if len(r.summary()) else None
        notes = "  ".join(r.notes())
        self.status.setText((f"{int(total['Changed cells'])} changed cell(s), {int(total['Added rows'])} added and "
                             f"{int(total['Deleted rows'])} deleted row(s). " if total is not None else "") + notes)
        self.export_btn.setEnabled(True)

    def export(self):
        out, _ = QFileDialog.getSaveFileName(self, "Save comparison", "Comparison_Result.xlsx", "Excel (*.xlsx)")
        if not out:
            return
        try:
            path = core.export_results(self.result, out)
        except core.ComparatorError as exc:
            QMessageBox.critical(self, "Export failed", str(exc))
            return
        QMessageBox.information(self, "Saved", f"Comparison saved to:\n{Path(path)}")
