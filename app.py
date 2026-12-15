"""RowPilot desktop entry point."""

import sys
from collections import Counter
from pathlib import Path

from cleaner import classify, export_book, export_csv, load_batch
from PySide6.QtCore import Qt, QThread, QTimer, Signal
from PySide6.QtGui import QColor, QFont
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QButtonGroup,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

ROOT = Path(__file__).resolve().parent
STYLE = """
QWidget {font-family:"Segoe UI";font-size:14px;color:#203c38;}
QWidget#window {background:#f4f7f6}
QFrame#bar {background:#103c37}
QLabel#logo {color:white;font-size:24px;font-weight:700}
QLabel#kicker {color:#a4d7c6;font-size:12px;font-weight:600;letter-spacing:1px}
QFrame#card,QTableWidget {background:white;border:1px solid #d8e4e0;border-radius:12px}
QLabel#title {font-size:26px;font-weight:700;color:#113e37}
QLabel#caption {font-size:13px;color:#607772}
QLabel#section {font-size:15px;font-weight:700}
QLabel#number {font-size:30px;font-weight:700}
QPushButton,QComboBox,QLineEdit {background:white;border:1px solid #ccdad5;padding:8px 13px;border-radius:7px}
QPushButton {font-weight:600}
QPushButton:hover {background:#eaf6f1}
QPushButton#primary,QPushButton:checked {background:#097361;color:white;border-color:#097361}
QPushButton#primary:hover {background:#0b594f}
QPushButton#demo {background:#22534d;color:white;border-color:#43716a}
QPushButton#demo:hover {background:#31665e}
QPushButton:disabled {color:#91a39b;background:#e7eeeb;border-color:#dde8e4}
QCheckBox {spacing:8px;padding:4px 0px}
QHeaderView::section {background:#e6efec;color:#375951;border:none;padding:10px;font-weight:600;text-align:left}
QTableWidget {alternate-background-color:#f7faf9;selection-background-color:#cdf0e4;selection-color:#16392f}
QTableWidget::item {padding-left:7px}
"""
COLORS = {
    "Ready": "#05745c",
    "Review": "#b65415",
    "Duplicate": "#6554b7",
    "Blank": "#647480",
    "All": "#163c36",
}


def label(text, tag=""):
    w = QLabel(text)
    w.setTextFormat(Qt.TextFormat.PlainText)
    w.setObjectName(tag)
    return w


def button(text, slot, tag=""):
    w = QPushButton(text)
    w.setObjectName(tag)
    w.clicked.connect(slot)
    return w


def box(layout, horizontal=False, tag="", pad=0, stretch=0):
    w = QFrame()
    w.setObjectName(tag)
    inner = (QHBoxLayout if horizontal else QVBoxLayout)(w)
    inner.setContentsMargins(pad, pad, pad, pad)
    inner.setSpacing(12)
    layout.addWidget(w, stretch)
    return inner


class Job(QThread):
    done = Signal(object)
    error = Signal(str)

    def __init__(self, task):
        super().__init__()
        self.task = task

    def run(self):
        try:
            self.done.emit(self.task())
        except Exception as exc:  # noqa: BLE001 - forward any worker failure to the UI thread
            self.error.emit(str(exc) or type(exc).__name__)


class Window(QWidget):
    def __init__(self):
        super().__init__()
        self.setObjectName("window")
        self.setWindowTitle("RowPilot  |  Excel & CSV cleaner")
        self.setStyleSheet(STYLE)
        self.setAcceptDrops(True)
        self.resize(1200, 850)
        self.batch, self.rows, self.job = None, [], None
        self.page = 0
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)
        top = box(root, True, "bar", 15)
        top.setContentsMargins(26, 14, 26, 14)
        top.addWidget(label("RowPilot", "logo"))
        top.addWidget(label("   /   EXCEL + CSV", "kicker"))
        top.addStretch()
        top.addWidget(button("Load demo", self.demo, "demo"))
        top.addWidget(button("+  Open files", self.pick))
        body = box(root, pad=23, stretch=1)
        title = box(body, True)
        title.addWidget(label("Data preparation", "title"))
        title.addStretch()
        self.csv = button("Export CSV", lambda: self.save("csv"))
        self.xlsx = button("Export Excel report", lambda: self.save("xlsx"), "primary")
        title.addWidget(self.csv)
        title.addWidget(self.xlsx)
        self.sources = label(
            "Drop CSV or XLSX files here, or try the built-in demo.", "caption"
        )
        body.addWidget(self.sources)
        metrics = box(body, True)
        self.values = {}
        for name, title in zip(
            COLORS,
            ("Clean rows", "Needs review", "Duplicates", "Blank rows", "Input rows"),
        ):
            tile = box(metrics, tag="card", pad=14, stretch=1)
            tile.setSpacing(3)
            tile.addWidget(label(title, "caption"))
            v = label("0", "number")
            v.setStyleSheet("color:" + COLORS[name])
            self.values[name] = v
            tile.addWidget(v)
        rules = box(body, True, "card", 13)
        rules.addWidget(label("Check ID conflicts", "section"))
        self.key = QComboBox()
        self.key.setMinimumWidth(155)
        self.key.setSizeAdjustPolicy(
            QComboBox.SizeAdjustPolicy.AdjustToMinimumContentsLengthWithIcon
        )
        self.key.currentIndexChanged.connect(self.refresh)
        rules.addWidget(self.key)
        rules.addStretch()
        self.trim, self.dedupe = (
            QCheckBox("Trim whitespace"),
            QCheckBox("Remove exact duplicates"),
        )
        for cb in [self.trim, self.dedupe]:
            cb.setChecked(True)
            cb.toggled.connect(self.refresh)
            rules.addWidget(cb)
        filters = box(body, True)
        self.group = QButtonGroup(self)
        self.buttons = {}
        for k in ["All", "Ready", "Review", "Duplicate", "Blank"]:
            b = button(k, self.filter_rows)
            b.setCheckable(True)
            self.group.addButton(b)
            filters.addWidget(b)
            self.buttons[k] = b
        self.buttons["All"].setChecked(True)
        filters.addStretch()
        self.search = QLineEdit()
        self.search.setPlaceholderText("Search all fields")
        self.search.setClearButtonEnabled(True)
        self.search.setMaximumWidth(265)
        self.search.textChanged.connect(self.filter_rows)
        filters.addWidget(self.search)
        self.table = QTableWidget()
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setAlternatingRowColors(True)
        self.table.setShowGrid(False)
        self.table.verticalHeader().hide()
        self.table.verticalHeader().setDefaultSectionSize(35)
        self.table.horizontalHeader().setDefaultAlignment(
            Qt.AlignmentFlag.AlignLeft | Qt.AlignmentFlag.AlignVCenter
        )
        self.table.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.Interactive
        )
        body.addWidget(self.table, 1)
        bottom = box(body, True)
        self.message = label("Your original files stay unchanged.", "caption")
        self.position = label("", "caption")
        bottom.addWidget(self.message)
        bottom.addStretch()
        bottom.addWidget(self.position)
        self.prev = button("Back", lambda: self.turn(-1))
        self.next = button("Next", lambda: self.turn(1))
        bottom.addWidget(self.prev)
        bottom.addWidget(self.next)
        self.filter_rows()

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls() and self.isEnabled():
            event.acceptProposedAction()

    def dropEvent(self, event):
        paths = [
            Path(url.toLocalFile())
            for url in event.mimeData().urls()
            if url.isLocalFile()
        ]
        if paths:
            self.load(paths)

    def busy(self, task, success, message):
        self.message.setText(message)
        self.setEnabled(False)
        self.job = Job(task)
        self.job.done.connect(success)
        self.job.error.connect(self.failed)
        self.job.finished.connect(self.finished)
        self.job.start()

    def finished(self):
        self.setEnabled(True)

    def failed(self, error):
        self.message.setText("Operation cancelled. Previous results unchanged.")
        QMessageBox.warning(self, "RowPilot", error)

    def closeEvent(self, event):
        if self.job and self.job.isRunning():
            event.ignore()
        else:
            event.accept()

    def pick(self):
        paths = QFileDialog.getOpenFileNames(
            self, "Open a batch", "", "Data (*.csv *.xlsx)"
        )[0]
        if paths:
            self.load(list(map(Path, paths)))

    def demo(self):
        self.load(
            [ROOT / "examples/orders-01.csv", ROOT / "examples/orders-02.xlsx"], True
        )

    def load(self, paths, demo=False):
        self.pending = (paths, demo)
        self.busy(lambda: load_batch(paths), self.loaded, "Reading files…")

    def loaded(self, batch):
        paths, demo = self.pending
        self.batch = batch
        names = "   +   ".join(p.name for p in paths)
        self.sources.setText(
            ("DEMO    /    " if demo else "")
            + ("1 file" if len(paths) == 1 else f"{len(paths)} files")
            + "    ·    "
            + names[:88]
            + ("…" if len(names) > 88 else "")
        )
        self.sources.setToolTip(names)
        self.key.blockSignals(True)
        self.key.clear()
        self.key.addItem("None")
        for col in batch.columns:
            self.key.addItem(col, col)
        self.key.setCurrentIndex(1 if demo else 0)
        self.key.blockSignals(False)
        self.buttons["All"].setChecked(True)
        self.search.clear()
        self.refresh()

    def refresh(self):
        if self.batch is None:
            return
        self.rows = classify(
            self.batch,
            self.key.currentData(),
            self.trim.isChecked(),
            self.dedupe.isChecked(),
        )
        counts = Counter(d.status for d in self.rows)
        counts["All"] = len(self.rows)
        for k, v in self.values.items():
            v.setText(f"{counts[k]:,}")
        self.message.setText(
            "Exports include all ready rows. Excel also includes a full audit."
        )
        self.filter_rows()

    def filter_rows(self):
        needle = self.search.text().casefold()
        mode = self.group.checkedButton().text()
        self.filtered = [
            d
            for d in self.rows
            if (mode == "All" or d.status == mode)
            and (
                not needle
                or needle in " ".join((*d.row.fields, d.row.source, d.note)).casefold()
            )
        ]
        self.page = 0
        self.csv.setEnabled(any(d.status == "Ready" for d in self.rows))
        self.xlsx.setEnabled(bool(self.rows))
        self.turn(0)

    def turn(self, delta):
        self.page += delta
        start = self.page * 100
        rows = self.filtered[start : start + 100]
        t = self.table
        t.setUpdatesEnabled(False)
        headers = [
            "Status",
            *(self.batch.columns if self.batch else []),
            "Check",
            "Source",
            "Row",
        ]
        if t.columnCount() != len(headers):
            t.setColumnCount(len(headers))
            for i, h in enumerate(headers):
                t.setColumnWidth(
                    i,
                    {
                        "Status": 110,
                        "Region": 95,
                        "Units": 75,
                        "Product": 145,
                        "Amount (USD)": 136,
                        "Check": 194,
                        "Source": 160,
                        "Row": 70,
                    }.get(h, 120),
                )
        t.setHorizontalHeaderLabels(headers)
        t.setRowCount(len(rows))
        for i, d in enumerate(rows):
            for j, s in enumerate(
                [d.status, *d.row.fields, d.note, d.row.source, str(d.row.line)]
            ):
                item = QTableWidgetItem(s)
                item.setToolTip(s)
                if j == 0:
                    item.setForeground(QColor(COLORS[d.status]))
                    item.setFont(QFont("Segoe UI", 10, QFont.Weight.DemiBold))
                t.setItem(i, j, item)
        t.scrollToTop()
        t.setUpdatesEnabled(True)
        self.prev.setEnabled(start > 0)
        self.next.setEnabled(start + 100 < len(self.filtered))
        self.position.setText(
            f"{start + 1 if rows else 0}–{start + len(rows)} of {len(self.filtered):,}"
        )

    def save(self, kind):
        path = QFileDialog.getSaveFileName(
            self,
            "Export to a new file",
            "cleaned." + kind,
            f"{kind.upper()} (*.{kind})",
        )[0]
        if path:
            if not path.lower().endswith("." + kind):
                path += "." + kind
            action = export_book if kind == "xlsx" else export_csv
            cols, rows = self.batch.columns, self.rows
            self.busy(lambda: action(path, cols, rows), self.saved, "Exporting…")

    def saved(self, _):
        self.message.setText("Export complete. Original files unchanged.")


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = Window()
    window.show()
    if "--self-test" in sys.argv:
        window.demo()
        if not window.job.wait(15000):
            sys.exit(2)
        app.processEvents()
        sys.exit(0 if len(window.rows) == 257 and window.table.rowCount() == 100 else 1)
    if "--demo" in sys.argv:
        QTimer.singleShot(0, window.demo)
    sys.exit(app.exec())

