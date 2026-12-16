"""DT Automation • Windows portable desktop."""
import sys
from datetime import date
from collections import Counter
from pathlib import Path

from PySide6.QtCore import Qt, QThread, Signal, QUrl, QTimer
from PySide6.QtGui import QDesktopServices, QColor
from PySide6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QPushButton, QLabel,
    QTableWidget, QTableWidgetItem, QFileDialog, QMessageBox, QListWidget,
    QListWidgetItem, QComboBox, QAbstractItemView, QHeaderView, QFrame,
)

import config
import dt_report

HOME = Path(sys.executable if getattr(sys, "frozen", False) else __file__).resolve().parent
CHECK = Qt.CheckState.Checked
CLEAR = Qt.CheckState.Unchecked
STYLE = """
QWidget { background:#f1f5f9; color:#18334a; font:10pt 'Segoe UI'; }
QFrame#panel {background:white; border:1px solid #dbe5ee; border-radius:12px;}
QLabel {background:transparent;}
QLabel#title {font-size:23pt; font-weight:700; color:#102b43;}
QLabel#tag {font-size:9pt; font-weight:700; color:#007c71; letter-spacing:1px;}
QLabel#summary {font-size:13pt; font-weight:600;}
QPushButton,QComboBox {background:white; border:1px solid #cad8e4; border-radius:7px; padding:8px 11px;}
QPushButton:hover {background:#e0f3f1; border-color:#42a59b;}
QPushButton#primary {background:#00786d; color:white; font-weight:bold; padding:11px 20px;}
QPushButton#primary:hover {background:#006459;}
QPushButton:disabled,QPushButton#primary:disabled {background:#e3eaf1;color:#8495a6;}
QListWidget,QTableWidget {background:white;alternate-background-color:#f4f8fb;border:0; selection-background-color:#cdece8;selection-color:#153348;}
QListWidget::item {padding:8px 2px;}
QHeaderView::section {background:#e8eff5; color:#38516a; padding:8px; border:0; font-weight:600;}
QTableCornerButton::section {background:#e8eff5;border:0;}
"""


class Task(QThread):
    done = Signal(object, str)

    def __init__(self, fn, parent):
        super().__init__(parent)
        self.fn = fn

    def run(self):
        try:
            self.done.emit(self.fn(), "")
        except Exception as exc:
            self.done.emit(None, str(exc) or type(exc).__name__)


def label(text, name=""):
    widget = QLabel(text)
    widget.setObjectName(name)
    widget.setTextFormat(Qt.TextFormat.PlainText)
    return widget


def button(text, callback, primary=False):
    widget = QPushButton(text)
    if primary:
        widget.setObjectName("primary")
    widget.clicked.connect(callback)
    widget.setCursor(Qt.CursorShape.PointingHandCursor)
    return widget


def panel(layout, stretch=0):
    frame = QFrame()
    frame.setObjectName("panel")
    layout.addWidget(frame, stretch)
    box = QVBoxLayout(frame)
    box.setContentsMargins(16, 16, 16, 16)
    box.setSpacing(10)
    return box


class Window(QWidget):
    def __init__(self, home=HOME):
        super().__init__()
        self.home = Path(home)
        self.setWindowTitle("DT Automation  •  Portable v3")
        self.resize(1140, 730)
        self.setMinimumSize(895, 605)
        self.setAcceptDrops(True)
        self.paths = {}
        self.records = []
        self.selected = []
        self.worker = None
        self.notes = []
        self.last = None
        layout = QVBoxLayout(self)
        layout.setContentsMargins(24, 20, 24, 20)
        layout.setSpacing(12)
        layout.addWidget(label("DT AUTOMATION    /    PORTABLE V3", "tag"))
        layout.addWidget(label("Laporan Delivery Tracking", "title"))
        layout.addWidget(label("Seret CSV tracking dan Excel driver ke jendela ini atau pilih file di bawah."))
        files = QHBoxLayout()
        layout.addLayout(files)
        self.buttons = {}
        for ext, title in [("csv", "Pilih CSV tracking"), ("xlsx", "Pilih Excel driver")]:
            widget = button(title, lambda _, key=ext: self.pick(key))
            self.buttons[ext] = widget
            files.addWidget(widget, 1)
        files.addWidget(button("Baca data", self.load, True))
        body = QHBoxLayout()
        body.setSpacing(14)
        layout.addLayout(body, 1)
        sidebar = panel(body)
        sidebar.parentWidget().setFixedWidth(242)
        sidebar.addWidget(label("TANGGAL PENGIRIMAN", "tag"))
        controls = QHBoxLayout()
        sidebar.addLayout(controls)
        controls.addWidget(button("Semua", lambda: self.range_select(0, self.days.count())))
        controls.addWidget(button("Kosongkan", lambda: self.range_select(0, 0)))
        self.days = QListWidget()
        self.days.itemChanged.connect(self.preview)
        sidebar.addWidget(self.days, 1)
        self.first, self.end = QComboBox(), QComboBox()
        sidebar.addWidget(label("Rentang tanggal"))
        sidebar.addWidget(self.first)
        sidebar.addWidget(self.end)
        sidebar.addWidget(button("Terapkan rentang", self.apply_range))
        content = panel(body, 1)
        self.summary = label("Pratinjau laporan", "summary")
        content.addWidget(self.summary)
        self.table = QTableWidget(0, 7)
        self.table.setHorizontalHeaderLabels(config.DT_HEADERS)
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setAlternatingRowColors(True)
        self.table.setShowGrid(False)
        self.table.verticalHeader().hide()
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.ResizeToContents)
        content.addWidget(self.table, 1)
        self.info = label("Belum ada data. Pilih kedua file lalu klik Baca data.")
        content.addWidget(self.info)
        self.details = button("Lihat catatan", self.show_notes)
        self.details.hide()
        content.addWidget(self.details)
        footer = QHBoxLayout()
        layout.addLayout(footer)
        self.status = label("Pilih lokasi penyimpanan saat mengekspor Excel.")
        self.status.setWordWrap(True)
        self.status.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        footer.addWidget(self.status, 1)
        self.open_folder = button("Buka folder", self.open_directory)
        footer.addWidget(self.open_folder)
        self.open_file = button("Buka hasil", self.open_result)
        self.open_file.hide()
        self.open_folder.hide()
        footer.addWidget(self.open_file)
        self.save = button("Ekspor Excel", self.write, True)
        footer.addWidget(self.save)
        self.save.setEnabled(False)
        for folder in [self.home, self.home / "data"]:
            path = folder / "Data_Employee.xlsx"
            if path.is_file():
                self.set_path(path)
                break

    def set_path(self, path):
        key = path.suffix.lower()[1:]
        self.paths[key] = path
        btn = self.buttons[key]
        btn.setToolTip(str(path))
        name = path.name if len(path.name) <= 29 else path.name[:21] + "…" + path.suffix
        btn.setText(("CSV   /   " if key == "csv" else "Driver   /   ") + name.replace("&", "&&"))
        self.populate(([], []))
        self.status.setText("Klik Baca data setelah kedua file dipilih.")

    def pick(self, key):
        name, _ = QFileDialog.getOpenFileName(self, "Pilih file", str(self.home), f"{key.upper()} (*.{key})")
        if name:
            self.set_path(Path(name))

    def dragEnterEvent(self, event):
        if self.isEnabled() and event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event):
        for url in event.mimeData().urls():
            path = Path(url.toLocalFile())
            if path.is_file() and path.suffix.lower() in (".csv", ".xlsx"):
                self.set_path(path)
        event.acceptProposedAction()

    def run_task(self, fn, callback, message):
        self.status.setText(message)
        self.setEnabled(False)
        self.worker = Task(fn, self)
        self.callback = callback
        self.worker.done.connect(self.finish)
        self.worker.start()

    def finish(self, result, error):
        self.worker.wait()
        self.worker.deleteLater()
        self.worker = None
        self.setEnabled(True)
        if error:
            self.status.setText("Proses gagal. Periksa file dan izin folder.")
            QMessageBox.warning(self, "Gagal memproses laporan", error)
        else:
            self.callback(result)

    def closeEvent(self, event):
        if self.worker:
            event.ignore()
        else:
            event.accept()

    def load(self):
        if len(self.paths) != 2:
            QMessageBox.information(self, "File belum lengkap", "Pilih CSV tracking dan Excel driver.")
            return
        self.populate(([], []))
        paths = self.paths.copy()
        self.run_task(lambda: dt_report.read_report(paths["csv"], paths["xlsx"]),
                      self.populate, "Mencocokkan NIK dan membaca tanggal…")

    def populate(self, result):
        self.records, self.notes = result
        self.open_file.hide()
        self.open_folder.hide()
        self.days.blockSignals(True)
        self.days.clear()
        self.first.clear()
        self.end.clear()
        counts = Counter(dt[1] for dt, _ in self.records)
        for day, count in reversed(list(counts.items())):
            item = QListWidgetItem(f"{day}    ·    {count}")
            item.setData(Qt.ItemDataRole.UserRole, day)
            item.setCheckState(CHECK)
            self.days.addItem(item)
            self.first.addItem(day)
            self.end.addItem(day)
        self.end.setCurrentIndex(len(counts) - 1)
        self.days.blockSignals(False)
        self.preview()
        self.status.setText(f"{len(self.records):,} baris dibaca dari {len(counts)} tanggal.")

    def apply_range(self):
        a, b = sorted((self.first.currentIndex(), self.end.currentIndex()))
        self.range_select(a, b + 1)

    def range_select(self, start, stop):
        self.days.blockSignals(True)
        for i in range(self.days.count()):
            self.days.item(i).setCheckState(CHECK if start <= i < stop else CLEAR)
        self.days.blockSignals(False)
        self.preview()

    def preview(self):
        dates = {self.days.item(i).data(Qt.ItemDataRole.UserRole) for i in range(self.days.count())
                 if self.days.item(i).checkState() == CHECK}
        self.selected = dt_report.select_rows(self.records, dates)
        self.missing = dt_report.missing_ids(self.selected)
        self.open_file.hide()
        self.open_folder.hide()
        self.save.setEnabled(bool(self.selected))
        self.summary.setText(f"{len(self.selected):,} baris    ·    {len(dates)} tanggal")
        self.info.setText(f"Pratinjau maksimal 100 baris   •   {sum(self.missing.values())} baris tanpa driver")
        self.details.setVisible(bool(self.missing or self.notes))
        self.table.setRowCount(min(100, len(self.selected)))
        for i, (row, _) in enumerate(self.selected[:100]):
            for j, value in enumerate([i + 1, *row[1:]]):
                item = QTableWidgetItem(str(value))
                if j == 2 and value == config.UNMATCHED_MARKER:
                    item.setForeground(QColor("#ad4300"))
                self.table.setItem(i, j, item)
        self.status.setText("Ekspor akan menyertakan semua baris pada tanggal terpilih.")

    def show_notes(self):
        lines = [f"NIK {nik or '(kosong)'} — {n} baris" for nik, n in self.missing.items()]
        if self.notes:
            lines.extend(["", "Catatan untuk seluruh CSV", *self.notes])
        box = QMessageBox(self)
        box.setWindowTitle("Validasi data")
        box.setText("Buka rincian untuk melihat catatan dan NIK yang belum cocok.")
        box.setDetailedText("\n".join(lines))
        box.exec()

    def write(self):
        rows = self.selected
        folder = self.last.parent if self.last else self.paths["csv"].parent
        suggested = folder / date.today().strftime("DT %d-%m-%Y.xlsx")
        while True:
            name, _ = QFileDialog.getSaveFileName(
                self, "Simpan Sebagai", str(suggested), "Excel (*.xlsx)",
                options=QFileDialog.Option.DontConfirmOverwrite)
            if not name:
                return
            path = Path(name)
            if path.suffix.lower() != ".xlsx":
                path = Path(name + ".xlsx")
            if path.exists() and any(path.samefile(src) for src in self.paths.values() if src.exists()):
                QMessageBox.warning(self, "File sumber", "Pilih nama lain agar file sumber tetap utuh.")
                continue
            if path.exists():
                answer = QMessageBox.question(
                    self, "Ganti laporan?", f"File {path.name} sudah ada. Timpa file ini?",
                    QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                    QMessageBox.StandardButton.No)
                if answer != QMessageBox.StandardButton.Yes:
                    continue
            break
        self.run_task(lambda: dt_report.export(rows, path), self.saved, "Menulis laporan Excel…")

    def saved(self, path):
        self.last = path
        self.status.setText("Tersimpan di " + str(path))
        self.open_file.show()
        self.open_folder.show()

    def open_directory(self):
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(self.last.parent)))

    def open_result(self):
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(self.last)))


if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setStyleSheet(STYLE)
    window = Window()
    window.show()
    if "--smoke-test" in sys.argv:
        QTimer.singleShot(500, app.quit)
    sys.exit(app.exec())
