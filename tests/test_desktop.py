import os
from datetime import date
from unittest.mock import patch
import tempfile
import unittest
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
from openpyxl import Workbook, load_workbook
from PySide6.QtWidgets import QApplication
import config
import desktop
import dt_report


class DesktopTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = QApplication.instance() or QApplication([])

    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.home = Path(tmp.name)
        self.driver = self.home / "Data_Employee.xlsx"
        wb = Workbook()
        wb.active.title = "Sheet1"
        wb.active.append(["NIK", "Nama"])
        wb.active.append([1, "Driver Uji"])
        wb.save(self.driver)
        self.csv = self.home / "tracking.csv"
        self.csv.write_text(
            "CardCode,Customer,Driver NIK,Confirmed At,Latitude,Longitude,Remarks\n"
            "001,Contoh,001,01 Jan 2026,-6,106,ok\n"
            "002,=1+1,888,02 Jan 2026,-5,107,=2+2\n", encoding="utf8")
        self.data = dt_report.read_report(self.csv, self.driver)

    def test_filter(self):
        w = desktop.Window(self.home)
        self.addCleanup(w.close)
        self.assertEqual(w.paths["xlsx"], self.driver)
        w.populate(self.data)
        self.assertEqual(w.missing, {"888": 1})
        w.end.setCurrentIndex(0)
        w.apply_range()
        self.assertEqual(w.selected[0][0][2], "Driver Uji")
        self.assertFalse(w.missing)
        w.range_select(0, 0)
        self.assertFalse(w.save.isEnabled())

    def test_excel(self):
        rows = self.data[0]
        path = dt_report.export(rows, self.home / "DT.xlsx")
        other = dt_report.export(rows, self.home / "DT lain.xlsx")
        self.assertNotEqual(path, other)
        wb = load_workbook(path)
        self.assertEqual(wb.sheetnames, ["Sheet1", "Detail"])
        self.assertEqual(wb.active["C2"].value, config.UNMATCHED_MARKER)
        self.assertEqual(wb.active["D2"].value, "002")
        self.assertEqual(wb.active["E2"].data_type, "s")
        self.assertEqual(wb["Detail"]["F2"].data_type, "s")
        self.assertEqual(wb["Detail"].max_column, 6)
        self.assertEqual(wb.active.tables["Table1"].ref, "A1:G3")
        wb.close()

    def test_empty(self):
        with self.assertRaises(ValueError):
            dt_report.export([], self.home)

    def test_save_as(self):
        w = desktop.Window(self.home)
        self.addCleanup(w.close)
        w.set_path(self.csv)
        w.populate(self.data)
        folder = self.home / "Hasil laporan"
        folder.mkdir()
        path = folder / "Pilihan.xlsx"
        with patch.object(desktop.QFileDialog, "getSaveFileName", return_value=("", "")) as dialog:
            w.write()
            self.assertEqual(Path(dialog.call_args.args[2]), self.home / date.today().strftime("DT %d-%m-%Y.xlsx"))
            self.assertIsNone(w.last)
            dialog.return_value = (str(folder / "Pilihan"), "")
            with patch.object(w, "run_task", side_effect=lambda fn, cb, msg: cb(fn())):
                w.write()
            self.assertEqual(w.last, path)
            self.assertTrue(path.is_file())
            self.assertFalse(w.open_folder.isHidden())
            dialog.side_effect = [(str(path), ""), ("", "")]
            with patch.object(desktop.QMessageBox, "question", return_value=desktop.QMessageBox.StandardButton.No):
                w.write()
            self.assertEqual(Path(dialog.call_args.args[2]).parent, folder)
            self.assertIsNone(w.worker)

    def test_failed_export_preserves_old_file(self):
        path = self.home / "lama.xlsx"
        path.write_bytes(b"original")
        with patch.object(Workbook, "save", side_effect=PermissionError):
            with self.assertRaises(PermissionError):
                dt_report.export(self.data[0], path)
        self.assertEqual(path.read_bytes(), b"original")
