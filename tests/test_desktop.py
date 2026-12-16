import os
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
        path = dt_report.export(rows, self.home)
        other = dt_report.export(rows, self.home)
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
