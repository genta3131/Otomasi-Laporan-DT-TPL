"""Pengujian pipeline CSV -> Excel DT."""
import csv
import io
import re
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path

APP_DIR = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(APP_DIR))

from openpyxl import Workbook, load_workbook

import config
import csv_reader
import driver_lookup
import pipeline
import transformer
from csv_reader import ValidationError

REAL_CSV = config.BASE_DIR / "Delivery_Tracking_Tag_Registry (9).csv"
if not REAL_CSV.exists():
    REAL_CSV = config.ASSETS_DIR / "sample_tracking.csv"
HEADER = [
    "CardCode", "Customer", "Area", "Driver NIK", "Confirmed At",
    "GPS Status", "Latitude", "Longitude", "GPS Accuracy (m)", "Remarks",
]


def make_csv(rows, delimiter=",", header=None):
    buffer = io.StringIO(newline="")
    writer = csv.writer(buffer, delimiter=delimiter, quoting=csv.QUOTE_ALL)
    writer.writerow(header or HEADER)
    writer.writerows(rows)
    return buffer.getvalue().encode("utf-8")


def good_row(nik="0032", date="27 Nov 2026, 12:43", card="1100001976"):
    return [card, "RADESA", "BARAT", nik, date, "Koordinat customer tersedia",
            "-6.185136", "106.841467", "21.24 m", "Terkirim"]


class CsvReaderTests(unittest.TestCase):
    def test_read_real_csv(self):
        data = csv_reader.read_csv(REAL_CSV.read_bytes())
        self.assertEqual(data["headers"], HEADER)
        self.assertEqual(len(data["rows"]), 100)
        self.assertIn(data["encoding"], ("utf-8", "utf-8-sig"))
        self.assertEqual(data["delimiter"], ",")
        self.assertEqual(csv_reader.validate_headers(data["headers"]), "Driver NIK")

    def test_semicolon_delimiter(self):
        data = csv_reader.read_csv(make_csv([good_row()], delimiter=";"))
        self.assertEqual(data["delimiter"], ";")
        self.assertEqual(len(data["rows"]), 1)

    def test_missing_required_header(self):
        bad = [h for h in HEADER if h != "Latitude"]
        with self.assertRaises(ValidationError):
            csv_reader.validate_headers(bad)

    def test_nik_alias(self):
        headers = [("NIK" if h == "Driver NIK" else h) for h in HEADER]
        self.assertEqual(csv_reader.validate_headers(headers), "NIK")


class LookupTests(unittest.TestCase):
    def test_reference_mapping(self):
        ref = driver_lookup.load_driver_reference()
        self.assertEqual(ref["mapping"]["32"], "Imam Sudarto")
        self.assertEqual(ref["mapping"]["80"], "Yanto")
        self.assertEqual(ref["mapping"]["1566"], "Robiana")
        self.assertEqual(ref["mapping"]["1729"], "Kuswandi")
        self.assertEqual(ref["mapping"]["1747"], "Sevrial Nurmiansyah")
        self.assertEqual(ref["conflicts"], [])
        self.assertEqual(driver_lookup.lookup_driver("0080", ref["mapping"]), "Yanto")

    def test_conflicting_reference(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "ref.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "Sheet1"
            ws.append(["NIK", "Nama", "Job Title"])
            ws.append([32, "Imam Sudarto", "Delivery Motor"])
            ws.append(["0032", "Yanto", "Helper Delivery"])
            wb.save(path)
            with self.assertRaises(ValidationError):
                pipeline.process(make_csv([good_row()]), reference_path=path)


class TransformTests(unittest.TestCase):
    def test_first_row_values(self):
        data = csv_reader.read_csv(REAL_CSV.read_bytes())
        ref = driver_lookup.load_driver_reference()
        result = transformer.transform(data, "Driver NIK", ref["mapping"])
        self.assertEqual(result["dt_rows"][0], [
            1, "27 Nov 2026", "Imam Sudarto", 1100001976, "RADESA",
            -6.185136, 106.841467,
        ])
        self.assertEqual(result["unmatched"], [])
        self.assertEqual(len(result["dt_rows"]), 100)
        self.assertEqual(len(result["detail_rows"]), 100)

    def test_coordinates_match_csv(self):
        data = csv_reader.read_csv(REAL_CSV.read_bytes())
        ref = driver_lookup.load_driver_reference()
        result = transformer.transform(data, "Driver NIK", ref["mapping"])
        actual = sorted((row[5], row[6]) for row in result["dt_rows"])
        expected = sorted((float(row[6]), float(row[7])) for row in data["rows"])
        self.assertEqual(actual, expected)

    def test_rows_sorted_newest_first(self):
        data = csv_reader.read_csv(REAL_CSV.read_bytes())
        ref = driver_lookup.load_driver_reference()
        result = transformer.transform(data, "Driver NIK", ref["mapping"])
        expected_cards = [
            int(row[0])
            for row in sorted(
                data["rows"],
                key=lambda row: transformer.parse_date(row[4])[0],
                reverse=True,
            )
        ]
        self.assertEqual([row[3] for row in result["dt_rows"]], expected_cards)
        self.assertEqual(
            [row[0] for row in result["dt_rows"]],
            list(range(1, len(result["dt_rows"]) + 1)),
        )
        self.assertEqual(
            [row[0] for row in result["detail_rows"]],
            list(range(1, len(result["detail_rows"]) + 1)),
        )

    def test_unmatched_nik(self):
        data = csv_reader.read_csv(make_csv([good_row(nik="9999")]))
        ref = driver_lookup.load_driver_reference()
        result = transformer.transform(data, "Driver NIK", ref["mapping"])
        self.assertEqual(result["dt_rows"][0][2], config.UNMATCHED_MARKER)
        self.assertEqual(result["unmatched"], [{"baris": 2, "nik": "9999"}])

    def test_date_without_comma(self):
        row = good_row(date="27 Nov 2026 12:43")
        data = csv_reader.read_csv(make_csv([row]))
        ref = driver_lookup.load_driver_reference()
        result = transformer.transform(data, "Driver NIK", ref["mapping"])
        self.assertEqual(result["dt_rows"][0][1], "27 Nov 2026")

    def test_invalid_date(self):
        data = csv_reader.read_csv(make_csv([good_row(date="hari senin")]))
        ref = driver_lookup.load_driver_reference()
        with self.assertRaises(ValidationError):
            transformer.transform(data, "Driver NIK", ref["mapping"])

    def test_invalid_coordinate(self):
        row = good_row()
        row[6] = "abc"
        data = csv_reader.read_csv(make_csv([row]))
        ref = driver_lookup.load_driver_reference()
        with self.assertRaises(ValidationError):
            transformer.transform(data, "Driver NIK", ref["mapping"])


class OutputWorkbookTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.result = pipeline.process(REAL_CSV.read_bytes())
        cls.path = cls.result["output_path"]

    def test_sheets_and_dimensions(self):
        wb = load_workbook(self.path)
        self.assertEqual(wb.sheetnames, ["Sheet1", "Sheet2", "Detail"])
        self.assertEqual((wb["Sheet1"].max_row, wb["Sheet1"].max_column), (101, 7))
        self.assertEqual((wb["Detail"].max_row, wb["Detail"].max_column), (101, 6))
        self.assertEqual(wb["Sheet2"].max_row, 6)
        wb.close()

    def test_content_and_styles(self):
        wb = load_workbook(self.path)
        ws = wb["Sheet1"]
        self.assertEqual([ws.cell(row=1, column=c).value for c in range(1, 8)], config.DT_HEADERS)
        self.assertEqual(ws["B2"].value, "27 Nov 2026")
        self.assertEqual(ws["C2"].value, "Imam Sudarto")
        self.assertEqual(ws["D2"].value, 1100001976)
        self.assertEqual(ws["E2"].value, "RADESA")
        self.assertEqual(ws["F2"].value, -6.185136)
        self.assertEqual(ws["G2"].value, 106.841467)
        self.assertEqual(ws["F2"].number_format, "General")
        self.assertEqual(ws["G2"].number_format, "General")
        self.assertEqual(ws["C2"].font.name, "Aptos Narrow")
        self.assertEqual(ws.tables["Table1"].ref, "A1:G101")
        detail = wb["Detail"]
        self.assertEqual([detail.cell(row=1, column=c).value for c in range(1, 7)],
                         config.DETAIL_HEADERS)
        self.assertEqual(detail["A2"].value, 1)
        self.assertEqual(detail["B2"].value, "1100001976")
        self.assertEqual(detail["D2"].value, "Koordinat customer tidak tersedia")
        wb.close()

    def test_no_unmatched_on_real_csv(self):
        self.assertEqual(self.result["unmatched"], [])
        self.assertEqual(self.result["row_count"], 100)
        self.assertEqual(
            self.result["output_name"],
            "DT_" + datetime.now().strftime("%d-%m-%Y") + ".xlsx",
        )


class UploadedDriverTests(unittest.TestCase):
    @staticmethod
    def driver_bytes(rows):
        wb = Workbook()
        ws = wb.active
        ws.title = "Sheet1"
        ws.append(["NIK", "Nama", "Job Title"])
        for row in rows:
            ws.append(row)
        buffer = io.BytesIO()
        wb.save(buffer)
        return buffer.getvalue()

    def test_uploaded_driver_used(self):
        drivers = self.driver_bytes([
            ["0032", "Imam Sudarto", "Delivery Motor"],
            ["9999", "Driver Tambahan", "Driver Delivery"],
        ])
        result = pipeline.process(make_csv([good_row(nik="9999")]), reference_bytes=drivers)
        self.assertEqual(result["dt_rows"][0][2], "Driver Tambahan")
        self.assertEqual(result["unmatched"], [])
        self.assertEqual(result["reference_source"], "file driver yang di-upload")

    def test_uploaded_driver_overrides_default(self):
        drivers = self.driver_bytes([["0032", "Nama Baru", "Delivery Motor"]])
        result = pipeline.process(make_csv([good_row(nik="0032")]), reference_bytes=drivers)
        self.assertEqual(result["dt_rows"][0][2], "Nama Baru")

    def test_invalid_driver_file(self):
        with self.assertRaises(ValidationError):
            pipeline.process(make_csv([good_row()]), reference_bytes=b"bukan xlsx")


class DateFilterTests(unittest.TestCase):
    def test_filter_only_one_date(self):
        data = csv_reader.read_csv(REAL_CSV.read_bytes())
        counts = {}
        for row in data["rows"]:
            label = transformer.parse_date(row[4])[1]
            counts[label] = counts.get(label, 0) + 1
        target = "27 Nov 2026"
        result = pipeline.process(REAL_CSV.read_bytes(), date_filter=[target])
        self.assertEqual(result["row_count"], counts[target])
        self.assertEqual(result["date_filter"], [target])
        self.assertTrue(all(row[1] == target for row in result["dt_rows"]))

    def test_filter_no_match(self):
        with self.assertRaises(ValidationError):
            pipeline.process(REAL_CSV.read_bytes(), date_filter=["1 Jan 2020"])

    def test_empty_filter_rejected(self):
        with self.assertRaises(ValidationError):
            pipeline.process(REAL_CSV.read_bytes(), date_filter=[])


class WebFlowTests(unittest.TestCase):
    def test_two_step_then_download(self):
        import app as web_app

        client = web_app.app.test_client()
        response = client.post(
            "/inspect",
            data={"csv": (io.BytesIO(REAL_CSV.read_bytes()), "data.csv")},
            content_type="multipart/form-data",
        )
        self.assertEqual(response.status_code, 200)
        html = response.get_data(as_text=True)
        self.assertIn("24 Nov 2026", html)
        self.assertIn("27 Nov 2026", html)
        self.assertIn("Pilih semua", html)
        self.assertIn("Hapus semua", html)
        self.assertIn("Terapkan rentang", html)
        self.assertIn('id="dari"', html)
        self.assertIn('id="sampai"', html)
        self.assertIn('data-date="2026-11-27"', html)
        token = re.search(r'name="token" value="([0-9a-f]+)"', html).group(1)

        rejected = client.post("/process", data={"token": token})
        self.assertEqual(rejected.status_code, 400)
        rejected_html = rejected.get_data(as_text=True)
        self.assertIn("Pilih minimal satu tanggal", rejected_html)
        self.assertIn('name="tanggal"', rejected_html)
        self.assertIn("24 Nov 2026", rejected_html)

        response = client.post("/process", data={"token": token, "tanggal": "27 Nov 2026"})
        self.assertEqual(response.status_code, 200)
        result_html = response.get_data(as_text=True)
        self.assertIn("Tanggal yang diproses: 27 Nov 2026", result_html)
        self.assertIn("DT_" + datetime.now().strftime("%d-%m-%Y") + ".xlsx", result_html)


if __name__ == "__main__":
    unittest.main()
