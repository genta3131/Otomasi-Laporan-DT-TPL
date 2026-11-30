"""Konstanta dan konfigurasi aplikasi CSV -> Excel DT."""
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
BASE_DIR = APP_DIR.parent
ASSETS_DIR = APP_DIR / "assets"

TEMPLATE_PATH = BASE_DIR / "DT 26-11-2026.xlsx"
if not TEMPLATE_PATH.exists():
    TEMPLATE_PATH = ASSETS_DIR / "DT 26-11-2026.xlsx"

REFERENCE_PATH = BASE_DIR / "Data_Employee.xlsx"
if not REFERENCE_PATH.exists():
    REFERENCE_PATH = ASSETS_DIR / "Data_Employee.xlsx"
OUTPUT_DIR = APP_DIR / "outputs"

DT_HEADERS = [
    "No", "Tanggal", "Nama Driver/Motoris", "Kode Customer",
    "Nama Customer", "Latitude", "Longitude",
]
DETAIL_HEADERS = [
    "No", "CardCode", "Area", "GPS Status", "GPS Accuracy (m)", "Remarks",
]

REQUIRED_HEADERS = ("CardCode", "Customer", "Confirmed At", "Latitude", "Longitude")
NIK_ALIASES = ("Driver NIK", "NIK")
OPTIONAL_HEADERS = ("Area", "GPS Status", "GPS Accuracy (m)", "Remarks")

DT_COLUMN_WIDTHS = {
    "A": 5.08984375, "B": 11.0, "C": 20.0, "D": 15.54296875,
    "E": 43.1796875, "F": 9.7265625, "G": 11.08984375,
}
DETAIL_COLUMN_WIDTHS = {"A": 6, "B": 16, "C": 10, "D": 36, "E": 18, "F": 30}

MAX_ROWS = 100_000
UNMATCHED_MARKER = "NIK TIDAK DITEMUKAN"

MONTHS = {
    "Jan": 1, "Feb": 2, "Mar": 3, "Apr": 4, "May": 5, "Jun": 6,
    "Jul": 7, "Aug": 8, "Sep": 9, "Oct": 10, "Nov": 11, "Dec": 12,
}
