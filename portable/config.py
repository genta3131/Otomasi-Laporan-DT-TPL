"""Konstanta dan konfigurasi aplikasi CSV -> Excel DT (versi portable)."""
import sys
from pathlib import Path


def _app_dir():
    """Folder kerja aplikasi.

    Saat di-bundle PyInstaller (--onefile), ``__file__`` menunjuk ke folder
    ekstraksi sementara. Kita pakai folder .exe supaya ``outputs/`` dan
    file override di sebelah .exe tetap dipakai -> portable.
    """
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _bundle_dir():
    """Folder resource yang dibundel di dalam .exe (assets/templates/static)."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)
    return APP_DIR


def _first_existing(*paths):
    for path in paths:
        if path.exists():
            return path
    return paths[-1]


APP_DIR = _app_dir()
BASE_DIR = APP_DIR.parent
BUNDLE_DIR = _bundle_dir()
ASSETS_DIR = BUNDLE_DIR / "assets"

# Prioritas: folder di sebelah .exe -> folder induk -> assets bundel.
TEMPLATE_PATH = _first_existing(
    APP_DIR / "DT 26-11-2026.xlsx",
    BASE_DIR / "DT 26-11-2026.xlsx",
    ASSETS_DIR / "DT 26-11-2026.xlsx",
)
REFERENCE_PATH = _first_existing(
    APP_DIR / "Data_Employee.xlsx",
    BASE_DIR / "Data_Employee.xlsx",
    ASSETS_DIR / "Data_Employee.xlsx",
)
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
