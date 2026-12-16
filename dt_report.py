"""Desktop workflow. Keep source files and employee records outside the bundle."""
from collections import Counter
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo

import config
import csv_reader
import driver_lookup
import transformer


def read_report(csv_path, employee_path):
    data = csv_reader.read_csv(Path(csv_path).read_bytes())
    nik = csv_reader.validate_headers(data["headers"])
    if not data["rows"]:
        raise ValueError("CSV hanya berisi judul kolom.")
    ref = driver_lookup.load_driver_reference_bytes(Path(employee_path).read_bytes())
    if ref["conflicts"]:
        raise ValueError("Nama driver berbeda untuk NIK yang sama. Periksa kolom A dan B di Sheet1.")
    if not ref["mapping"]:
        raise ValueError("Tidak ada pasangan NIK dan nama di Sheet1.")
    result = transformer.transform(data, nik, ref["mapping"])
    # Both lists already share the same stable order.
    pairs = [(dt, detail + [raw]) for dt, detail, raw in zip(
        result["dt_rows"], result["detail_rows"], result["source_niks"])]
    return pairs, result["warnings"]


def select_rows(records, dates):
    return [pair for pair in records if pair[0][1] in dates]


def missing_ids(records):
    return Counter(detail[-1] for dt, detail in records if dt[2] == config.UNMATCHED_MARKER)


def export(records, folder):
    if not records:
        raise ValueError("Pilih minimal satu tanggal.")
    wb = Workbook()
    wb.remove(wb.active)
    font = Font(name="Aptos Narrow", size=11)
    for index, (title, headers, widths, end) in enumerate([
        ("Sheet1", config.DT_HEADERS, config.DT_COLUMN_WIDTHS, "G"),
        ("Detail", config.DETAIL_HEADERS, config.DETAIL_COLUMN_WIDTHS, "F"),
    ]):
        sheet = wb.create_sheet(title)
        sheet.append(headers)
        for number, pair in enumerate(records, 1):
            values = pair[index][:len(headers)]
            for col, value in enumerate([number, *values[1:]], 1):
                cell = sheet.cell(number + 1, col, value)
                if isinstance(value, str):
                    cell.data_type = "s"
                cell.font = font
                if index == 0 and col in (3, 5):
                    cell.alignment = Alignment(horizontal="left")
        for key, width in widths.items():
            sheet.column_dimensions[key].width = width
        table = Table(displayName=("Table1", "DetailDT")[index], ref=f"A1:{end}{len(records)+1}")
        table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=False)
        sheet.add_table(table)
    folder = Path(folder)
    folder.mkdir(exist_ok=True, parents=True)
    path = folder / datetime.now().strftime("DT_%d-%m-%Y_%H%M%S_%f.xlsx")
    with path.open("xb") as stream:
        try:
            wb.save(stream)
        except Exception:
            stream.close()
            path.unlink(missing_ok=True)
            raise
    return path
