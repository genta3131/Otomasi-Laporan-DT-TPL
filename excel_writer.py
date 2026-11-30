"""Penulisan file Excel DT dengan menyalin template (tanpa mengubah file asli)."""
import warnings
from copy import copy

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

try:
    from . import config
except ImportError:
    import config


def write_workbook(dt_rows, detail_rows, output_path):
    # Template memuat slicer yang tidak didukung openpyxl; warning tersebut
    # memang diharapkan dan slicer akan dibuang sesuai keputusan desain.
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        wb = load_workbook(config.TEMPLATE_PATH)

    ws = wb["Sheet1"]
    source_styles = [copy(ws.cell(row=2, column=c)._style) for c in range(1, 8)]
    last_row = len(dt_rows) + 1
    old_last = ws.max_row
    if old_last > last_row:
        ws.delete_rows(last_row + 1, old_last - last_row)

    for row_index, values in enumerate(dt_rows, start=2):
        for col_index, value in enumerate(values, start=1):
            cell = ws.cell(row=row_index, column=col_index)
            cell.value = value
            cell._style = copy(source_styles[col_index - 1])
            if col_index in (6, 7):
                cell.number_format = "General"

    if "Table1" in ws.tables:
        table = ws.tables["Table1"]
        table.ref = f"A1:G{last_row}"
        if getattr(table, "autoFilter", None) is not None:
            table.autoFilter.ref = f"A1:G{last_row}"

    for name in list(wb.defined_names.keys()):
        if name.startswith("Slicer_"):
            del wb.defined_names[name]

    if "Detail" in wb.sheetnames:
        del wb["Detail"]
    detail = wb.create_sheet("Detail")

    thin = Side(style="thin")
    header_font = Font(name="Aptos Narrow", size=11, bold=True, color="FFFFFFFF")
    header_fill = PatternFill(fill_type="solid", fgColor="FF4F81BD")
    header_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    body_font = Font(name="Aptos Narrow", size=11)

    for col_index, title in enumerate(config.DETAIL_HEADERS, start=1):
        cell = detail.cell(row=1, column=col_index, value=title)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = header_border
        cell.alignment = Alignment(vertical="center")

    for row_index, values in enumerate(detail_rows, start=2):
        for col_index, value in enumerate(values, start=1):
            cell = detail.cell(row=row_index, column=col_index, value=value)
            cell.font = body_font

    for column, width in config.DETAIL_COLUMN_WIDTHS.items():
        detail.column_dimensions[column].width = width

    for column, width in config.DT_COLUMN_WIDTHS.items():
        ws.column_dimensions[column].width = width

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    wb.close()
    return output_path
