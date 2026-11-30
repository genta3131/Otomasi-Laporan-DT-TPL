"""Orkestrasi: CSV -> validasi -> lookup -> transformasi -> file Excel."""
from datetime import datetime

try:
    from . import config, csv_reader, driver_lookup, excel_writer, transformer
    from .csv_reader import ValidationError
except ImportError:
    import config
    import csv_reader
    import driver_lookup
    import excel_writer
    import transformer
    from csv_reader import ValidationError


def process(raw_bytes, reference_bytes=None, reference_path=None, date_filter=None):
    data = csv_reader.read_csv(raw_bytes)
    nik_header = csv_reader.validate_headers(data["headers"])

    selected_dates = None
    if date_filter is not None:
        selected_dates = set(date_filter)
        if not selected_dates:
            raise ValidationError("Pilih minimal satu tanggal.")
        date_index = data["headers"].index("Confirmed At")
        kept = []
        for row in data["rows"]:
            try:
                _, display = transformer.parse_date(row[date_index])
            except ValueError:
                continue
            if display in selected_dates:
                kept.append(row)
        if not kept:
            raise ValidationError("Tidak ada baris yang cocok dengan tanggal yang dipilih.")
        data["rows"] = kept

    if reference_bytes:
        reference = driver_lookup.load_driver_reference_bytes(reference_bytes)
        reference_source = "file driver yang di-upload"
    else:
        reference = driver_lookup.load_driver_reference(reference_path)
        reference_source = "Data_Employee.xlsx (default)"
    if reference["conflicts"]:
        details = "; ".join(
            f"NIK {c['nik']}: {c['nama_pertama']} vs {c['nama_kedua']}"
            for c in reference["conflicts"]
        )
        raise ValidationError(
            "NIK duplikat pada referensi dengan nama Driver berbeda: " + details
        )

    result = transformer.transform(data, nik_header, reference["mapping"])
    result["conflicts"] = reference["conflicts"]
    result["skipped_reference"] = reference["skipped"]

    filename = "DT_" + datetime.now().strftime("%d-%m-%Y") + ".xlsx"
    output_path = config.OUTPUT_DIR / filename
    excel_writer.write_workbook(result["dt_rows"], result["detail_rows"], output_path)

    result["output_name"] = filename
    result["output_path"] = output_path
    result["reference_source"] = reference_source
    result["date_filter"] = sorted(selected_dates) if selected_dates else None
    result["encoding"] = data["encoding"]
    result["delimiter"] = data["delimiter"]
    return result
