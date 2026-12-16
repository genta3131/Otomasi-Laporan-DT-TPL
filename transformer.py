"""Transformasi data CSV menjadi baris Sheet1 (DT) dan sheet Detail."""
import re
from datetime import datetime
from decimal import Decimal, InvalidOperation

try:
    from . import config
    from .csv_reader import ValidationError
    from .driver_lookup import lookup_driver
except ImportError:
    import config
    from csv_reader import ValidationError
    from driver_lookup import lookup_driver


def parse_date(value):
    """Kembalikan (datetime, 'dd Mon yyyy') dari format tanggal yang didukung."""
    text = str(value if value is not None else "").strip()
    match = re.match(
        r"^(\d{1,2})\s+([A-Za-z]{3,})\.?\s+(\d{4})(?:\s*,?\s*(\d{1,2}):(\d{2}))?$",
        text,
    )
    if match:
        day, month_text, year = int(match.group(1)), match.group(2)[:3].title(), int(match.group(3))
        if month_text not in config.MONTHS:
            raise ValueError(f"nama bulan '{match.group(2)}' tidak dikenali")
        moment = datetime(year, config.MONTHS[month_text], day)
        return moment, f"{day:02d} {month_text} {year}"
    match = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T].*)?$", text)
    if match:
        moment = datetime(int(match.group(1)), int(match.group(2)), int(match.group(3)))
        return moment, f"{moment.day:02d} {moment.strftime('%b')} {moment.year}"
    match = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", text)
    if match:
        moment = datetime(int(match.group(3)), int(match.group(2)), int(match.group(1)))
        return moment, f"{moment.day:02d} {moment.strftime('%b')} {moment.year}"
    raise ValueError(f"format tanggal '{text}' tidak dikenali")


def parse_coordinate(value):
    """Ambil nilai derajat desimal apa adanya dari CSV."""
    try:
        number = Decimal(str(value if value is not None else "").strip())
    except (InvalidOperation, ValueError):
        raise ValueError(f"bukan angka: '{value}'")
    return float(number)


def parse_cardcode(value):
    """Kembalikan (nilai, peringatan). Angka murni disimpan sebagai int."""
    text = str(value if value is not None else "").strip()
    if not text:
        raise ValueError("Kode Customer kosong")
    if text.isdigit():
        if len(text) > 1 and text.startswith("0"):
            return text, "diawali nol; disimpan sebagai teks agar tidak hilang"
        return int(text), None
    return text, "bukan angka; disimpan sebagai teks"


def transform(data, nik_header, driver_mapping):
    records = []
    unmatched = []
    warnings = []
    max_date = None

    for index, row in enumerate(data["rows"], start=1):
        record = dict(zip(data["headers"], row))
        line_no = index + 1
        nik_raw = record.get(nik_header, "")
        driver = lookup_driver(nik_raw, driver_mapping)
        if driver is None:
            driver = config.UNMATCHED_MARKER
            unmatched.append({"baris": line_no, "nik": nik_raw})

        try:
            moment, date_text = parse_date(record.get("Confirmed At"))
        except ValueError as exc:
            raise ValidationError(f"Baris {line_no}: Tanggal tidak valid ({exc}).")
        try:
            latitude = parse_coordinate(record.get("Latitude"))
            longitude = parse_coordinate(record.get("Longitude"))
        except ValueError as exc:
            raise ValidationError(f"Baris {line_no}: Koordinat tidak valid ({exc}).")
        try:
            cardcode, note = parse_cardcode(record.get("CardCode"))
        except ValueError as exc:
            raise ValidationError(f"Baris {line_no}: {exc}")
        if note:
            warnings.append(f"Baris {line_no} (Kode Customer {record.get('CardCode')}): {note}.")

        customer = str(record.get("Customer", "")).strip()
        if not customer:
            warnings.append(f"Baris {line_no}: Nama Customer kosong.")

        records.append({
            "moment": moment,
            "nik": nik_raw,
            "dt": [
                index,
                date_text,
                driver,
                cardcode,
                customer,
                latitude,
                longitude,
            ],
            "detail": [
                index,
                record.get("CardCode", ""),
                record.get("Area", ""),
                record.get("GPS Status", ""),
                record.get("GPS Accuracy (m)", ""),
                record.get("Remarks", ""),
            ],
        })
        if max_date is None or moment > max_date:
            max_date = moment

    # Urutkan dari yang terbaru berdasarkan tanggal + jam di CSV.
    # Sort stabil: baris dengan waktu sama mempertahankan urutan aslinya.
    records.sort(key=lambda item: item["moment"], reverse=True)
    dt_rows = []
    detail_rows = []
    for new_index, item in enumerate(records, start=1):
        item["dt"][0] = new_index
        item["detail"][0] = new_index
        dt_rows.append(item["dt"])
        detail_rows.append(item["detail"])

    return {
        "dt_rows": dt_rows,
        "source_niks": [item["nik"] for item in records],
        "detail_rows": detail_rows,
        "unmatched": unmatched,
        "warnings": warnings,
        "max_date": max_date,
        "row_count": len(dt_rows),
    }

