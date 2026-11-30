"""Pembaca CSV: deteksi encoding/delimiter, parsing, dan validasi struktur."""
import csv
import io

try:
    from . import config
except ImportError:
    import config


class ValidationError(Exception):
    """Kesalahan input yang bisa ditampilkan langsung ke pengguna."""


ENCODINGS = ("utf-8-sig", "utf-8", "cp1252", "latin-1")
DELIMITERS = (",", ";", "\t", "|")


def decode(raw_bytes):
    for enc in ENCODINGS:
        try:
            return raw_bytes.decode(enc), enc
        except UnicodeDecodeError:
            continue
    raise ValidationError(
        "File CSV tidak dapat dibaca. Encoding yang didukung: UTF-8, UTF-8 BOM, CP1252, Latin-1."
    )


def detect_delimiter(text):
    sample = text[:8192]
    try:
        return csv.Sniffer().sniff(sample, delimiters="".join(DELIMITERS)).delimiter
    except csv.Error:
        first = sample.splitlines()[0] if sample else ""
        counts = {d: first.count(d) for d in DELIMITERS}
        best = max(counts, key=counts.get)
        if counts[best] == 0:
            raise ValidationError(
                "Delimiter CSV tidak terdeteksi. Gunakan koma, titik koma, tab, atau pipe."
            )
        return best


def normalize_header(value):
    return (value or "").replace("\ufeff", "").strip()


def read_csv(raw_bytes):
    if not raw_bytes:
        raise ValidationError("File CSV kosong.")
    text, encoding = decode(raw_bytes)
    delimiter = detect_delimiter(text)
    rows_raw = list(csv.reader(io.StringIO(text), delimiter=delimiter))
    if not rows_raw:
        raise ValidationError("File CSV kosong.")
    headers = [normalize_header(h) for h in rows_raw[0]]
    if not headers or any(not h for h in headers):
        raise ValidationError("Baris header CSV tidak valid atau mengandung kolom kosong.")
    expected = len(headers)
    rows = []
    for line_no, row in enumerate(rows_raw[1:], start=2):
        if len(row) != expected:
            raise ValidationError(
                f"Baris {line_no} memiliki {len(row)} kolom, seharusnya {expected} kolom."
            )
        rows.append(row)
    if len(rows) > config.MAX_ROWS:
        raise ValidationError(
            f"Jumlah baris {len(rows):,} melebihi batas maksimal {config.MAX_ROWS:,}."
        )
    return {
        "headers": headers,
        "rows": rows,
        "encoding": encoding,
        "delimiter": delimiter,
    }


def validate_headers(headers):
    nik_header = next((h for h in config.NIK_ALIASES if h in headers), None)
    if nik_header is None:
        raise ValidationError(
            "Kolom NIK tidak ditemukan. Diperlukan salah satu dari: "
            + ", ".join(config.NIK_ALIASES)
            + "."
        )
    missing = [h for h in config.REQUIRED_HEADERS if h not in headers]
    if missing:
        raise ValidationError("Kolom wajib tidak ditemukan: " + ", ".join(missing) + ".")
    dupes = sorted({h for h in headers if headers.count(h) > 1})
    if dupes:
        raise ValidationError("Nama kolom duplikat: " + ", ".join(dupes) + ".")
    return nik_header
