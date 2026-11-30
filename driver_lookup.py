"""Pencocokan NIK ke nama Driver dari file referensi."""
import io
import re
import warnings

from openpyxl import load_workbook

try:
    from . import config
    from .csv_reader import ValidationError
except ImportError:
    import config
    from csv_reader import ValidationError


def canonicalize_nik(value):
    """Ubah NIK jadi deretan digit tanpa leading zero. None bila tidak valid."""
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = str(value).strip()
    if not text.isdigit():
        return None
    return str(int(text))


def _collect_from_workbook(wb):
    if "Sheet1" not in wb.sheetnames:
        raise ValidationError("File driver harus memiliki sheet bernama 'Sheet1'.")
    mapping = {}
    conflicts = []
    skipped = []
    for row in wb["Sheet1"].iter_rows(min_row=2, values_only=True):
        raw_nik = row[0] if len(row) > 0 else None
        raw_name = row[1] if len(row) > 1 else None
        canon = canonicalize_nik(raw_nik)
        name = str(raw_name).strip() if raw_name is not None else ""
        if not canon or not name:
            skipped.append({"nik": raw_nik, "nama": name})
            continue
        if canon in mapping and mapping[canon] != name:
            conflicts.append({
                "nik": canon,
                "nama_pertama": mapping[canon],
                "nama_kedua": name,
            })
            continue
        mapping[canon] = name
    return {"mapping": mapping, "conflicts": conflicts, "skipped": skipped}


def _open_workbook(source):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        return load_workbook(source, data_only=True, read_only=True)


def load_driver_reference(path=None):
    wb = _open_workbook(path or config.REFERENCE_PATH)
    try:
        return _collect_from_workbook(wb)
    finally:
        wb.close()


def load_driver_reference_bytes(raw_bytes):
    """Baca referensi driver dari file xlsx yang di-upload."""
    if not raw_bytes:
        raise ValidationError("File driver kosong.")
    try:
        wb = _open_workbook(io.BytesIO(raw_bytes))
    except Exception as exc:
        raise ValidationError(
            "File driver tidak dapat dibaca. Gunakan file .xlsx dengan sheet 'Sheet1' "
            f"dan kolom NIK, Nama, Job Title. Detail: {exc}"
        ) from exc
    try:
        return _collect_from_workbook(wb)
    finally:
        wb.close()


def lookup_driver(nik_raw, mapping):
    canon = canonicalize_nik(nik_raw)
    if canon is None:
        return None
    return mapping.get(canon)
