"""Antarmuka web untuk konversi CSV -> Excel DT."""
import time
import uuid
from pathlib import Path

from flask import Flask, abort, render_template, request, send_file
from werkzeug.utils import secure_filename

try:
    from . import config, csv_reader, pipeline, transformer
    from .csv_reader import ValidationError
except ImportError:
    import config
    import csv_reader
    import pipeline
    import transformer
    from csv_reader import ValidationError

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 32 * 1024 * 1024

# Data upload sementara untuk alur dua langkah (upload -> pilih tanggal).
_pending = {}
_PENDING_TTL = 3600


def _cleanup_pending():
    now = time.time()
    for token, entry in list(_pending.items()):
        if now - entry["time"] > _PENDING_TTL:
            del _pending[token]


@app.route("/", methods=["GET"])
def index():
    return render_template("index.html")


@app.route("/inspect", methods=["POST"])
def inspect():
    uploaded = request.files.get("csv")
    if uploaded is None or not uploaded.filename:
        return render_template("index.html", error="Pilih file CSV terlebih dahulu."), 400

    try:
        raw = uploaded.read()
        driver_file = request.files.get("driver")
        driver_bytes = driver_file.read() if driver_file and driver_file.filename else None

        data = csv_reader.read_csv(raw)
        csv_reader.validate_headers(data["headers"])
        date_index = data["headers"].index("Confirmed At")

        dates = {}
        invalid = 0
        for row in data["rows"]:
            try:
                moment, display = transformer.parse_date(row[date_index])
            except ValueError:
                invalid += 1
                continue
            if display not in dates:
                dates[display] = {"moment": moment, "count": 0}
            dates[display]["count"] += 1

        if not dates:
            raise ValidationError("Tidak ada tanggal yang valid di kolom Confirmed At.")

        ordered = sorted(dates.items(), key=lambda item: item[1]["moment"])
        date_list = [
            {
                "label": label,
                "count": info["count"],
                "iso": info["moment"].strftime("%Y-%m-%d"),
            }
            for label, info in ordered
        ]
        _cleanup_pending()
        token = uuid.uuid4().hex
        _pending[token] = {
            "csv": raw,
            "driver": driver_bytes,
            "time": time.time(),
            "dates": date_list,
            "total": len(data["rows"]),
            "invalid": invalid,
        }

        return render_template(
            "pilih.html",
            token=token,
            dates=date_list,
            total=len(data["rows"]),
            invalid=invalid,
            selected=[],
            preserve=False,
        )
    except ValidationError as exc:
        return render_template("index.html", error=str(exc)), 400
    except Exception as exc:
        app.logger.exception("Gagal membaca CSV")
        return render_template("index.html", error=f"Gagal membaca CSV: {exc}"), 500


@app.route("/process", methods=["POST"])
def process():
    token = request.form.get("token", "")
    entry = _pending.get(token)
    if entry is None:
        return render_template(
            "index.html", error="Sesi upload sudah berakhir. Silakan upload CSV kembali."
        ), 400

    selected = request.form.getlist("tanggal")
    try:
        result = pipeline.process(
            entry["csv"],
            reference_bytes=entry["driver"],
            date_filter=selected,
        )
        del _pending[token]
        return render_template("index.html", result=result)
    except ValidationError as exc:
        return render_template(
            "pilih.html",
            error=str(exc),
            token=token,
            dates=entry.get("dates", []),
            total=entry.get("total", 0),
            invalid=entry.get("invalid", 0),
            selected=selected,
            preserve=True,
        ), 400
    except Exception as exc:
        app.logger.exception("Gagal memproses CSV")
        return render_template("index.html", error=f"Terjadi kesalahan: {exc}"), 500


@app.route("/download/<name>")
def download(name):
    safe = secure_filename(name)
    if not safe or not safe.lower().endswith(".xlsx"):
        abort(404)
    path = Path(config.OUTPUT_DIR) / safe
    if not path.is_file():
        abort(404)
    return send_file(path, as_attachment=True, download_name=safe)


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)
