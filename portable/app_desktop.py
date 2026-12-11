"""Jendela desktop untuk aplikasi CSV -> Excel DT (tanpa browser, tanpa .bat).

Flask tetap dipakai apa adanya (app.py); pywebview hanya membuka jendela native
yang menunjuk ke server lokal di 127.0.0.1 pada port acak.
"""
import socket
import sys
import threading
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))


def _free_port():
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind(("127.0.0.1", 0))
        return sock.getsockname()[1]


def _wait_until_up(port, timeout=10.0):
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            with socket.create_connection(("127.0.0.1", port), timeout=0.5):
                return True
        except OSError:
            time.sleep(0.1)
    return False


def _selftest():
    """Verifikasi cepat saat .exe dijalankan dengan --selftest (tanpa GUI)."""
    import config
    import pipeline

    csv_path = config.ASSETS_DIR / "sample_tracking.csv"
    raw = csv_path.read_bytes()
    res = pipeline.process(raw)
    out = Path(res["output_path"])
    lines = [
        f"APP_DIR={config.APP_DIR}",
        f"TEMPLATE={config.TEMPLATE_PATH} exists={config.TEMPLATE_PATH.exists()}",
        f"REFERENCE={config.REFERENCE_PATH} exists={config.REFERENCE_PATH.exists()}",
        f"OUTPUT={out} exists={out.exists()} rows={res['row_count']}",
    ]
    (config.APP_DIR / "selftest_result.txt").write_text("\n".join(lines), encoding="utf-8")


class Api:
    """API yang dipanggil dari JavaScript lewat window.pywebview.api."""

    def __init__(self):
        self.window = None

    def open_outputs_folder(self):
        import os

        import config

        config.OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
        try:
            os.startfile(str(config.OUTPUT_DIR))  # Windows: buka Explorer
        except OSError:
            return {"ok": False, "error": "Tidak bisa membuka folder."}
        return {"ok": True, "path": str(config.OUTPUT_DIR)}

    def save_excel(self, filename):
        import shutil

        import config

        name = Path(filename).name
        src = config.OUTPUT_DIR / name
        if not src.is_file():
            return {"ok": False, "error": "File hasil tidak ditemukan."}

        import webview

        result = self.window.create_file_dialog(
            webview.FileDialog.SAVE,
            directory=str(config.OUTPUT_DIR),
            save_filename=name,
            file_types=("Excel Workbook (*.xlsx)",),
        )
        if not result:
            return {"ok": False, "canceled": True}

        chosen = result[0] if isinstance(result, (list, tuple)) else result
        dest = Path(chosen)
        if dest.suffix.lower() != ".xlsx":
            dest = dest.with_suffix(".xlsx")
        try:
            shutil.copy2(src, dest)
        except OSError as exc:
            return {"ok": False, "error": str(exc)}
        return {"ok": True, "path": str(dest)}


def main():
    import logging

    logging.getLogger("werkzeug").setLevel(logging.ERROR)

    if "--selftest" in sys.argv:
        _selftest()
        return None

    from app import app as flask_app

    port = _free_port()
    server = threading.Thread(
        target=lambda: flask_app.run(
            host="127.0.0.1", port=port, debug=False, use_reloader=False
        ),
        daemon=True,
    )
    server.start()

    if not _wait_until_up(port):
        raise RuntimeError("Server lokal gagal dijalankan.")

    import webview

    api = Api()
    window = webview.create_window(
        "DT Automation",
        f"http://127.0.0.1:{port}/",
        width=1040,
        height=760,
        min_size=(720, 560),
        js_api=api,
    )
    api.window = window
    webview.start()
    return window


if __name__ == "__main__":
    main()
