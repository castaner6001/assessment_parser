"""
Assessment Parser — app.py
==========================
Local Flask web app wrapping four assessment PDF parsers.
Works both in development (python app.py) and when bundled
with PyInstaller into a standalone .exe / .app.
"""

import io
import os
import sys
import tempfile
import traceback
import threading
import webbrowser

from flask import Flask, request, send_file, jsonify, render_template


# ── Resource-path helper (handles PyInstaller bundle) ─────────────────────────

def _res(relative: str) -> str:
    """Resolve a path relative to the app root, whether frozen or not."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, relative)


# ── Parser imports ─────────────────────────────────────────────────────────────
# Parsers live next to app.py in both dev and bundled modes.
# In PyInstaller one-file mode they're extracted to _MEIPASS at runtime.

sys.path.insert(0, _res("."))

from tabe_parser import run_tabe                    # noqa: E402
from clas_e_parser import run_clas_e                # noqa: E402
from star_math_parser import run_star_math          # noqa: E402
from star_reading_parser import run_star_reading    # noqa: E402

# ── Flask setup ───────────────────────────────────────────────────────────────

app = Flask(__name__, template_folder=_res("templates"))
app.config["MAX_CONTENT_LENGTH"] = 500 * 1024 * 1024  # 500 MB


# ── Helpers ───────────────────────────────────────────────────────────────────

def _save_pdfs(files, dest_dir: str) -> int:
    count = 0
    for f in files:
        if f and f.filename.lower().endswith(".pdf"):
            f.save(os.path.join(dest_dir, os.path.basename(f.filename)))
            count += 1
    return count


def _xlsx_bytes(path: str) -> bytes:
    with open(path, "rb") as fh:
        return fh.read()


# ── Routes ────────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/run/tabe", methods=["POST"])
def api_tabe():
    files = request.files.getlist("files")
    if not any(f.filename for f in files):
        return jsonify({"error": "No PDF files uploaded."}), 400
    with tempfile.TemporaryDirectory() as tmp:
        inp = os.path.join(tmp, "in"); os.makedirs(inp)
        if _save_pdfs(files, inp) == 0:
            return jsonify({"error": "No .pdf files found in the upload."}), 400
        out = os.path.join(tmp, "tabe_output.xlsx")
        try:
            run_tabe(inp, out)
            data = _xlsx_bytes(out)
        except Exception as e:
            return jsonify({"error": str(e), "detail": traceback.format_exc()}), 500
    return send_file(io.BytesIO(data),
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="tabe_output.xlsx")


@app.route("/api/run/clas_e", methods=["POST"])
def api_clas_e():
    files = request.files.getlist("files")
    if not any(f.filename for f in files):
        return jsonify({"error": "No PDF files uploaded."}), 400
    with tempfile.TemporaryDirectory() as tmp:
        inp = os.path.join(tmp, "in"); os.makedirs(inp)
        if _save_pdfs(files, inp) == 0:
            return jsonify({"error": "No .pdf files found in the upload."}), 400
        out = os.path.join(tmp, "clas_e_output.xlsx")
        try:
            run_clas_e(inp, out)
            data = _xlsx_bytes(out)
        except Exception as e:
            return jsonify({"error": str(e), "detail": traceback.format_exc()}), 500
    return send_file(io.BytesIO(data),
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="clas_e_output.xlsx")


@app.route("/api/run/star_math", methods=["POST"])
def api_star_math():
    ind = request.files.get("individual_pdf")
    summ = request.files.get("summary_pdf")
    if not ind or not ind.filename:
        return jsonify({"error": "Individual PDF is required."}), 400
    if not summ or not summ.filename:
        return jsonify({"error": "Summary PDF is required."}), 400
    with tempfile.TemporaryDirectory() as tmp:
        ip = os.path.join(tmp, "individual.pdf"); ind.save(ip)
        sp = os.path.join(tmp, "summary.pdf");    summ.save(sp)
        out = os.path.join(tmp, "star_math_output.xlsx")
        try:
            run_star_math(ip, sp, out)
            data = _xlsx_bytes(out)
        except Exception as e:
            return jsonify({"error": str(e), "detail": traceback.format_exc()}), 500
    return send_file(io.BytesIO(data),
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="star_math_output.xlsx")


@app.route("/api/run/star_reading", methods=["POST"])
def api_star_reading():
    ind = request.files.get("individual_pdf")
    summ = request.files.get("summary_pdf")
    if not ind or not ind.filename:
        return jsonify({"error": "Individual PDF is required."}), 400
    if not summ or not summ.filename:
        return jsonify({"error": "Summary PDF is required."}), 400
    with tempfile.TemporaryDirectory() as tmp:
        ip = os.path.join(tmp, "individual.pdf"); ind.save(ip)
        sp = os.path.join(tmp, "summary.pdf");    summ.save(sp)
        out = os.path.join(tmp, "star_reading_output.xlsx")
        try:
            run_star_reading(ip, sp, out)
            data = _xlsx_bytes(out)
        except Exception as e:
            return jsonify({"error": str(e), "detail": traceback.format_exc()}), 500
    return send_file(io.BytesIO(data),
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                     as_attachment=True, download_name="star_reading_output.xlsx")


# ── Entry point ───────────────────────────────────────────────────────────────

if __name__ == "__main__":
    PORT = 5000
    print(f"\n  Assessment Parser → http://127.0.0.1:{PORT}")
    print("  Press Ctrl+C to stop.\n")
    threading.Timer(1.5, lambda: webbrowser.open(f"http://127.0.0.1:{PORT}")).start()
    from waitress import serve
    serve(app, host="127.0.0.1", port=PORT)
