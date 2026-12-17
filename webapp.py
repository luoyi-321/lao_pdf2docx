#!/usr/bin/env python3
"""
Local web interface for lao_pdf2docx.

  python webapp.py            # starts http://127.0.0.1:8765 and opens the browser
  python webapp.py --port 9000 --no-browser

Everything runs on this computer: files are processed in a temporary folder
and deleted after an hour (or when the program closes).
"""
from __future__ import annotations

import argparse
import glob
import io
import json
import os
import re
import shutil
import socket
import sys
import tempfile
import threading
import time
import traceback
import uuid
import webbrowser
import zipfile

from urllib.parse import quote

from flask import Flask, abort, jsonify, request, send_file, send_from_directory

import lao_pdf2docx as core
import pymupdf as fitz


def resource_dir() -> str:
    """Folder holding bundled files (works both from source and from PyInstaller)."""
    return getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))


def _remove_stale_work_dirs(max_age=6 * 3600):
    for d in glob.glob(os.path.join(tempfile.gettempdir(), "lao_pdf2docx_*")):
        try:
            if time.time() - os.path.getmtime(d) > max_age:
                shutil.rmtree(d, ignore_errors=True)
        except OSError:
            pass


_remove_stale_work_dirs()
WORK_ROOT = tempfile.mkdtemp(prefix="lao_pdf2docx_")
JOB_TTL = 3600
MAX_UPLOAD_MB = 200

app = Flask(__name__, static_folder=None)
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_MB * 1024 * 1024
_lock = threading.Lock()      # conversion is CPU-heavy; run one job at a time


def _cleanup_old_jobs():
    now = time.time()
    for name in os.listdir(WORK_ROOT):
        p = os.path.join(WORK_ROOT, name)
        if os.path.isdir(p) and now - os.path.getmtime(p) > JOB_TTL:
            shutil.rmtree(p, ignore_errors=True)


def bundled_fonts() -> list[str]:
    """Reference fonts shipped with the app (Noto Sans Lao, OFL)."""
    return sorted(glob.glob(os.path.join(resource_dir(), "fonts", "*.[ot]tf")))


def _safe_name(filename: str, fallback: str) -> str:
    """Keep Lao/Unicode names, but drop folders and characters Windows forbids."""
    base = os.path.basename((filename or "").replace("\\", "/"))
    base = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", base).strip(" .")
    stem, ext = os.path.splitext(base)
    stem = stem[:120] or os.path.splitext(fallback)[0]
    return stem + (ext.lower() or os.path.splitext(fallback)[1])


def _unique(folder: str, name: str) -> str:
    stem, ext = os.path.splitext(name)
    cand, i = name, 2
    while os.path.exists(os.path.join(folder, cand)):
        cand, i = f"{stem}_{i}{ext}", i + 1
    return cand


@app.get("/")
def index():
    return send_from_directory(os.path.join(resource_dir(), "web"), "index.html")


@app.get("/fonts/<name>")
def font_file(name):
    """Serve the bundled Lao font so the page displays Lao even without a Lao system font."""
    return send_from_directory(os.path.join(resource_dir(), "fonts"), name, max_age=86400)


@app.get("/api/info")
def info():
    return jsonify({
        "system_lao_fonts": [os.path.basename(f) for f in core.system_lao_fonts()],
        "bundled_fonts": [os.path.basename(f) for f in bundled_fonts()],
        "tesseract": bool(shutil.which("tesseract")),
        "max_upload_mb": MAX_UPLOAD_MB,
    })


@app.post("/api/convert")
def api_convert():
    _cleanup_old_jobs()
    pdfs = [f for f in request.files.getlist("pdf") if f and f.filename]
    if not pdfs:
        return jsonify({"code": "no_pdf", "error": "Please choose at least one PDF file."}), 400

    mode = request.form.get("action", "convert")
    font = request.form.get("font") or "Phetsarath OT"
    glyph_mode = request.form.get("glyph_mode", "auto")
    if glyph_mode not in ("auto", "always", "bad-only"):
        glyph_mode = "auto"
    keep_lines = request.form.get("keep_lines") == "1"
    tables = request.form.get("no_tables") != "1"
    ocr = request.form.get("ocr") == "1"
    layout = "flow" if request.form.get("layout") == "flow" else "pdf"

    job = uuid.uuid4().hex
    jdir = os.path.join(WORK_ROOT, job)
    os.makedirs(os.path.join(jdir, "in"))
    os.makedirs(os.path.join(jdir, "out"))

    ref_fonts = []
    for i, f in enumerate(request.files.getlist("ref_font")):
        if f and f.filename:
            p = os.path.join(jdir, "in", _safe_name(f.filename, f"ref_font_{i}"))
            f.save(p)
            ref_fonts.append(p)
    ref_fonts += bundled_fonts()
    map_file = None
    mf = request.files.get("map")
    if mf and mf.filename:
        map_file = os.path.join(jdir, "in", "map.json")
        mf.save(map_file)
        try:
            json.load(open(map_file, encoding="utf-8"))
        except Exception as e:
            return jsonify({"code": "bad_map", "error": f"The mapping file is not valid JSON: {e}"}), 400

    results = []
    with _lock:
        for i, f in enumerate(pdfs):
            name = _unique(os.path.join(jdir, "in"), _safe_name(f.filename, f"document_{i + 1}.pdf"))
            src = os.path.join(jdir, "in", name)
            f.save(src)
            item = {"input": f.filename}
            try:
                if mode == "inspect":
                    with fitz.open(src) as d:
                        item["pages"] = core.inspect(d)
                else:
                    out_name = os.path.splitext(name)[0] + ".docx"
                    out = os.path.join(jdir, "out", out_name)
                    rep = core.convert(src, out, font, ref_fonts, map_file,
                                       keep_lines, ocr, tables, glyph_mode, layout)
                    item.update(pages=rep["pages"], fonts=rep["fonts"],
                                header_footer=rep.get("header_footer", []),
                                reference_fonts=[os.path.basename(x) for x in rep["reference_fonts"]],
                                download=f"/download/{job}/{quote(out_name)}",
                                output=out_name)
            except Exception as e:
                traceback.print_exc()
                item["error"] = f"{type(e).__name__}: {e}"
            results.append(item)

    ok = [r for r in results if "download" in r]
    resp = {"job": job, "action": mode, "results": results}
    if len(ok) > 1:
        resp["zip"] = f"/download/{job}/all.zip"
    return jsonify(resp)


@app.get("/download/<job>/<name>")
def download(job, name):
    if not job.isalnum():
        abort(404)
    outdir = os.path.join(WORK_ROOT, job, "out")
    if not os.path.isdir(outdir):
        abort(404)
    if name == "all.zip":
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            for fn in sorted(os.listdir(outdir)):
                z.write(os.path.join(outdir, fn), fn)
        buf.seek(0)
        return send_file(buf, as_attachment=True, download_name="lao_docx.zip",
                         mimetype="application/zip")
    return send_from_directory(outdir, name, as_attachment=True)


@app.errorhandler(413)
def too_large(_):
    return jsonify({"code": "too_large", "limit": MAX_UPLOAD_MB,
                    "error": f"Files are too large (limit {MAX_UPLOAD_MB} MB)."}), 413


def _free_port(preferred: int) -> int:
    for port in [preferred] + list(range(preferred + 1, preferred + 50)):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", port))
                return port
            except OSError:
                continue
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description="Lao PDF -> DOCX web interface")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--no-browser", action="store_true")
    a = ap.parse_args(argv)

    port = _free_port(a.port)
    url = f"http://127.0.0.1:{port}/"
    print("=" * 60)
    print(" Lao PDF to Word")
    print(f" Open in your browser:  {url}")
    print(" Keep this window open while you use it. Close it to quit.")
    print("=" * 60, flush=True)
    if not a.no_browser:
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    try:
        from waitress import serve
        serve(app, host="127.0.0.1", port=port, threads=4, _quiet=True)
    except ImportError:
        app.run(host="127.0.0.1", port=port, threaded=True)
    finally:
        shutil.rmtree(WORK_ROOT, ignore_errors=True)


if __name__ == "__main__":
    main()
