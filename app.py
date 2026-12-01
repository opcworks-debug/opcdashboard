"""Server dashboard KPI OPC (Flask).

  GET  /            -> halaman dashboard
  GET  /api/data    -> data terakhir (JSON)
  POST /api/upload  -> unggah Excel, diproses otomatis di server, disimpan ke data/data.json
"""
import hmac
import json
import os
import threading
from datetime import datetime, timezone
from pathlib import Path

from flask import Flask, jsonify, request, send_from_directory
from werkzeug.utils import secure_filename

from excel_parser import TABS, parse_workbook

BASE = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("DATA_DIR", BASE / "data"))
UPLOAD_DIR = DATA_DIR / "uploads"
DATA_FILE = DATA_DIR / "data.json"
KEEP_UPLOADS = 20
LOCK = threading.Lock()

DATA_DIR.mkdir(parents=True, exist_ok=True)
UPLOAD_DIR.mkdir(parents=True, exist_ok=True)

app = Flask(__name__, static_folder=str(BASE / "static"), static_url_path="/static")
app.config["MAX_CONTENT_LENGTH"] = 15 * 1024 * 1024  # 15 MB


def load_data():
    try:
        return json.loads(DATA_FILE.read_text(encoding="utf-8"))
    except (FileNotFoundError, json.JSONDecodeError):
        return {"version": 1, "source": None, "updated": None, "sets": {}}


def save_data(obj):
    tmp = DATA_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(obj, ensure_ascii=False), encoding="utf-8")
    os.replace(tmp, DATA_FILE)  # atomik, tidak ada file setengah jadi


def authorized():
    pw = os.environ.get("UPLOAD_PASSWORD", "")
    if not pw:
        return True
    return hmac.compare_digest(request.headers.get("X-Upload-Key", ""), pw)


def prune_uploads():
    files = sorted(UPLOAD_DIR.glob("*"), key=lambda p: p.stat().st_mtime, reverse=True)
    for old in files[KEEP_UPLOADS:]:
        old.unlink(missing_ok=True)


@app.get("/")
def index():
    return send_from_directory(app.static_folder, "index.html")


@app.get("/api/data")
def api_data():
    resp = jsonify(load_data())
    resp.headers["Cache-Control"] = "no-store"
    return resp


@app.post("/api/upload")
def api_upload():
    if not authorized():
        return jsonify(error="Password unggah salah atau belum diisi."), 401
    f = request.files.get("file")
    if not f or not f.filename:
        return jsonify(error="Tidak ada file yang dikirim."), 400
    if not f.filename.lower().endswith((".xlsx", ".xlsm")):
        return jsonify(error="Format harus .xlsx atau .xlsm."), 400

    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    safe = secure_filename(f.filename) or "upload.xlsx"
    path = UPLOAD_DIR / f"{stamp}_{safe}"
    f.save(path)

    try:
        sets, missing = parse_workbook(path, f.filename)
    except Exception as e:  # file rusak / bukan Excel
        path.unlink(missing_ok=True)
        return jsonify(error=f"File Excel tidak bisa dibaca: {e}"), 400
    if not sets:
        path.unlink(missing_ok=True)
        return jsonify(error="Sheet input tidak ditemukan atau kosong. Pastikan file punya sheet "
                             "Input Kepatuhan dan Akurasi (Monthly dan Weekly)."), 422

    with LOCK:
        cur = load_data()
        cur["sets"].update(sets)  # sheet yang gagal dibaca tetap memakai data lama
        cur["source"] = f.filename
        cur["updated"] = datetime.now(timezone.utc).isoformat(timespec="seconds")
        save_data(cur)
        prune_uploads()

    return jsonify(
        ok=True,
        source=f.filename,
        periods={TABS[k]: v["labels"][-1] for k, v in sets.items()},
        missing=[TABS[k] for k in missing],
    )


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 8000)), debug=False)
