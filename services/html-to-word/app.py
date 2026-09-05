"""
Local Windows HTTP service: HTML → DOCX (Microsoft Word COM).

POST /convert  multipart field "files" (.html)
  or JSON { files: [{ name, dataBase64 }] }
Response: { ok, files: [{ name, dataBase64 }] }

GET /health → { ok, wordAvailable, message }

Run (this PC must have Microsoft Word):
  cd services/html-to-word
  pip install -r requirements.txt
  set PORT=8082
  python app.py
"""
from __future__ import annotations

import base64
import os
import re

from flask import Flask, jsonify, request
from flask_cors import CORS

from converter import convert_html_bytes_to_docx, word_available

app = Flask(__name__)
CORS(app, resources={r"/*": {"origins": "*"}})

MAX_FILES = 40
MAX_BYTES_PER_FILE = 15 * 1024 * 1024  # 15 MB


def safe_base_name(filename: str) -> str:
    base = os.path.splitext(os.path.basename(filename or "document"))[0]
    base = re.sub(r"[^\w\- .()\[\]]+", "_", base).strip() or "document"
    return base[:120]


@app.get("/health")
def health():
    ok, msg = word_available()
    return jsonify(
        {
            "ok": True,
            "service": "html-to-word",
            "wordAvailable": ok,
            "message": msg,
        }
    )


def _convert_one(name: str, data: bytes) -> dict:
    base = safe_base_name(name)
    docx = convert_html_bytes_to_docx(data, title=base.replace("_", " "))
    return {
        "name": f"{base}.docx",
        "dataBase64": base64.b64encode(docx).decode("ascii"),
        "size": len(docx),
    }


@app.post("/convert")
def convert():
    ok, msg = word_available()
    if not ok:
        return jsonify(
            {
                "ok": False,
                "error": f"Microsoft Word not available: {msg}",
            }
        ), 503

    results = []
    errors = []

    def accept_name(name: str) -> bool:
        lower = name.lower()
        return lower.endswith(".html") or lower.endswith(".htm")

    if request.is_json:
        body = request.get_json(silent=True) or {}
        items = body.get("files") or []
        if not items:
            return jsonify({"ok": False, "error": "files[] required"}), 400
        if len(items) > MAX_FILES:
            return jsonify({"ok": False, "error": f"Max {MAX_FILES} files per request"}), 400

        for item in items:
            name = (item.get("name") or "document.html") if isinstance(item, dict) else "document.html"
            b64 = item.get("dataBase64") if isinstance(item, dict) else None
            if not b64:
                errors.append({"name": name, "error": "dataBase64 missing"})
                continue
            if not accept_name(name):
                errors.append({"name": name, "error": "Only .html / .htm supported"})
                continue
            try:
                data = base64.b64decode(b64)
            except Exception as exc:  # noqa: BLE001
                errors.append({"name": name, "error": f"Invalid base64: {exc}"})
                continue
            if len(data) > MAX_BYTES_PER_FILE:
                errors.append({"name": name, "error": "File too large (max 15MB)"})
                continue
            try:
                results.append(_convert_one(name, data))
            except Exception as exc:  # noqa: BLE001
                errors.append({"name": name, "error": str(exc)})
    else:
        uploads = request.files.getlist("files") or request.files.getlist("file")
        if not uploads:
            if "files" in request.files:
                uploads = [request.files["files"]]
            elif "file" in request.files:
                uploads = [request.files["file"]]

        uploads = [f for f in uploads if f and f.filename]
        if not uploads:
            return jsonify({"ok": False, "error": "No .html file uploaded (field: files)"}), 400
        if len(uploads) > MAX_FILES:
            return jsonify({"ok": False, "error": f"Max {MAX_FILES} files per request"}), 400

        for f in uploads:
            name = f.filename or "document.html"
            if not accept_name(name):
                errors.append({"name": name, "error": "Only .html / .htm supported"})
                continue
            data = f.read()
            if not data:
                errors.append({"name": name, "error": "Empty file"})
                continue
            if len(data) > MAX_BYTES_PER_FILE:
                errors.append({"name": name, "error": "File too large (max 15MB)"})
                continue
            try:
                results.append(_convert_one(name, data))
            except Exception as exc:  # noqa: BLE001
                errors.append({"name": name, "error": str(exc)})

    if not results and errors:
        return jsonify({"ok": False, "error": "Conversion failed", "errors": errors}), 400
    return jsonify({"ok": True, "files": results, "errors": errors})


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8082"))
    app.run(host="127.0.0.1", port=port, debug=False, threaded=False)
