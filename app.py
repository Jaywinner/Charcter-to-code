"""Web front-end for the site lookup engine."""

from __future__ import annotations

import os
from pathlib import Path

from flask import Flask, jsonify, redirect, render_template, request, url_for
from werkzeug.utils import secure_filename

from site_lookup import DATA_EXTENSIONS, SiteDatabase, find_data_file

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 60 * 1024 * 1024
DATA_DIR = Path(__file__).parent / "data"

_db: SiteDatabase | None = None
_db_stamp: tuple | None = None


def get_db() -> SiteDatabase:
    """Reload automatically when the spreadsheet is replaced."""
    global _db, _db_stamp
    path = find_data_file()
    stamp = (str(path), path.stat().st_mtime, path.stat().st_size)
    if _db is None or stamp != _db_stamp:
        _db = SiteDatabase(path)
        _db_stamp = stamp
    return _db


@app.route("/")
def index():
    query = (request.args.get("q") or "").strip()
    fields = (request.args.get("fields") or "").strip()
    try:
        db = get_db()
    except FileNotFoundError as exc:
        return render_template("index.html", error=str(exc), data_name=None, total=0,
                               upload_error=request.args.get("error")), 200

    result = db.search(query, fields.split(",") if fields else None) if query else None
    return render_template(
        "index.html",
        data_name=db.path.name,
        total=len(db.records),
        unique=len(db.by_id),
        fields_available=db.field_names(),
        result=result,
        query=query,
        fields=fields,
        upload_error=request.args.get("error"),
    )


@app.route("/api/site/<site_id>")
def api_site(site_id: str):
    fields = request.args.get("fields")
    result = get_db().search(site_id, fields.split(",") if fields else None)
    return jsonify({
        "query": result.query,
        "status": result.status,
        "message": result.message,
        "suggestions": result.suggestions,
        "records": [
            {
                "site_id": r.site_id,
                "sheet": r.sheet,
                "row": r.row,
                "latitude": r.latitude,
                "longitude": r.longitude,
                "fields": r.as_dict(result.fields_shown),
            }
            for r in result.records
        ],
    })


@app.route("/api/fields")
def api_fields():
    return jsonify({"fields": get_db().field_names()})


@app.post("/upload")
def upload():
    file = request.files.get("file")
    if not file or not file.filename:
        return redirect(url_for("index", error="Choose a file first"))
    name = secure_filename(file.filename)
    if Path(name).suffix.lower() not in DATA_EXTENSIONS:
        return redirect(url_for("index", error="Only .xlsx, .xls or .csv files are supported"))
    DATA_DIR.mkdir(exist_ok=True)
    for old in DATA_DIR.iterdir():
        if old.is_file():
            old.unlink()
    file.save(DATA_DIR / name)
    global _db, _db_stamp
    _db, _db_stamp = None, None
    return redirect(url_for("index"))


@app.post("/reload")
def reload_data():
    global _db, _db_stamp
    _db, _db_stamp = None, None
    return redirect(url_for("index"))


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "12000"))
    app.run(host="0.0.0.0", port=port, debug=False)
