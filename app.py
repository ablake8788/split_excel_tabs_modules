"""
app.py — Flask GUI for excel_splitter.
Run:  python app.py
Open: http://127.0.0.1:5000
"""
import os
import sys
import zipfile
import tempfile
import shutil
from pathlib import Path
from flask import Flask, render_template, request, jsonify, send_file, after_this_request

sys.path.insert(0, str(Path(__file__).parent))

from excel_splitter import SplitterBuilder
from excel_splitter.strategies.filters import IncludeAllFilter, ExcludeByNameFilter, RegexFilter
from excel_splitter.strategies.naming import SafeNameStrategy, SnakeCaseNameStrategy, PrefixedNameStrategy, TimestampedNameStrategy
from excel_splitter.logger import get_logger

log = get_logger("app")

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024

UPLOAD_FOLDER = Path(tempfile.gettempdir()) / "excel_splitter_uploads"
UPLOAD_FOLDER.mkdir(exist_ok=True)


@app.route("/")
def index():
    log.debug("GET /")
    return render_template("index.html")


@app.route("/preview", methods=["POST"])
def preview():
    log.debug("POST /preview")
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400
    f = request.files["file"]
    if not f.filename.endswith(".xlsx"):
        log.warning("Preview rejected non-xlsx file: %s", f.filename)
        return jsonify({"error": "Only .xlsx files are supported"}), 400
    tmp = UPLOAD_FOLDER / f.filename
    f.save(str(tmp))
    log.info("Preview | file=%s | saved to %s", f.filename, tmp)
    try:
        import openpyxl
        wb = openpyxl.load_workbook(str(tmp), read_only=True)
        sheets = wb.sheetnames
        wb.close()
        log.info("Preview | sheets=%s", sheets)
        return jsonify({"sheets": sheets, "filename": f.filename})
    except Exception as e:
        log.error("Preview error | %s", e, exc_info=True)
        return jsonify({"error": str(e)}), 500


@app.route("/split", methods=["POST"])
def split():
    log.debug("POST /split")
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400

    f = request.files["file"]
    naming      = request.form.get("naming", "safe")
    prefix      = request.form.get("prefix", "").strip()
    exclude     = request.form.get("exclude", "").strip()
    regex       = request.form.get("regex", "").strip()
    output_path = request.form.get("output_path", "").strip()

    log.info("Split request | file=%s | naming=%s | exclude=%s | output_path=%s",
             f.filename, naming, exclude, output_path)

    tmp_input = UPLOAD_FOLDER / f.filename
    f.save(str(tmp_input))

    if output_path and Path(output_path).exists():
        out_dir = Path(output_path) / Path(f.filename).stem
    else:
        out_dir = UPLOAD_FOLDER / Path(f.filename).stem

    if out_dir.exists():
        shutil.rmtree(out_dir)
    out_dir.mkdir(parents=True)
    log.info("Output dir: %s", out_dir)

    if naming == "snake":
        naming_strategy = SnakeCaseNameStrategy()
    elif naming == "timestamp":
        naming_strategy = TimestampedNameStrategy()
    elif naming == "prefix" and prefix:
        naming_strategy = PrefixedNameStrategy(prefix)
    else:
        naming_strategy = SafeNameStrategy()

    if exclude:
        names = [n.strip() for n in exclude.split(",") if n.strip()]
        sheet_filter = ExcludeByNameFilter(names)
    elif regex:
        sheet_filter = RegexFilter(regex)
    else:
        sheet_filter = IncludeAllFilter()

    try:
        summary = (
            SplitterBuilder()
            .with_naming(naming_strategy)
            .with_filter(sheet_filter)
            .silent()
            .build()
            .split(str(tmp_input), str(out_dir))
        )

        results = [
            {"sheet": r.sheet_name, "file": r.output_file.name, "success": r.success, "error": r.error}
            for r in summary.results
        ]

        zip_path = UPLOAD_FOLDER / f"{Path(f.filename).stem}_split.zip"
        with zipfile.ZipFile(str(zip_path), "w", zipfile.ZIP_DEFLATED) as zf:
            for r in summary.succeeded:
                zf.write(str(r.output_file), r.output_file.name)

        log.info("Split complete | succeeded=%d/%d | zip=%s", len(summary.succeeded), summary.total, zip_path.name)

        return jsonify({
            "results": results,
            "total": summary.total,
            "succeeded": len(summary.succeeded),
            "failed": len(summary.failed),
            "zip": zip_path.name,
            "output_dir": str(out_dir),
        })

    except Exception as e:
        log.error("Split error | %s", e, exc_info=True)
        return jsonify({"error": str(e)}), 500


@app.route("/download/<filename>")
def download(filename):
    log.info("Download | file=%s", filename)
    zip_path = UPLOAD_FOLDER / filename
    if not zip_path.exists():
        log.warning("Download not found | file=%s", filename)
        return "File not found", 404

    @after_this_request
    def cleanup(response):
        try:
            zip_path.unlink(missing_ok=True)
            log.debug("Cleaned up zip: %s", filename)
        except Exception:
            pass
        return response

    return send_file(str(zip_path), as_attachment=True, download_name=filename, mimetype="application/zip")


import threading
import webbrowser

# if __name__ == "__main__":
#     log.info("Excel Splitter starting on http://127.0.0.1:5000")
#     print("\n  Excel Splitter running at http://127.0.0.1:5000\n")
#     app.run(debug=False, port=5000)

def open_browser():
    import time
    time.sleep(1.5)
    webbrowser.open("http://127.0.0.1:5000")

if __name__ == "__main__":
    log.info("Excel Splitter starting on http://127.0.0.1:5000")
    print("\n  Excel Splitter running at http://127.0.0.1:5000\n")
    threading.Thread(target=open_browser, daemon=True).start()
    app.run(debug=False, port=5000)