"""
app.py — Flask GUI for excel_splitter module.
Run:  python app.py
Then open:  http://127.0.0.1:5000
"""

import os
import sys
import zipfile
import tempfile
import shutil
from pathlib import Path
from flask import Flask, render_template, request, jsonify, send_file, after_this_request

# Make sure the excel_splitter package is importable
sys.path.insert(0, str(Path(__file__).parent))

from excel_splitter import SplitterBuilder
from excel_splitter.strategies.filters import (
    IncludeAllFilter, ExcludeByNameFilter, RegexFilter
)
from excel_splitter.strategies.naming import (
    SafeNameStrategy, SnakeCaseNameStrategy,
    PrefixedNameStrategy, TimestampedNameStrategy
)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50MB max upload

UPLOAD_FOLDER = Path(tempfile.gettempdir()) / "excel_splitter_uploads"
OUTPUT_FOLDER = Path(tempfile.gettempdir()) / "excel_splitter_outputs"
UPLOAD_FOLDER.mkdir(exist_ok=True)
OUTPUT_FOLDER.mkdir(exist_ok=True)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/preview", methods=["POST"])
def preview():
    """Return sheet names from uploaded file without splitting."""
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400

    f = request.files["file"]
    if not f.filename.endswith(".xlsx"):
        return jsonify({"error": "Only .xlsx files are supported"}), 400

    tmp = UPLOAD_FOLDER / f.filename
    f.save(str(tmp))

    try:
        import openpyxl
        wb = openpyxl.load_workbook(str(tmp), read_only=True)
        sheets = wb.sheetnames
        wb.close()
        return jsonify({"sheets": sheets, "filename": f.filename})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/split", methods=["POST"])
def split():
    """Split the uploaded Excel file and return a ZIP download."""
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400

    f = request.files["file"]
    naming      = request.form.get("naming", "safe")
    prefix      = request.form.get("prefix", "").strip()
    exclude     = request.form.get("exclude", "").strip()
    regex       = request.form.get("regex", "").strip()
    output_path = request.form.get("output_path", "").strip()

    tmp_input = UPLOAD_FOLDER / f.filename
    f.save(str(tmp_input))

    if output_path and Path(output_path).exists():
        out_dir = Path(output_path) / Path(f.filename).stem
    else:
        out_dir = UPLOAD_FOLDER / Path(f.filename).stem

    if out_dir.exists():
        shutil.rmtree(out_dir)
    out_dir.mkdir(parents=True)

    # Build naming strategy
    if naming == "snake":
        naming_strategy = SnakeCaseNameStrategy()
    elif naming == "timestamp":
        naming_strategy = TimestampedNameStrategy()
    elif naming == "prefix" and prefix:
        naming_strategy = PrefixedNameStrategy(prefix)
    else:
        naming_strategy = SafeNameStrategy()

    # Build filter
    if exclude:
        names = [n.strip() for n in exclude.split(",") if n.strip()]
        sheet_filter = ExcludeByNameFilter(names)
    elif regex:
        sheet_filter = RegexFilter(regex)
    else:
        sheet_filter = IncludeAllFilter()

    try:
        builder = (
            SplitterBuilder()
            .with_naming(naming_strategy)
            .with_filter(sheet_filter)
            .silent()
        )
        summary = builder.build().split(str(tmp_input), str(out_dir))

        results = [
            {
                "sheet": r.sheet_name,
                "file": r.output_file.name,
                "success": r.success,
                "error": r.error,
            }
            for r in summary.results
        ]

        # Package into ZIP
        zip_path = UPLOAD_FOLDER / f"{Path(f.filename).stem}_split.zip"
        with zipfile.ZipFile(str(zip_path), "w", zipfile.ZIP_DEFLATED) as zf:
            for r in summary.succeeded:
                zf.write(str(r.output_file), r.output_file.name)

        return jsonify({
            "results": results,
            "total": summary.total,
            "succeeded": len(summary.succeeded),
            "failed": len(summary.failed),
            "zip": zip_path.name,
            "output_dir": str(out_dir),
        })

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/download/<filename>")
def download(filename):
    zip_path = UPLOAD_FOLDER / filename
    if not zip_path.exists():
        return "File not found", 404

    @after_this_request
    def cleanup(response):
        try:
            zip_path.unlink(missing_ok=True)
        except Exception:
            pass
        return response

    return send_file(
        str(zip_path),
        as_attachment=True,
        download_name=filename,
        mimetype="application/zip",
    )


if __name__ == "__main__":
    print("\n  Excel Splitter running at http://127.0.0.1:5000\n")
    app.run(debug=True, port=5000)
