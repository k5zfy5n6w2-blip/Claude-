"""
Henderson Beach Resort — weekly rev/pay report web app.

A thin local wrapper around the henderson-rev-pay-report skill:
  1. Upload the raw rev_pay_report .xlsx export -> clean it (skill/scripts/build_report.py).
  2. Recalculate formulas with LibreOffice and check for errors (skill/scripts/recalc_check.py).
  3. Optionally upload ipoolside.com reservation-grid screenshots -> cross-reference
     guest names against the cleaned data for the matching date (skill/scripts/cross_reference.py).

Run with: python app.py   (see README.md for setup)
"""
import sys
import uuid
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_from_directory
from werkzeug.utils import secure_filename

BASE_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE_DIR / "skill" / "scripts"))

import build_report  # noqa: E402
import recalc_check  # noqa: E402
import cross_reference  # noqa: E402

UPLOAD_DIR = BASE_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "outputs"
UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)

ALLOWED_SPREADSHEET_EXT = {".xlsx"}
ALLOWED_IMAGE_EXT = {".png", ".jpg", ".jpeg", ".webp"}
MAX_CONTENT_LENGTH = 50 * 1024 * 1024  # 50 MB

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_CONTENT_LENGTH


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/process", methods=["POST"])
def process():
    spreadsheet = request.files.get("spreadsheet")
    if not spreadsheet or not spreadsheet.filename:
        return jsonify({"ok": False, "error": "No spreadsheet uploaded."}), 400

    orig_name = secure_filename(spreadsheet.filename)
    ext = Path(orig_name).suffix.lower()
    if ext not in ALLOWED_SPREADSHEET_EXT:
        return jsonify({"ok": False, "error": "Spreadsheet must be a .xlsx file."}), 400

    job_id = uuid.uuid4().hex[:12]
    job_upload_dir = UPLOAD_DIR / job_id
    job_output_dir = OUTPUT_DIR / job_id
    job_upload_dir.mkdir(parents=True, exist_ok=True)
    job_output_dir.mkdir(parents=True, exist_ok=True)

    input_path = job_upload_dir / orig_name
    spreadsheet.save(input_path)

    stem = orig_name.rsplit(".", 1)[0].replace("_-_EXCEL", "").rstrip("_-")
    output_name = f"{stem}_Cleaned.xlsx"
    output_path = job_output_dir / output_name

    try:
        header_cols = set(build_report.pd.read_excel(input_path, sheet_name=0, header=0, nrows=0).columns)
    except Exception as e:
        return jsonify({"ok": False, "error": f"Could not read the spreadsheet: {e}"}), 400

    missing = [c for c in build_report.ORIG_COLS if c not in header_cols]
    if missing:
        return jsonify({
            "ok": False,
            "error": "This file's columns don't match the expected rev_pay_report export "
                     f"(missing: {', '.join(missing)}). Check it's the right file before re-uploading.",
        }), 400

    try:
        tx, cleaned, n_matched_rows, standalone_rows = build_report.load_and_clean(str(input_path))
        notes = build_report.build_workbook(tx, cleaned, n_matched_rows, standalone_rows, str(output_path))
    except Exception as e:
        return jsonify({"ok": False, "error": f"Could not process the spreadsheet: {e}"}), 400

    recalc_status, recalc_errors = recalc_check.recalculate(str(output_path))

    cross_ref_text, cross_ref_error = None, None
    screenshots = [f for f in request.files.getlist("screenshots") if f and f.filename]
    if screenshots:
        image_paths = []
        for shot in screenshots:
            shot_name = secure_filename(shot.filename)
            if Path(shot_name).suffix.lower() not in ALLOWED_IMAGE_EXT:
                continue
            shot_path = job_upload_dir / shot_name
            shot.save(shot_path)
            image_paths.append(str(shot_path))

        if image_paths:
            try:
                cross_ref_text = cross_reference.cross_reference(image_paths, str(output_path))
            except RuntimeError as e:
                cross_ref_error = str(e)

    return jsonify({
        "ok": True,
        "download_url": f"/download/{job_id}/{output_name}",
        "source_rows": len(tx),
        "cleaned_rows": len(cleaned),
        "removed_rows": n_matched_rows,
        "notes": notes,
        "recalc": {"status": recalc_status, "errors": recalc_errors},
        "cross_reference": cross_ref_text,
        "cross_reference_error": cross_ref_error,
    })


@app.route("/download/<job_id>/<filename>")
def download(job_id, filename):
    job_output_dir = OUTPUT_DIR / secure_filename(job_id)
    return send_from_directory(job_output_dir, secure_filename(filename), as_attachment=True)


if __name__ == "__main__":
    app.run(debug=True, port=5050)
