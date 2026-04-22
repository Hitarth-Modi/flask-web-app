from __future__ import annotations

import os
import shutil
import threading
import time
import uuid
from pathlib import Path

import pandas as pd
from flask import Flask, render_template, request, send_file, session, url_for
from werkzeug.exceptions import RequestEntityTooLarge
from werkzeug.utils import secure_filename

BASE_DIR = Path(__file__).resolve().parent
os.chdir(BASE_DIR)

import main as processor  # noqa: E402  The mapping file is loaded from BASE_DIR.

OUTPUT_FILENAME = "final_combined_output.xlsx"
UPLOAD_FOLDER = BASE_DIR / "uploads"
PROCESSED_FOLDER = BASE_DIR / "processed"
ALLOWED_EXTENSIONS = {".csv"}
REQUIRED_COLUMNS = {"Distinct ID", "Event Name", "Time", "cta_name", "Current URL"}
MAX_UPLOAD_SIZE_MB = 200
JOB_TTL_SECONDS = 24 * 60 * 60

excel_write_lock = threading.Lock()

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "change-this-secret-key")
app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD_SIZE_MB * 1024 * 1024

UPLOAD_FOLDER.mkdir(exist_ok=True)
PROCESSED_FOLDER.mkdir(exist_ok=True)


def cleanup_old_jobs() -> None:
    cutoff = time.time() - JOB_TTL_SECONDS
    for folder in (UPLOAD_FOLDER, PROCESSED_FOLDER):
        for path in folder.iterdir():
            if path.name == ".gitkeep":
                continue
            if path.is_dir() and path.stat().st_mtime < cutoff:
                shutil.rmtree(path, ignore_errors=True)


def is_csv_file(filename: str) -> bool:
    return Path(filename).suffix.lower() in ALLOWED_EXTENSIONS


def validate_csv(path: Path) -> None:
    try:
        df_header = pd.read_csv(path, nrows=0)
    except Exception as exc:  # pandas gives useful parser errors that we surface.
        raise ValueError(f"{path.name} could not be read as a valid CSV file.") from exc

    columns = {str(column).strip() for column in df_header.columns}
    missing_columns = sorted(REQUIRED_COLUMNS - columns)
    if missing_columns:
        raise ValueError(
            f"{path.name} is missing required column(s): {', '.join(missing_columns)}"
        )


def process_uploaded_files(csv_paths: list[Path], job_id: str) -> Path:
    all_details = []
    all_sequences = []
    max_sequence_length = 0

    for csv_path in csv_paths:
        details, sequences, sequence_length = processor.process_file(csv_path)
        all_details.extend(details)
        all_sequences.extend(sequences)
        max_sequence_length = max(max_sequence_length, sequence_length)

    if not all_details:
        raise ValueError("No users were found in the uploaded CSV file(s).")

    output_dir = PROCESSED_FOLDER / job_id
    output_dir.mkdir(parents=True, exist_ok=True)
    final_output_path = output_dir / OUTPUT_FILENAME
    root_output_path = BASE_DIR / OUTPUT_FILENAME

    # main.py intentionally owns the Excel generation logic and writes a fixed filename.
    # The lock prevents simultaneous requests from touching that same file at once.
    with excel_write_lock:
        if root_output_path.exists():
            root_output_path.unlink()

        processor.create_final_excel(all_details, all_sequences, max_sequence_length)

        if not root_output_path.exists():
            raise RuntimeError("Processing finished, but the Excel file was not created.")

        if final_output_path.exists():
            final_output_path.unlink()
        root_output_path.replace(final_output_path)

    return final_output_path


@app.errorhandler(RequestEntityTooLarge)
def handle_large_upload(error):
    return (
        render_template(
            "index.html",
            error=f"Upload is too large. Please keep files under {MAX_UPLOAD_SIZE_MB} MB.",
        ),
        413,
    )


@app.get("/")
def index():
    cleanup_old_jobs()
    return render_template("index.html")


@app.post("/upload")
def upload():
    cleanup_old_jobs()

    uploaded_files = request.files.getlist("files")
    if not uploaded_files or all(file.filename == "" for file in uploaded_files):
        return render_template("index.html", error="Please upload at least one CSV file."), 400

    job_id = uuid.uuid4().hex
    upload_dir = UPLOAD_FOLDER / job_id
    upload_dir.mkdir(parents=True, exist_ok=True)

    saved_paths: list[Path] = []
    success = False

    try:
        for index, uploaded_file in enumerate(uploaded_files, start=1):
            original_filename = uploaded_file.filename or ""
            if not is_csv_file(original_filename):
                raise ValueError(f"{original_filename or 'Uploaded file'} is not a CSV file.")

            safe_name = secure_filename(original_filename)
            saved_path = upload_dir / f"{index}_{safe_name}"
            uploaded_file.save(saved_path)
            validate_csv(saved_path)
            saved_paths.append(saved_path)

        output_path = process_uploaded_files(saved_paths, job_id)
        session["last_job_id"] = job_id
        success = True

        return render_template(
            "index.html",
            success=(
                f"Processed {len(saved_paths)} file(s). "
                "Your combined Excel report is ready."
            ),
            download_url=url_for("download", job_id=job_id),
            output_filename=output_path.name,
        )

    except ValueError as exc:
        return render_template("index.html", error=str(exc)), 400
    except Exception as exc:
        app.logger.exception("Upload processing failed")
        return (
            render_template(
                "index.html",
                error=f"Processing failed: {exc}",
            ),
            500,
        )
    finally:
        shutil.rmtree(upload_dir, ignore_errors=True)
        if not success:
            shutil.rmtree(PROCESSED_FOLDER / job_id, ignore_errors=True)


@app.get("/download")
def download():
    job_id = request.args.get("job_id") or session.get("last_job_id")
    if not job_id:
        return render_template("index.html", error="No processed file is available yet."), 404

    try:
        uuid.UUID(hex=job_id)
    except ValueError:
        return render_template("index.html", error="Invalid download request."), 400

    output_path = PROCESSED_FOLDER / job_id / OUTPUT_FILENAME
    if not output_path.exists():
        return render_template("index.html", error="The processed file is no longer available."), 404

    return send_file(
        output_path,
        as_attachment=True,
        download_name=OUTPUT_FILENAME,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    app.run(debug=True)
