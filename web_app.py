#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""Flask web app for Daily WIP compare.

Production-ready application for uploading Excel files and generating
comparison reports.
"""

import os
import shutil
import tempfile
import logging
from pathlib import Path
from flask import Flask, after_this_request, flash, redirect, render_template, request, send_file, url_for
from werkzeug.utils import secure_filename
import secrets

from daily_wip_compare_app import build_outputs, DEFAULT_SECOND_SHEET_NAME

BASE_DIR = Path(__file__).resolve().parent
UPLOAD_EXTENSIONS = {".xlsx"}
MAX_CONTENT_LENGTH = 200 * 1024 * 1024  # 200 MB
MAX_FILES = 50
REQUEST_TIMEOUT = 300  # seconds

# Setup logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)

app = Flask(__name__, template_folder=str(BASE_DIR / "templates"))
app.secret_key = os.environ.get("FLASK_SECRET_KEY", secrets.token_hex(32))
app.config["MAX_CONTENT_LENGTH"] = MAX_CONTENT_LENGTH
app.config["JSON_SORT_KEYS"] = False


def allowed_file(filename: str) -> bool:
    """Check if file has allowed extension."""
    return os.path.splitext(filename)[1].lower() in UPLOAD_EXTENSIONS


@app.errorhandler(413)
def request_entity_too_large(error):
    """Handle file too large error."""
    flash(f"File too large. Maximum size is {MAX_CONTENT_LENGTH // (1024 * 1024)} MB.")
    return redirect(url_for("index")), 413


@app.errorhandler(500)
def internal_error(error):
    """Handle internal server error."""
    logger.error(f"Internal server error: {error}", exc_info=True)
    flash("An unexpected error occurred. Please try again.")
    return redirect(url_for("index")), 500


@app.route("/", methods=["GET", "POST"])
def index():
    """Main upload and processing route."""
    if request.method == "POST":
        try:
            uploaded_files = request.files.getlist("files")
            sheet_name = (
                request.form.get("second_sheet_name", DEFAULT_SECOND_SHEET_NAME).strip()
                or DEFAULT_SECOND_SHEET_NAME
            )
            output_name = (
                request.form.get("output_filename", "compiled_output_daily.xlsx").strip()
                or "compiled_output_daily.xlsx"
            )

            # Validate uploads
            if not uploaded_files or uploaded_files[0].filename == "":
                flash("Please choose at least one .xlsx file to upload.")
                return redirect(url_for("index"))

            if len(uploaded_files) > MAX_FILES:
                flash(f"Too many files. Maximum is {MAX_FILES}.")
                return redirect(url_for("index"))

            # Create temp directory for processing
            temp_dir = tempfile.mkdtemp()
            logger.info(f"Created temp directory: {temp_dir}")

            try:
                saved_files = []
                for uploaded in uploaded_files:
                    filename = secure_filename(uploaded.filename)
                    if not filename:
                        continue
                    if not allowed_file(filename):
                        flash(f"Invalid file type: {filename}. Only .xlsx is allowed.")
                        return redirect(url_for("index"))

                    target_path = Path(temp_dir) / filename
                    uploaded.save(target_path)
                    saved_files.append(str(target_path))
                    logger.info(f"Saved uploaded file: {filename}")

                if not saved_files:
                    flash("No valid files were uploaded.")
                    return redirect(url_for("index"))

                # Build the output workbook
                output_path = Path(temp_dir) / output_name
                logger.info(f"Building workbook with {len(saved_files)} files...")
                build_outputs(
                    input_dir=temp_dir,
                    output_file=str(output_path),
                    second_sheet_name=sheet_name,
                )
                logger.info(f"Workbook built successfully: {output_path}")

                # Prepare file for download
                @after_this_request
                def cleanup(response):
                    """Clean up temporary files after sending response."""
                    try:
                        shutil.rmtree(temp_dir, ignore_errors=True)
                        logger.info(f"Cleaned up temp directory: {temp_dir}")
                    except Exception as e:
                        logger.warning(f"Failed to clean temp directory: {e}")
                    return response

                return send_file(
                    str(output_path),
                    as_attachment=True,
                    download_name=output_name,
                    mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    conditional=False,
                )

            except Exception as e:
                logger.error(f"Error processing upload: {e}", exc_info=True)
                shutil.rmtree(temp_dir, ignore_errors=True)
                flash(f"Error processing files: {str(e)}")
                return redirect(url_for("index"))

        except Exception as e:
            logger.error(f"Unexpected error in POST handler: {e}", exc_info=True)
            flash("An unexpected error occurred. Please try again.")
            return redirect(url_for("index"))

    return render_template("index.html", default_sheet=DEFAULT_SECOND_SHEET_NAME)


@app.route("/health", methods=["GET"])
def health():
    """Health check endpoint for monitoring."""
    return {"status": "ok"}, 200


if __name__ == "__main__":
    # Development server (use gunicorn/waitress in production)
    logger.info("Starting Flask development server...")
    app.run(host="0.0.0.0", port=8080, debug=True)
