from flask import Flask, render_template, request, jsonify, send_file
from pathlib import Path
import os
import shutil
import zipfile
import threading
import uuid

from processor import process_zip

BASE = Path(__file__).resolve().parent
UPLOADS = BASE / "uploads"
OUTPUTS = BASE / "outputs"
TEMP = BASE / "temp"

for folder in (UPLOADS, OUTPUTS, TEMP):
    folder.mkdir(exist_ok=True)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 2 * 1024 * 1024 * 1024
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "change-this-secret")

jobs = {}

@app.route("/")
def index():
    return render_template("index.html")

@app.post("/upload")
def upload():
    file = request.files.get("file")
    if not file or not file.filename.lower().endswith(".zip"):
        return jsonify({"error": "Please upload a ZIP file."}), 400

    job_id = uuid.uuid4().hex
    job_dir = TEMP / job_id
    job_dir.mkdir(parents=True, exist_ok=True)

    zip_path = job_dir / "Hero_PDFs.zip"
    file.save(zip_path)

    jobs[job_id] = {
        "status": "uploaded",
        "progress": 0,
        "message": "Upload complete. Ready to process.",
        "total_pdfs": 0,
        "processed_pdfs": 0,
        "records": 0,
        "failed": 0,
        "output": None,
    }

    return jsonify({"job_id": job_id})

@app.post("/process/<job_id>")
def start_process(job_id):
    if job_id not in jobs:
        return jsonify({"error": "Job not found."}), 404

    if jobs[job_id]["status"] == "processing":
        return jsonify({"ok": True})

    thread = threading.Thread(target=run_job, args=(job_id,), daemon=True)
    thread.start()
    return jsonify({"ok": True})

@app.get("/status/<job_id>")
def status(job_id):
    if job_id not in jobs:
        return jsonify({"error": "Job not found."}), 404
    return jsonify(jobs[job_id])

@app.get("/download/<job_id>")
def download(job_id):
    job = jobs.get(job_id)
    if not job or job["status"] != "complete" or not job["output"]:
        return jsonify({"error": "Excel file is not ready."}), 404

    path = Path(job["output"])
    if not path.exists():
        return jsonify({"error": "Output file no longer exists."}), 404

    return send_file(path, as_attachment=True, download_name="Hero_PO_Tracker.xlsx")

def run_job(job_id):
    job_dir = TEMP / job_id
    zip_path = job_dir / "Hero_PDFs.zip"
    output_path = OUTPUTS / f"Hero_PO_Tracker_{job_id}.xlsx"

    def progress(info):
        jobs[job_id].update(info)

    jobs[job_id].update({
        "status": "processing",
        "progress": 0,
        "message": "Starting PDF processing..."
    })

    try:
        result = process_zip(zip_path, output_path, progress)
        jobs[job_id].update({
            "status": "complete",
            "progress": 100,
            "message": "Processing completed successfully.",
            "total_pdfs": result["total_pdfs"],
            "processed_pdfs": result["processed_pdfs"],
            "records": result["records"],
            "failed": result["failed"],
            "output": str(output_path),
        })
    except Exception as exc:
        jobs[job_id].update({
            "status": "error",
            "progress": 0,
            "message": str(exc),
        })

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)
