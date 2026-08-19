"""
AE/JE Deck Retheme Dashboard
-----------------------------
A small local web app faculty can use to upload a source PPTX and get back
a copy converted into the AE/JE dashboard theme, with all content preserved.

Run:
    pip install -r requirements.txt
    python3 app.py
Then open http://localhost:5000 in a browser.
"""
import os
import re
import shutil
import subprocess
import sys
import uuid
import zipfile
from pathlib import Path

from flask import Flask, render_template, request, send_file, jsonify

BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "outputs"
PIPELINE_DIR = BASE_DIR / "pipeline"
LOGO_PATH = BASE_DIR / "assets" / "aeje_logo.png"

UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 300 * 1024 * 1024  # 300 MB ceiling


def count_slides(pptx_path: Path) -> int:
    from pptx import Presentation
    prs = Presentation(str(pptx_path))
    return len(prs.slides._sldIdLst)


def trim_to_range(pptx_path: Path, start: int, end: int) -> None:
    """Keep only slides [start, end] (1-indexed, inclusive) in the deck's slide list."""
    work_dir = pptx_path.parent / f"_unpacked_{pptx_path.stem}"
    if work_dir.exists():
        shutil.rmtree(work_dir)
    with zipfile.ZipFile(pptx_path, "r") as z:
        z.extractall(work_dir)

    pres_xml = work_dir / "ppt" / "presentation.xml"
    content = pres_xml.read_text(encoding="utf-8")
    m = re.search(r"<p:sldIdLst>(.*?)</p:sldIdLst>", content, re.S)
    ids = re.findall(r"<p:sldId[^/]*/>", m.group(1))
    keep = ids[start - 1:end]
    new_list = "<p:sldIdLst>" + "".join(keep) + "</p:sldIdLst>"
    content = content[: m.start()] + new_list + content[m.end():]
    pres_xml.write_text(content, encoding="utf-8")

    pptx_path.unlink()
    with zipfile.ZipFile(pptx_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for root, _dirs, files in os.walk(work_dir):
            for file in files:
                full = Path(root) / file
                rel = full.relative_to(work_dir)
                zf.write(full, str(rel))
    shutil.rmtree(work_dir)


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/inspect", methods=["POST"])
def inspect():
    """Return total slide count for an uploaded file, so the UI can show the range."""
    f = request.files.get("file")
    if not f or not f.filename.lower().endswith(".pptx"):
        return jsonify({"error": "Please upload a .pptx file."}), 400

    job_id = uuid.uuid4().hex[:12]
    src_path = UPLOAD_DIR / f"{job_id}.pptx"
    f.save(src_path)
    try:
        total = count_slides(src_path)
    except Exception as e:
        src_path.unlink(missing_ok=True)
        return jsonify({"error": f"Could not read this file as a PowerPoint deck: {e}"}), 400

    return jsonify({"job_id": job_id, "total_slides": total})


@app.route("/api/convert", methods=["POST"])
def convert():
    job_id = request.form.get("job_id")
    start = int(request.form.get("start", 1))
    end = int(request.form.get("end", 0))
    original_name = request.form.get("filename", "deck.pptx")

    src_path = UPLOAD_DIR / f"{job_id}.pptx"
    if not src_path.exists():
        return jsonify({"error": "Upload session expired. Please upload the file again."}), 400

    total = count_slides(src_path)
    start = max(1, start)
    end = total if end <= 0 else min(end, total)
    if start > end:
        return jsonify({"error": "Start slide must be before end slide."}), 400

    work_path = UPLOAD_DIR / f"{job_id}_work.pptx"
    shutil.copy(src_path, work_path)

    # 1. Patch theme fonts (Cambria / Nirmala UI) — cascades to every slide
    r1 = subprocess.run(
        [sys.executable, str(PIPELINE_DIR / "patch_theme.py"), str(work_path)],
        capture_output=True, text=True,
    )
    if r1.returncode != 0:
        return jsonify({"error": f"Theme patch step failed: {r1.stderr[-800:]}"}), 500

    out_name = f"{job_id}_themed.pptx"
    out_path = OUTPUT_DIR / out_name

    # 2. Apply AE/JE retheme (colors, logo swap, badge) across the requested range
    r2 = subprocess.run(
        [sys.executable, str(PIPELINE_DIR / "transform.py"), str(work_path),
         str(LOGO_PATH), str(out_path), str(start), str(end)],
        capture_output=True, text=True,
    )
    if r2.returncode != 0:
        return jsonify({"error": f"Retheme step failed: {r2.stderr[-800:]}"}), 500

    # 3. Trim final deck to just the requested slide range
    try:
        trim_to_range(out_path, start, end)
    except Exception as e:
        return jsonify({"error": f"Could not finalize the deck: {e}"}), 500

    src_path.unlink(missing_ok=True)
    work_path.unlink(missing_ok=True)

    download_name = re.sub(r"\.pptx$", "", original_name, flags=re.I) + "_AEJE_Themed.pptx"
    return jsonify({"download_url": f"/api/download/{out_name}", "download_name": download_name,
                     "slide_count": end - start + 1})


@app.route("/api/download/<name>")
def download(name):
    path = OUTPUT_DIR / name
    if not path.exists():
        return "File not found or already cleaned up.", 404
    return send_file(path, as_attachment=True, download_name="AEJE_Themed_Deck.pptx")


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=False)
