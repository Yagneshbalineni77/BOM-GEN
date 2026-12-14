import os
import re
import secrets
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from flask import Flask, redirect, render_template, request, send_file, url_for
from dotenv import load_dotenv
from werkzeug.utils import secure_filename


BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")
ALLOWED_EXTENSIONS = {".xlsx", ".xls"}
UPLOAD_FIELDS = {
    "dne_wood": "Sheesham Wood D&E BOM",
    "dne_teak": "Teak Wood D&E BOM",
    "dne_veneer": "Sheesham Veneer D&E BOM",
    "dne_teak_veneer": "Teak Veneer D&E BOM",
}
PACKAGING_FIELD = "packaging_bom"
PACKAGING_LABEL = "Packaging BOM workbook"
LAYOUT_FIELD = "packaging_layout"
LAYOUT_LABEL = "Packaging layout workbook"

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 64 * 1024 * 1024


@app.context_processor
def provide_access_password_setting():
    return {"access_password_enabled": bool(os.environ.get("APP_ACCESS_PASSWORD"))}


@app.route("/authorize", methods=["GET", "POST"])
def authorize():
    expected_password = os.environ.get("APP_ACCESS_PASSWORD", "")
    if request.method == "GET":
        return render_template("login.html")
    supplied_password = request.form.get("password", "")
    if not expected_password or secrets.compare_digest(supplied_password, expected_password):
        return render_template(
            "index.html",
            upload_fields=UPLOAD_FIELDS,
            access_password=supplied_password,
        )
    return render_template("login.html", error="That password was not accepted."), 401


def safe_product_name(value):
    value = re.sub(r"[^A-Za-z0-9 _.-]", "", value).strip(" .")
    return value[:100]


@app.get("/")
def index():
    if os.environ.get("APP_ACCESS_PASSWORD"):
        return redirect(url_for("authorize"))
    return render_template("index.html", upload_fields=UPLOAD_FIELDS)


@app.post("/generate")
def generate():
    product_name = safe_product_name(request.form.get("product_name", ""))
    sku = request.form.get("sku", "").strip()
    product_type = request.form.get("product_type", "").strip()
    box_mode = request.form.get("box_mode", "single").strip().lower()
    expected_password = os.environ.get("APP_ACCESS_PASSWORD", "")
    supplied_password = request.form.get("access_password", "")

    if expected_password and not secrets.compare_digest(supplied_password, expected_password):
        return render_template("login.html", error="Enter the correct access password to generate the BOM."), 401

    if not product_name or not sku or not product_type or box_mode not in {"single", "multi"}:
        return render_template(
            "index.html",
            upload_fields=UPLOAD_FIELDS,
            error="Enter the product name, SKU prefix, and product type.",
        ), 400

    uploaded = {
        field: request.files.get(field)
        for field in UPLOAD_FIELDS
        if request.files.get(field) and request.files[field].filename
    }
    packaging_file = request.files.get(PACKAGING_FIELD)
    if packaging_file and not packaging_file.filename:
        packaging_file = None
    layout_file = request.files.get(LAYOUT_FIELD)
    if layout_file and not layout_file.filename:
        layout_file = None
    if box_mode == "multi" and not layout_file:
        return render_template("index.html", upload_fields=UPLOAD_FIELDS, error="Upload a packaging layout workbook when multibox is selected."), 400
    if not uploaded:
        return render_template(
            "index.html",
            upload_fields=UPLOAD_FIELDS,
            error="Upload at least one D&E BOM workbook.",
        ), 400

    files_to_validate = dict(uploaded)
    if packaging_file:
        files_to_validate[PACKAGING_FIELD] = packaging_file
    if layout_file:
        files_to_validate[LAYOUT_FIELD] = layout_file
    for field, file in files_to_validate.items():
        if Path(file.filename).suffix.lower() not in ALLOWED_EXTENSIONS:
            label = {PACKAGING_FIELD: PACKAGING_LABEL, LAYOUT_FIELD: LAYOUT_LABEL}.get(field, UPLOAD_FIELDS[field])
            return render_template(
                "index.html",
                upload_fields=UPLOAD_FIELDS,
                error=f"{label} must be an .xlsx or .xls file.",
            ), 400

    required_files = [
        BASE_DIR / "generate_bom.py",
        BASE_DIR / "Master_BOM_Template.xlsx",
    ]
    cutlist_path = BASE_DIR / "MY Revised cutlist.xlsx"
    if not cutlist_path.exists():
        cutlist_path = BASE_DIR / "cutlist_master.xlsx"
    missing = [path.name for path in required_files if not path.exists()]
    if not cutlist_path.exists():
        missing.append("MY Revised cutlist.xlsx (or cutlist_master.xlsx)")
    if missing:
        return render_template(
            "index.html",
            upload_fields=UPLOAD_FIELDS,
            error="Server setup is missing: " + ", ".join(missing),
        ), 500

    run_dir = Path(tempfile.mkdtemp(prefix="bom_run_"))
    try:
        shutil.copy2(BASE_DIR / "generate_bom.py", run_dir / "generate_bom.py")
        shutil.copy2(BASE_DIR / "Master_BOM_Template.xlsx", run_dir / "Master_BOM_Template.xlsx")
        shutil.copy2(cutlist_path, run_dir / cutlist_path.name)

        cmd = [
            os.environ.get("PYTHON_BIN", sys.executable),
            str(run_dir / "generate_bom.py"),
            product_name,
            "--sku", sku,
            "--product-type", product_type,
            "--no-database",
        ]
        for field, file in uploaded.items():
            original_name = secure_filename(file.filename)
            upload_path = run_dir / f"{field}_{original_name}"
            file.save(upload_path)
            option = {
                "dne_wood": "--dne-wood",
                "dne_teak": "--dne-teak",
                "dne_veneer": "--dne-veneer",
                "dne_teak_veneer": "--dne-teak-veneer",
            }[field]
            cmd.extend([option, str(upload_path)])
        if packaging_file:
            package_path = run_dir / f"packaging_{secure_filename(packaging_file.filename)}"
            packaging_file.save(package_path)
            cmd.extend(["--pkg", str(package_path)])
        if layout_file:
            layout_path = run_dir / f"layout_{secure_filename(layout_file.filename)}"
            layout_file.save(layout_path)
            cmd.extend(["--packaging-layout", str(layout_path)])
        cmd.extend(["--box-mode", box_mode])

        env = os.environ.copy()
        result = subprocess.run(
            cmd,
            cwd=run_dir,
            env=env,
            capture_output=True,
            text=True,
            timeout=300,
        )
        output_path = run_dir / f"{product_name}_Final_BOM.xlsx"
        if result.returncode != 0 or not output_path.exists():
            details = (result.stderr or result.stdout or "Generator failed without details.")[-4000:]
            return render_template(
                "index.html",
                upload_fields=UPLOAD_FIELDS,
                error="BOM generation failed. Check the uploaded workbooks and server template/cutlist files.",
                details=details,
            ), 500

        response = send_file(
            output_path,
            as_attachment=True,
            download_name=output_path.name,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        response.call_on_close(lambda: shutil.rmtree(run_dir, ignore_errors=True))
        return response
    except subprocess.TimeoutExpired:
        shutil.rmtree(run_dir, ignore_errors=True)
        return render_template(
            "index.html",
            upload_fields=UPLOAD_FIELDS,
            error="Generation took longer than five minutes and was stopped.",
        ), 504
    except Exception as exc:
        shutil.rmtree(run_dir, ignore_errors=True)
        app.logger.exception("BOM generation request failed")
        return render_template(
            "index.html",
            upload_fields=UPLOAD_FIELDS,
            error=f"Could not generate BOM: {exc}",
        ), 500


@app.errorhandler(413)
def upload_too_large(_error):
    return render_template(
        "index.html",
        upload_fields=UPLOAD_FIELDS,
        error="The combined uploads exceed the 64 MB limit.",
    ), 413


if __name__ == "__main__":
    app.run(host=os.environ.get("WEB_HOST", "127.0.0.1"), port=int(os.environ.get("PORT", "5000")))
