import os, sys, base64
from datetime import datetime
from flask import Flask, render_template, request, jsonify

# Make reco.py (at project root) importable from api/
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from reco import run_reco_from_bytes

app = Flask(__name__, template_folder=os.path.join(ROOT, "templates"))
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/run", methods=["POST"])
def run():
    try:
        reco_date_str = request.form.get("reco_date", "").strip()
        bms_file      = request.files.get("bms_file")
        tj_file       = request.files.get("tj_file")

        if not reco_date_str:
            return jsonify({"error": "Please select a reconciliation date."}), 400
        if not bms_file or bms_file.filename == "":
            return jsonify({"error": "Please upload the BMS Ledger file."}), 400
        if not tj_file or tj_file.filename == "":
            return jsonify({"error": "Please upload the TJ Ledger file."}), 400

        for f, label in [(bms_file, "BMS"), (tj_file, "TJ")]:
            ext = os.path.splitext(f.filename)[1].lower()
            if ext not in (".xlsx", ".xls"):
                return jsonify({"error": f"{label} file must be an Excel (.xlsx/.xls) file."}), 400

        bms_bytes = bms_file.read()
        tj_bytes  = tj_file.read()

        result_bytes, out_filename = run_reco_from_bytes(bms_bytes, tj_bytes, reco_date_str)

        date_obj = datetime.strptime(reco_date_str, "%Y-%m-%d")
        return jsonify({
            "success":  True,
            "file_b64": base64.b64encode(result_bytes).decode(),
            "filename": out_filename,
            "date":     date_obj.strftime("%d-%b-%Y"),
        })

    except Exception as exc:
        return jsonify({"error": str(exc)}), 500
