import os, sys, base64
from datetime import datetime
from flask import Flask, render_template, request, jsonify

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from reco import run_reco

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50 MB

BASE_DIR      = os.path.dirname(os.path.abspath(__file__))
BMS_FOLDER    = os.path.join(BASE_DIR, "BMS Ledger")
TJ_FOLDER     = os.path.join(BASE_DIR, "TJ Ledger")
OUTPUT_FOLDER = os.path.join(BASE_DIR, "Reco Result")

for _folder in [BMS_FOLDER, TJ_FOLDER, OUTPUT_FOLDER]:
    os.makedirs(_folder, exist_ok=True)


def _clear_folder(folder):
    for f in os.listdir(folder):
        fp = os.path.join(folder, f)
        if os.path.isfile(fp):
            os.remove(fp)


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

        date_obj     = datetime.strptime(reco_date_str, "%Y-%m-%d")
        file_tag     = date_obj.strftime("%d%m%Y")
        bms_filename = f"BMS_Ledger_{file_tag}.xlsx"

        # Save to local folders (keeps a copy on disk)
        _clear_folder(BMS_FOLDER)
        _clear_folder(TJ_FOLDER)
        bms_file.save(os.path.join(BMS_FOLDER, bms_filename))
        tj_ext = os.path.splitext(tj_file.filename)[1].lower() or ".xlsx"
        tj_file.save(os.path.join(TJ_FOLDER, f"TJ_Ledger{tj_ext}"))

        run_reco()

        out_filename = f"TJ_BMS_Reco_{file_tag}.xlsx"
        out_path     = os.path.join(OUTPUT_FOLDER, out_filename)
        if not os.path.exists(out_path):
            return jsonify({"error": "Output file was not generated. Please check your input files."}), 500

        with open(out_path, "rb") as fh:
            file_b64 = base64.b64encode(fh.read()).decode()

        return jsonify({
            "success":  True,
            "file_b64": file_b64,
            "filename": out_filename,
            "date":     date_obj.strftime("%d-%b-%Y"),
        })

    except Exception as exc:
        return jsonify({"error": str(exc)}), 500


if __name__ == "__main__":
    print("\n  TJ -> BMS Reco Tool is running")
    print("  Open your browser at:  http://localhost:5000\n")
    app.run(debug=False, port=5000)
