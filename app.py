"""
Flask web application for Options Payoff Analyser.
"""
import os
import io
from flask import (
    Flask, request, render_template, send_file,
    jsonify, after_this_request,
)
from werkzeug.utils import secure_filename
from payoff_engine import (
    load_positions, filter_positions,
    get_available_clients, get_available_symbols,
    generate_excel,
)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 10 * 1024 * 1024  # 10 MB upload limit

ALLOWED_EXTENSIONS = {"csv"}


def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


# ------------------------------------------------------------------
# Routes
# ------------------------------------------------------------------

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/preview", methods=["POST"])
def preview():
    """
    Accept a CSV upload and return available clients & symbols as JSON
    so the frontend can populate dropdowns before running the full analysis.
    """
    if "csv_file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400

    f = request.files["csv_file"]
    if f.filename == "" or not allowed_file(f.filename):
        return jsonify({"error": "Please upload a valid .csv file"}), 400

    try:
        df = load_positions(f)
        clients = get_available_clients(df)
        symbols = get_available_symbols(df)
        return jsonify({"clients": clients, "symbols": symbols})
    except Exception as e:
        return jsonify({"error": str(e)}), 422


@app.route("/generate", methods=["POST"])
def generate():
    """
    Accept CSV + parameters, run payoff analysis, return Excel file.
    """
    if "csv_file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400

    f = request.files["csv_file"]
    if f.filename == "" or not allowed_file(f.filename):
        return jsonify({"error": "Please upload a valid .csv file"}), 400

    # --- Parse parameters ---
    nifty_raw = request.form.get("nifty", "").strip()
    if not nifty_raw:
        return jsonify({"error": "Nifty spot price is required"}), 400
    try:
        nifty = int(nifty_raw)
    except ValueError:
        return jsonify({"error": "Nifty spot price must be a whole number"}), 400

    client = request.form.get("client", "").strip() or None
    symbol = request.form.get("symbol", "").strip() or None

    # --- Run engine ---
    try:
        df = load_positions(f)
        df = filter_positions(df, client=client, symbol=symbol)
        excel_buf, expiries = generate_excel(df, nifty)
    except Exception as e:
        return jsonify({"error": str(e)}), 422

    # Build a descriptive filename
    parts = ["payoff"]
    if symbol:
        parts.append(symbol.upper())
    if client:
        parts.append(client.upper())
    parts.append(str(nifty))
    download_name = "_".join(parts) + ".xlsx"

    return send_file(
        excel_buf,
        as_attachment=True,
        download_name=download_name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# ------------------------------------------------------------------
# Entry point
# ------------------------------------------------------------------

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8080))
    app.run(host="0.0.0.0", port=port, debug=False)
