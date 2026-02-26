import os
import re

import pdfplumber
from flask import Flask, jsonify, render_template, request

app = Flask(__name__)


def parse_number(text):
    """Parse a number string with German formatting (dot as thousands, comma as decimal)."""
    if not text:
        return 0.0
    text = text.strip()
    text = text.replace(".", "").replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return 0.0


def process_pdf(pdf_file):
    """Extract and process tax data from a Saxo Bank PDF statement."""
    results = {
        "transactions": [],
        "total_gains": 0.0,
        "total_losses": 0.0,
        "net_result": 0.0,
    }

    with pdfplumber.open(pdf_file) as pdf:
        full_text = ""
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                full_text += page_text + "\n"

    # Extract realized P&L lines: match patterns like "instrument ... amount"
    lines = full_text.split("\n")
    for line in lines:
        # Try to find lines with monetary amounts (German format: 1.234,56 or -1.234,56)
        match = re.findall(r"-?\d{1,3}(?:\.\d{3})*,\d{2}", line)
        if match:
            for amount_str in match:
                amount = parse_number(amount_str)
                if amount > 0:
                    results["total_gains"] += amount
                else:
                    results["total_losses"] += amount
            results["transactions"].append(
                {"line": line.strip(), "amounts": [parse_number(m) for m in match]}
            )

    # total_losses is stored as negative values, so addition yields net result
    results["net_result"] = results["total_gains"] + results["total_losses"]
    return results


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/process", methods=["POST"])
def api_process():
    if "file" not in request.files:
        return jsonify({"error": "Keine Datei hochgeladen"}), 400

    file = request.files["file"]
    if file.filename == "":
        return jsonify({"error": "Keine Datei ausgewählt"}), 400

    if not file.filename.lower().endswith(".pdf"):
        return jsonify({"error": "Nur PDF-Dateien sind erlaubt"}), 400

    try:
        results = process_pdf(file)
        return jsonify(results)
    except Exception as e:
        return jsonify({"error": f"Fehler beim Verarbeiten der PDF: {str(e)}"}), 500


if __name__ == "__main__":
    app.run(debug=os.environ.get("FLASK_DEBUG", "False") == "True")
