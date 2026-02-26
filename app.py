import io
import os
import re

import pdfplumber
from flask import Flask, jsonify, render_template, request

app = Flask(__name__)

MTHS = r'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec'
DATE = rf'\d{{2}}-(?:{MTHS})-\d{{4}}'

TRADE_RE = re.compile(
    rf'^({DATE})'
    rf'(?:\s+{DATE})?'
    rf'(?:\s+(\d{{10}}))?'
    rf'(?:\s+(Stock Option|Stock))?'
    rf'(.*?)'
    rf'\s+(USD|EUR)'
    rf'\s+(Buy|Sell|Expiry)'
    rf'\s+(OPEN|CLOSE)'
    rf'\s+(-?\d+)'
    rf'\s+([\d.]+)'
    rf'\s+([\d.]+|NaN|-)'
    rf'\s+(-?[\d,]+\.?\d*|-)'
    rf'\s+(-?[\d,]+\.?\d*)'
    rf'\s+(-?[\d,]+\.?\d*|-?\d+)'
    rf'\s+(-?[\d,]+\.?\d*|-?\d+)'
    rf'\s*$'
)

COST_RE = re.compile(
    rf'^({DATE})\s+(?:{DATE}\s+)?(?:-\s+){{1,3}}(Carrying Cost|Custody Fee|VAT)\s+(?:-\s+)?[\d.]+\s+(?:[\d.]+|-)\s+(?:-\s+)?(-?[\d.]+)'
)

CASH_RE = re.compile(
    rf'^({DATE})(?:\s+{DATE})?\s+(?:-\s+){{2}}Cash Amount\s+([\d,]+(?:\.\d+)?)\s+0\.000\s+1\.0000\s+(?:-\s+)?([\d,]+\.?\d*)'
)

SUFFIX_RE = re.compile(r'^(?:[A-Z][a-z]{2}\d{4})?[\d.]+[PC]$')

OPEN_ROW_RE = re.compile(
    rf'^(\d{{10}})\s+(USD|EUR)\s+({DATE})\s+(-?\d+)\s+([\d.]+)\s+([\d.]+)\s+([\d.]+)\s+[\d.]+%\s+(-?[\d,.]+)\s+(-?[\d,.]+)\s+({DATE})\s+([\d.]+)$'
)


def parse_number(val):
    if not val or val == '-':
        return 0.0
    return float(str(val).replace(',', ''))


def process_pdf(file_stream, config):
    """Extract and process tax data from a Saxo Bank PDF statement."""
    transactions, open_positions, cash_flows = [], [], []
    costs = {}
    year = int(config.get('year', 2025))

    with pdfplumber.open(file_stream) as pdf:
        all_lines = []
        for page in pdf.pages:
            text = page.extract_text(layout=True)
            if text:
                for line in text.split('\n'):
                    clean = re.sub(r'\s{2,}', '  ', line.strip())
                    if clean:
                        all_lines.append(clean)

    in_tx = False
    in_holdings = False
    pending_name = ''
    skip_starts = ('Saxo Bank', '/ Phone', 'Page', 'Currency:', 'Account(s)',
                   'Generated', 'This section', 'Trade Date', 'Booked', 'Instrument', 'Total -')

    i = 0
    while i < len(all_lines):
        line = all_lines[i]

        if 'Transactions -' in line and '963303INET' in line:
            in_tx = True
            in_holdings = False
            pending_name = ''
            i += 1
            continue

        if 'Holdings -' in line and '963303INET' in line:
            in_holdings = True
            in_tx = False
            i += 1
            continue

        if line.startswith('Bookings statement') or line.startswith('Closed positions'):
            in_tx = False
            in_holdings = False

        if any(line.startswith(s) for s in skip_starts):
            i += 1
            continue

        if in_tx:
            cm = CASH_RE.search(line)
            if cm:
                cash_flows.append({"date": cm.group(1), "amount": parse_number(cm.group(3))})
                pending_name = ''
                i += 1
                continue

            costm = COST_RE.search(line)
            if costm:
                c_type = costm.group(2).replace(' ', '')
                costs[c_type] = costs.get(c_type, 0.0) + parse_number(costm.group(3))
                pending_name = ''
                i += 1
                continue

            tm = TRADE_RE.search(line)
            if tm:
                middle = tm.group(4).strip()
                instrument = f"{pending_name} {middle}".strip()

                suffix = ""
                ni = i + 1
                while ni < len(all_lines) and any(all_lines[ni].startswith(s) for s in skip_starts):
                    ni += 1
                if ni < len(all_lines) and SUFFIX_RE.match(all_lines[ni].strip()):
                    suffix = all_lines[ni].strip()
                    i = ni

                if suffix:
                    instrument = f"{instrument} {suffix}".strip()
                instrument = re.sub(r'\s+', ' ', instrument)

                product = "StockOption" if tm.group(3) == "Stock Option" else tm.group(3)

                transactions.append({
                    "date": tm.group(1),
                    "tradeId": tm.group(2) or '',
                    "product": product or '',
                    "instrument": instrument,
                    "currency": tm.group(5),
                    "type": tm.group(6),
                    "openClose": tm.group(7),
                    "qty": int(tm.group(8) or 0),
                    "price": float(tm.group(9) or 0),
                    "realizedPL": parse_number(tm.group(11)),
                    "bookedAmount": parse_number(tm.group(12)),
                    "bookedCosts": parse_number(tm.group(13))
                })
                pending_name = ''
                i += 1
                continue

            if re.match(r'^[A-Z][a-zA-Z\s&.,]+(?:Inc\.|Co\.|Corp\.)?.*$', line) and len(line) < 60:
                pending_name = line.strip()
            else:
                pending_name = ''

        if in_holdings:
            om = OPEN_ROW_RE.search(line)
            if om:
                instr_name = ""
                for j in range(i - 1, max(-1, i - 4), -1):
                    prev = all_lines[j]
                    if not any(prev.startswith(s) for s in skip_starts) and re.match(r'^[A-Z]', prev):
                        instr_name = re.sub(r'\s+[A-Z]+/[A-Z0-9]+[:.]\w+.*$', '', prev).strip()
                        break

                suffix2 = ""
                if i + 1 < len(all_lines):
                    sfx_m = re.match(r'^([A-Z][a-z]{2}\d{4}[\d.]+[PC])', all_lines[i + 1].strip())
                    if sfx_m:
                        suffix2 = sfx_m.group(1)

                final_instr = f"{instr_name} {suffix2}".strip()

                open_positions.append({
                    "posId": om.group(1), "currency": om.group(2), "openDate": om.group(3),
                    "qty": int(om.group(4)), "openPrice": float(om.group(5)),
                    "currentPrice": float(om.group(6)), "unrealPL": parse_number(om.group(8)),
                    "marketValue": parse_number(om.group(9)), "expiry": om.group(10),
                    "strike": float(om.group(11)), "instrument": final_instr
                })

        i += 1

    closed = [t for t in transactions if t.get('openClose') == 'CLOSE']
    options_pl = sum(t.get('realizedPL', 0) for t in closed if t.get('product') == 'StockOption')
    stocks_pl = sum(t.get('realizedPL', 0) for t in closed if t.get('product') == 'Stock')

    commissions = costs.get('CarryingCost', 0.0)
    exchange_fees = costs.get('CustodyFee', 0.0)

    church = float(config.get('church', 0)) / 100
    fsa = float(config.get('fsa', 1000))
    prev_loss = float(config.get('prev_loss', 0))

    opt_gains = max(0, options_pl)
    opt_losses = min(0, options_pl)

    used_prev = min(prev_loss, opt_gains)
    net_opt_gains = opt_gains - used_prev
    offset_loss = max(opt_losses, -20000)
    carryforward = opt_losses - offset_loss

    net_opt_pl = net_opt_gains + offset_loss
    total_gross = net_opt_pl + stocks_pl
    taxable_base = max(0, total_gross - fsa)

    kest = taxable_base * 0.25
    soli = kest * 0.055
    kist = kest * church
    total_tax = kest + soli + kist

    return {
        "year": year,
        "transactions": transactions,
        "openPositions": open_positions,
        "cashFlows": cash_flows,
        "costs": costs,
        "optionsPL": options_pl,
        "stocksPL": stocks_pl,
        "totalPL": options_pl + stocks_pl,
        "tradingCosts": commissions + exchange_fees,
        "taxes": {
            "totalTax": total_tax,
            "taxableBase": taxable_base,
            "carryforward": carryforward,
            "kest": kest,
            "soli": soli,
            "kist": kist,
            "fsaUsed": min(fsa, max(0, total_gross)),
            "usedPrev": used_prev
        }
    }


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

    config = {
        "year": request.form.get('year', 2025),
        "church": request.form.get('church', 0),
        "fsa": request.form.get('fsa', 1000),
        "prev_loss": request.form.get('prev_loss', 0)
    }

    try:
        file_bytes = io.BytesIO(file.read())
        results = process_pdf(file_bytes, config)
        return jsonify(results)
    except Exception as e:
        return jsonify({"error": f"Fehler beim Verarbeiten der PDF: {str(e)}"}), 500


if __name__ == "__main__":
    app.run(debug=os.environ.get("FLASK_DEBUG", "False") == "True")
