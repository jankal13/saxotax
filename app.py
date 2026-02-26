import io
import os
import re
import csv

import pdfplumber
from flask import Flask, jsonify, render_template, request, send_file
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

app = Flask(__name__)

HEADER_FILL = PatternFill(fill_type="solid", start_color="1F2937", end_color="1F2937")
HEADER_FONT = Font(color="FFFFFF", bold=True)
BOLD_FONT = Font(bold=True)
MONEY_FORMAT = '#,##0.00 [$€-407]'
POSITIVE_FONT = Font(color="FF008000")
NEGATIVE_FONT = Font(color="FFC00000")

MTHS = r'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec'
DATE = rf'\d{{2}}-(?:{MTHS})-\d{{4}}'

TRADE_RE = re.compile(
    rf'^({DATE})'
    rf'(?:\s+{DATE})?'
    rf'(?:\s+(\d{{10}}))?'
    rf'(?:\s+(Stock Option|StockOption|Stock))?'
    rf'(.*?)'
    rf'\s+([A-Z]{{3}})'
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
    rf'^({DATE})\s+(?:{DATE}\s+)?(?:-\s+){{1,3}}(Carrying\s*Cost|CarryingCost|Custody\s*Fee|CustodyFee|VAT)\s+(?:-\s+)?[\d.]+\s+(?:[\d.]+|-)\s+(?:-\s+)?(-?[\d.]+)'
)

CASH_RE = re.compile(
    rf'^({DATE})(?:\s+{DATE})?\s+(?:-\s+){{2}}Cash\s*Amount\s+([\d,]+(?:\.\d+)?)\s+0\.000\s+1\.0000\s+(?:-\s+)?([\d,]+\.?\d*)'
)

SUFFIX_RE = re.compile(r'^(?:[A-Z][a-z]{2}\d{4})?[\d.]+[PC]$')

OPEN_ROW_RE = re.compile(
    rf'^(\d{{10}})\s+([A-Z]{{3}})\s+({DATE})\s+(-?\d+)\s+([\d.]+)\s+([\d.]+)\s+([\d.]+)\s+[\d.]+%\s+(-?[\d,.]+)\s+(-?[\d,.]+)\s+({DATE})\s+([\d.]+)$'
)

TX_SECTION_RE = re.compile(r'Transactions\s*-\s*.*963303INET', re.IGNORECASE)
HOLDINGS_SECTION_RE = re.compile(r'Holdings\s*-\s*.*963303INET', re.IGNORECASE)
BOOKINGS_END_RE = re.compile(r'^Bookings\s*statement', re.IGNORECASE)
CLOSED_POS_RE = re.compile(r'^Closed\s*positions', re.IGNORECASE)
SECTION_ACCOUNT_CCY_RE = re.compile(r',\s*([A-Z]{3})\s*$', re.IGNORECASE)
TOTAL_TX_RE = re.compile(
    r'^Total\s+(?:-\s+){8,}(-?[\d,]+\.?\d*)\s+(-?[\d,]+\.?\d*)\s+(-?[\d,]+\.?\d*)\s+(-?[\d,]+\.?\d*)$',
    re.IGNORECASE,
)


def parse_number(val):
    if not val or val == '-':
        return 0.0
    return float(str(val).replace(',', ''))


def parse_optional_number(val):
    if val is None:
        return None
    clean = str(val).strip()
    if clean in {'', '-', 'NaN'}:
        return None
    try:
        return float(clean.replace(',', ''))
    except ValueError:
        return None


def convert_amount_to_base(amount, source_currency, base_currency, conversion_rate):
    if base_currency and source_currency == base_currency:
        return amount
    if conversion_rate and conversion_rate > 0:
        return amount * conversion_rate
    return amount


def _build_filing_info(year, taxes, total_gross, options_pl, stocks_pl, trading_costs):
    return [
        {
            "field": "Anlage KAP - Kapitalerträge gesamt",
            "value": round(total_gross, 2),
            "note": f"Realisierte Erträge für {year} vor Abgeltungsteuer"
        },
        {
            "field": "Anlage KAP - Aktienergebnis",
            "value": round(stocks_pl, 2),
            "note": "Getrennter Verlustverrechnungstopf für Aktien"
        },
        {
            "field": "Anlage KAP - Termingeschäfte",
            "value": round(options_pl, 2),
            "note": "Optionsergebnis gemäß §20 Abs. 6 EStG"
        },
        {
            "field": "Verlustvortrag Termingeschäfte (neu)",
            "value": round(taxes.get("carryforward", 0.0), 2),
            "note": "In Folgejahr übernehmen (max. 20.000 € jährlich verrechenbar)"
        },
        {
            "field": "Freistellungsauftrag genutzt",
            "value": round(taxes.get("fsaUsed", 0.0), 2),
            "note": "Bereits in Steuerbasis berücksichtigt"
        },
        {
            "field": "Steuerpflichtige Bemessungsgrundlage",
            "value": round(taxes.get("taxableBase", 0.0), 2),
            "note": "Ausgangswert für Abgeltungsteuer"
        },
        {
            "field": "Kapitalertragsteuer (25%)",
            "value": round(taxes.get("kest", 0.0), 2),
            "note": "Anlage KAP / Steueranrechnung prüfen"
        },
        {
            "field": "Solidaritätszuschlag",
            "value": round(taxes.get("soli", 0.0), 2),
            "note": "5,5% auf die Kapitalertragsteuer"
        },
        {
            "field": "Kirchensteuer",
            "value": round(taxes.get("kist", 0.0), 2),
            "note": "Abhängig vom Bundesland (8% / 9%)"
        },
        {
            "field": "Gesamte Steuerlast",
            "value": round(taxes.get("totalTax", 0.0), 2),
            "note": "Summe aus KESt + Soli + Kirchensteuer"
        },
        {
            "field": "Hinweis",
            "value": "",
            "note": "Bitte Werte mit Steuerunterlagen/Broker-Steuerreport abgleichen; keine Steuerberatung"
        },
        {
            "field": "Handelskosten (Info)",
            "value": round(trading_costs, 2),
            "note": "Im Brokerreport enthalten, steuerliche Abzugsfähigkeit im Einzelfall prüfen"
        },
    ]


def _build_elster_rows(filing_info):
    field_map = {
        "Anlage KAP - Kapitalerträge gesamt": "Anlage KAP - Kapitalerträge",
        "Anlage KAP - Aktienergebnis": "Anlage KAP - Aktienveräußerung",
        "Anlage KAP - Termingeschäfte": "Anlage KAP - Termingeschäfte",
        "Verlustvortrag Termingeschäfte (neu)": "Verlustvortrag / Anlage KAP",
        "Freistellungsauftrag genutzt": "Anlage KAP - Sparer-Pauschbetrag",
        "Steuerpflichtige Bemessungsgrundlage": "Interne Berechnungsbasis",
        "Kapitalertragsteuer (25%)": "Anlage KAP - Steuerabzug",
        "Solidaritätszuschlag": "Anlage KAP - Steuerabzug",
        "Kirchensteuer": "Anlage KAP - Steuerabzug",
        "Gesamte Steuerlast": "Interne Kontrollsumme",
        "Handelskosten (Info)": "Nur Hinweis / Nachweisunterlagen",
    }

    rows = []
    for item in filing_info:
        field = item.get("field", "")
        rows.append({
            "taxField": field,
            "elsterArea": field_map.get(field, "Prüfen / manuell zuordnen"),
            "value": item.get("value", ""),
            "note": item.get("note", ""),
        })

    rows.append({
        "taxField": "Hinweis",
        "elsterArea": "Finale Eintragung",
        "value": "",
        "note": "ELSTER-Feldbezeichnungen können sich je Steuerjahr ändern; bitte final im Formular prüfen.",
    })
    return rows


def _build_elster_compact_rows(filing_info):
    compact_rows = []
    for item in filing_info:
        field = item.get("field", "")
        value = item.get("value", "")
        if field in {"Hinweis", "Handelskosten (Info)"}:
            continue
        compact_rows.append({
            "feld": field,
            "wert": value,
        })
    return compact_rows


def _build_quality_checks(transactions, open_positions, cash_flows, costs, section_hits, currency_summary):
    checks = []

    checks.append({
        "name": "Transaktionssektion erkannt",
        "status": "ok" if section_hits.get("transactions", 0) > 0 else "warn",
        "value": section_hits.get("transactions", 0),
        "hint": "Wenn 0: PDF-Format ggf. geändert oder kein Transaktionsblock vorhanden",
    })
    checks.append({
        "name": "Holdings-Sektion erkannt",
        "status": "ok" if section_hits.get("holdings", 0) > 0 else "warn",
        "value": section_hits.get("holdings", 0),
        "hint": "Wenn 0: keine offenen Positionen oder anderes Layout",
    })
    checks.append({
        "name": "Transaktionen extrahiert",
        "status": "ok" if len(transactions) > 0 else "warn",
        "value": len(transactions),
        "hint": "Bei 0 bitte Tax-Debug aktivieren und PDF prüfen",
    })
    checks.append({
        "name": "Offene Positionen extrahiert",
        "status": "ok" if len(open_positions) > 0 else "info",
        "value": len(open_positions),
        "hint": "Kann am Jahresende legitimerweise 0 sein",
    })
    checks.append({
        "name": "Cashflows extrahiert",
        "status": "ok" if len(cash_flows) > 0 else "info",
        "value": len(cash_flows),
        "hint": "Kann 0 sein, wenn keine Ein-/Auszahlungen vorhanden",
    })
    checks.append({
        "name": "Kostenblöcke extrahiert",
        "status": "ok" if len(costs) > 0 else "info",
        "value": len(costs),
        "hint": "Prüfen, ob Report Kostenzeilen enthält",
    })
    checks.append({
        "name": "Währungen im Report",
        "status": "ok" if not currency_summary.get("mixedCurrency") else "info",
        "value": ",".join(currency_summary.get("seenCurrencies", [])) or "-",
        "hint": f"Basiswährung: {currency_summary.get('baseCurrency') or '-'}",
    })
    checks.append({
        "name": "Nicht konvertierte Fremdwährungszeilen",
        "status": "ok" if currency_summary.get("unconvertedRows", 0) == 0 else "warn",
        "value": currency_summary.get("unconvertedRows", 0),
        "hint": "Ohne ConversionRate erfolgt keine FX-Umrechnung",
    })
    return checks


def _build_csv_report(results):
    out = io.StringIO()
    writer = csv.writer(out, delimiter=';')

    taxes = results.get("taxes", {})
    writer.writerow(["SaxoTax Export"])
    writer.writerow(["Steuerjahr", results.get("year")])
    writer.writerow([])

    writer.writerow(["Übersicht", "Wert"])
    writer.writerow(["Optionen G/V", results.get("optionsPL", 0.0)])
    writer.writerow(["Aktien G/V", results.get("stocksPL", 0.0)])
    writer.writerow(["Gesamt G/V", results.get("totalPL", 0.0)])
    writer.writerow(["Steuerpflichtige Basis", taxes.get("taxableBase", 0.0)])
    writer.writerow(["Gesamte Steuerlast", taxes.get("totalTax", 0.0)])
    writer.writerow([])

    writer.writerow(["Transaktionen"])
    tx = results.get("transactions", [])
    if tx:
        headers = list(tx[0].keys())
        writer.writerow(headers)
        for row in tx:
            writer.writerow([row.get(h, "") for h in headers])
    else:
        writer.writerow(["Keine Daten"])
    writer.writerow([])

    writer.writerow(["Steuerhilfe"])
    filing_info = results.get("filingInfo", [])
    if filing_info:
        headers = list(filing_info[0].keys())
        writer.writerow(headers)
        for row in filing_info:
            writer.writerow([row.get(h, "") for h in headers])
    else:
        writer.writerow(["Keine Daten"])

    writer.writerow([])
    writer.writerow(["Nicht konvertierte FX-Transaktionen"])
    unconverted_rows = results.get("unconvertedTransactions", [])
    if unconverted_rows:
        headers = list(unconverted_rows[0].keys())
        writer.writerow(headers)
        for row in unconverted_rows:
            writer.writerow([row.get(h, "") for h in headers])
    else:
        writer.writerow(["Keine Daten"])

    return out.getvalue().encode("utf-8-sig")


def _autosize_worksheet(ws):
    for col_cells in ws.columns:
        max_len = 0
        for cell in col_cells:
            if cell.value is None:
                continue
            max_len = max(max_len, len(str(cell.value)))
        col_letter = get_column_letter(col_cells[0].column)
        ws.column_dimensions[col_letter].width = min(max(max_len + 2, 12), 60)


def _style_header_row(ws):
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="left", vertical="center")


def _apply_money_cell_style(cell, value):
    cell.number_format = MONEY_FORMAT
    is_bold = bool(cell.font and cell.font.bold)
    if value > 0:
        cell.font = Font(color=POSITIVE_FONT.color, bold=is_bold)
    elif value < 0:
        cell.font = Font(color=NEGATIVE_FONT.color, bold=is_bold)


def _append_table_sheet(workbook, title, rows, money_columns=None, bold_row_predicate=None):
    money_columns = set(money_columns or [])
    ws = workbook.create_sheet(title=title)
    if not rows:
        ws.append(["Keine Daten"])
        _autosize_worksheet(ws)
        return

    headers = list(rows[0].keys())
    ws.append(headers)
    _style_header_row(ws)
    ws.freeze_panes = "A2"

    for row in rows:
        ws.append([row.get(h, "") for h in headers])

    for row_idx in range(2, ws.max_row + 1):
        row_data = {
            headers[col_idx - 1]: ws.cell(row=row_idx, column=col_idx).value
            for col_idx in range(1, len(headers) + 1)
        }

        if bold_row_predicate and bold_row_predicate(row_data):
            for col_idx in range(1, len(headers) + 1):
                ws.cell(row=row_idx, column=col_idx).font = BOLD_FONT

        for col_idx, header in enumerate(headers, start=1):
            value = ws.cell(row=row_idx, column=col_idx).value
            if header in money_columns and isinstance(value, (int, float)):
                _apply_money_cell_style(ws.cell(row=row_idx, column=col_idx), value)

    ws.auto_filter.ref = ws.dimensions
    _autosize_worksheet(ws)


def _build_excel_report(results, source_filename):
    workbook = Workbook()
    overview = workbook.active
    overview.title = "Übersicht"

    taxes = results.get("taxes", {})
    overview_rows = [
        ("Datei", source_filename),
        ("Steuerjahr", results.get("year")),
        ("Optionen G/V", results.get("optionsPL", 0.0)),
        ("Aktien G/V", results.get("stocksPL", 0.0)),
        ("Gesamt G/V", results.get("totalPL", 0.0)),
        ("Handelskosten", results.get("tradingCosts", 0.0)),
        ("Steuerpflichtige Basis", taxes.get("taxableBase", 0.0)),
        ("Kapitalertragsteuer", taxes.get("kest", 0.0)),
        ("Solidaritätszuschlag", taxes.get("soli", 0.0)),
        ("Kirchensteuer", taxes.get("kist", 0.0)),
        ("Gesamte Steuerlast", taxes.get("totalTax", 0.0)),
        ("Verlustvortrag (neu)", taxes.get("carryforward", 0.0)),
    ]
    overview.append(["Kennzahl", "Wert"])
    _style_header_row(overview)
    overview.freeze_panes = "A2"

    for key, value in overview_rows:
        overview.append([key, value])

    highlight_keys = {"Gesamt G/V", "Steuerpflichtige Basis", "Gesamte Steuerlast"}
    for row_idx in range(2, overview.max_row + 1):
        key_cell = overview.cell(row=row_idx, column=1)
        value_cell = overview.cell(row=row_idx, column=2)

        if isinstance(value_cell.value, (int, float)):
            _apply_money_cell_style(value_cell, value_cell.value)

        if key_cell.value in highlight_keys:
            key_cell.font = BOLD_FONT
            value_cell.font = BOLD_FONT

    overview.auto_filter.ref = overview.dimensions
    _autosize_worksheet(overview)

    _append_table_sheet(
        workbook,
        "Transaktionen",
        results.get("transactions", []),
        money_columns={"price", "realizedPL", "bookedAmount", "bookedCosts"},
    )
    _append_table_sheet(
        workbook,
        "OffenePositionen",
        results.get("openPositions", []),
        money_columns={"openPrice", "currentPrice", "unrealPL", "marketValue", "strike"},
    )
    _append_table_sheet(
        workbook,
        "Einzahlungen",
        results.get("cashFlows", []),
        money_columns={"amount"},
    )

    costs = results.get("costs", {})
    cost_rows = [{"costType": k, "amount": v} for k, v in costs.items()]
    _append_table_sheet(
        workbook,
        "Kosten",
        cost_rows,
        money_columns={"amount"},
    )
    _append_table_sheet(
        workbook,
        "Steuerhilfe",
        results.get("filingInfo", []),
        money_columns={"value"},
        bold_row_predicate=lambda row: row.get("field") == "Gesamte Steuerlast",
    )
    _append_table_sheet(
        workbook,
        "ElsterZuordnung",
        _build_elster_rows(results.get("filingInfo", [])),
        money_columns={"value"},
    )
    _append_table_sheet(
        workbook,
        "ElsterKompakt",
        _build_elster_compact_rows(results.get("filingInfo", [])),
        money_columns={"wert"},
    )
    _append_table_sheet(
        workbook,
        "Qualitaetschecks",
        results.get("qualityChecks", []),
    )
    _append_table_sheet(
        workbook,
        "UnconvertedFX",
        results.get("unconvertedTransactions", []),
        money_columns={"realizedPL"},
    )

    out = io.BytesIO()
    workbook.save(out)
    out.seek(0)
    return out


def process_pdf(file_stream, config):
    """Extract and process tax data from a Saxo Bank PDF statement."""
    transactions, open_positions, cash_flows = [], [], []
    costs = {}
    unconverted_transactions = []
    year = int(config.get('year', 2025))
    debug_mode = str(config.get('debug', 'false')).lower() in {'1', 'true', 'yes', 'on'}
    fx_mode = str(config.get('fx_mode', 'auto')).lower()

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
    section_hits = {"transactions": 0, "holdings": 0}
    account_currency = str(config.get('base_currency', '')).strip().upper() or None
    seen_currencies = set()
    unconverted_rows = 0
    reported_total_realized_pl = None
    skip_starts = ('Saxo Bank', '/ Phone', 'Page', 'Currency:', 'Account(s)',
                   'Generated', 'This section', 'Trade Date', 'Booked', 'Instrument', 'Total -')

    i = 0
    while i < len(all_lines):
        line = all_lines[i]

        if TX_SECTION_RE.search(line):
            in_tx = True
            in_holdings = False
            section_hits["transactions"] += 1
            section_ccy_m = SECTION_ACCOUNT_CCY_RE.search(line)
            if section_ccy_m:
                account_currency = section_ccy_m.group(1).upper()
            pending_name = ''
            i += 1
            continue

        if HOLDINGS_SECTION_RE.search(line):
            in_holdings = True
            in_tx = False
            section_hits["holdings"] += 1
            section_ccy_m = SECTION_ACCOUNT_CCY_RE.search(line)
            if section_ccy_m and not account_currency:
                account_currency = section_ccy_m.group(1).upper()
            i += 1
            continue

        if BOOKINGS_END_RE.search(line) or CLOSED_POS_RE.search(line):
            in_tx = False
            in_holdings = False

        if any(line.startswith(s) for s in skip_starts):
            i += 1
            continue

        if in_tx:
            totalm = TOTAL_TX_RE.search(line)
            if totalm:
                reported_total_realized_pl = parse_number(totalm.group(1))
                pending_name = ''
                i += 1
                continue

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

                raw_product = (tm.group(3) or '').replace(' ', '')
                if raw_product == 'StockOption':
                    product = 'StockOption'
                elif raw_product == 'Stock':
                    product = 'Stock'
                else:
                    product = ''

                tx_currency = (tm.group(5) or '').upper()
                seen_currencies.add(tx_currency)
                conversion_rate = parse_optional_number(tm.group(10))
                realized_pl = parse_number(tm.group(11))
                realized_pl_converted = convert_amount_to_base(
                    realized_pl,
                    tx_currency,
                    account_currency,
                    conversion_rate,
                )
                if account_currency and tx_currency != account_currency and conversion_rate is None and realized_pl != 0:
                    unconverted_rows += 1

                tx_row = {
                    "date": tm.group(1),
                    "tradeId": tm.group(2) or '',
                    "product": product or '',
                    "instrument": instrument,
                    "currency": tx_currency,
                    "accountCurrency": account_currency or '',
                    "type": tm.group(6),
                    "openClose": tm.group(7),
                    "qty": int(tm.group(8) or 0),
                    "price": float(tm.group(9) or 0),
                    "conversionRate": conversion_rate,
                    "realizedPL": realized_pl,
                    "realizedPLConverted": realized_pl_converted,
                    "realizedPLBase": realized_pl,
                    "bookedAmount": parse_number(tm.group(12)),
                    "bookedCosts": parse_number(tm.group(13))
                }
                transactions.append(tx_row)

                if account_currency and tx_currency != account_currency and conversion_rate is None and realized_pl != 0:
                    unconverted_transactions.append({
                        "date": tx_row["date"],
                        "tradeId": tx_row["tradeId"],
                        "instrument": tx_row["instrument"],
                        "currency": tx_row["currency"],
                        "accountCurrency": tx_row["accountCurrency"],
                        "realizedPL": tx_row["realizedPL"],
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
    total_raw_realized = sum(t.get('realizedPL', 0) for t in closed)
    total_converted_realized = sum(t.get('realizedPLConverted', t.get('realizedPL', 0)) for t in closed)

    if fx_mode not in {'auto', 'raw', 'converted'}:
        fx_mode = 'auto'

    if fx_mode == 'raw':
        selected_fx_mode = 'raw'
    elif fx_mode == 'converted':
        selected_fx_mode = 'converted'
    else:
        if reported_total_realized_pl is not None:
            diff_raw = abs(total_raw_realized - reported_total_realized_pl)
            diff_converted = abs(total_converted_realized - reported_total_realized_pl)
            selected_fx_mode = 'converted' if diff_converted + 1e-9 < diff_raw else 'raw'
        else:
            selected_fx_mode = 'raw'

    for tx in transactions:
        tx['realizedPLBase'] = tx.get('realizedPLConverted', tx.get('realizedPL', 0)) if selected_fx_mode == 'converted' else tx.get('realizedPL', 0)

    options_pl = sum(t.get('realizedPLBase', t.get('realizedPL', 0)) for t in closed if t.get('product') == 'StockOption')
    stocks_pl = sum(t.get('realizedPLBase', t.get('realizedPL', 0)) for t in closed if t.get('product') == 'Stock')

    currency_summary = {
        "baseCurrency": account_currency or "",
        "seenCurrencies": sorted(c for c in seen_currencies if c),
        "mixedCurrency": len([c for c in seen_currencies if c]) > 1,
        "unconvertedRows": unconverted_rows,
        "fxModeSelected": selected_fx_mode,
        "fxModeRequested": fx_mode,
        "reportedTotalRealizedPL": reported_total_realized_pl,
        "rawTotalRealizedPL": total_raw_realized,
        "convertedTotalRealizedPL": total_converted_realized,
    }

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

    result = {
        "year": year,
        "transactions": transactions,
        "openPositions": open_positions,
        "cashFlows": cash_flows,
        "costs": costs,
        "optionsPL": options_pl,
        "stocksPL": stocks_pl,
        "totalPL": options_pl + stocks_pl,
        "tradingCosts": commissions + exchange_fees,
        "currencySummary": currency_summary,
        "unconvertedTransactions": unconverted_transactions,
        "taxes": {
            "totalTax": total_tax,
            "taxableBase": taxable_base,
            "carryforward": carryforward,
            "kest": kest,
            "soli": soli,
            "kist": kist,
            "fsaUsed": min(fsa, max(0, total_gross)),
            "usedPrev": used_prev
        },
        "filingInfo": _build_filing_info(
            year,
            {
                "totalTax": total_tax,
                "taxableBase": taxable_base,
                "carryforward": carryforward,
                "kest": kest,
                "soli": soli,
                "kist": kist,
                "fsaUsed": min(fsa, max(0, total_gross)),
                "usedPrev": used_prev,
            },
            total_gross,
            options_pl,
            stocks_pl,
            commissions + exchange_fees,
        ),
        "qualityChecks": _build_quality_checks(
            transactions,
            open_positions,
            cash_flows,
            costs,
            section_hits,
            currency_summary,
        ),
        "parseStats": {
            "lineCount": len(all_lines),
            "sectionTransactions": section_hits.get("transactions", 0),
            "sectionHoldings": section_hits.get("holdings", 0),
            "transactionRows": len(transactions),
            "openPositionRows": len(open_positions),
            "cashFlowRows": len(cash_flows),
            "costRows": len(costs),
            "baseCurrency": account_currency or "",
            "currenciesSeen": sorted(c for c in seen_currencies if c),
            "unconvertedCurrencyRows": unconverted_rows,
        },
    }

    if debug_mode:
        result["taxDebug"] = {
            "inputs": {
                "churchRate": church,
                "fsa": fsa,
                "prevLoss": prev_loss
            },
            "intermediate": {
                "optionsPL": options_pl,
                "stocksPL": stocks_pl,
                "optGains": opt_gains,
                "optLosses": opt_losses,
                "usedPrev": used_prev,
                "netOptGains": net_opt_gains,
                "offsetLoss": offset_loss,
                "carryforward": carryforward,
                "netOptPL": net_opt_pl,
                "totalGross": total_gross,
                "taxableBase": taxable_base,
                "kest": kest,
                "soli": soli,
                "kist": kist,
                "totalTax": total_tax
            }
        }

    return result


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
        "prev_loss": request.form.get('prev_loss', 0),
        "debug": request.form.get('debug', 'false'),
        "fx_mode": request.form.get('fx_mode', 'auto')
    }

    try:
        file_bytes = io.BytesIO(file.read())
        results = process_pdf(file_bytes, config)
        return jsonify(results)
    except Exception as e:
        app.logger.exception("PDF processing failed")
        return jsonify({"error": f"Fehler beim Verarbeiten der PDF: {str(e)}"}), 500


@app.route("/api/export", methods=["POST"])
def api_export():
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
        "prev_loss": request.form.get('prev_loss', 0),
        "debug": request.form.get('debug', 'false'),
        "fx_mode": request.form.get('fx_mode', 'auto')
    }

    try:
        file_bytes = io.BytesIO(file.read())
        results = process_pdf(file_bytes, config)
        excel_stream = _build_excel_report(results, file.filename)
        download_name = f"SaxoTax_Report_{results.get('year', 'export')}.xlsx"
        return send_file(
            excel_stream,
            as_attachment=True,
            download_name=download_name,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        app.logger.exception("Excel export failed")
        return jsonify({"error": f"Fehler beim Export: {str(e)}"}), 500


@app.route("/api/export/csv", methods=["POST"])
def api_export_csv():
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
        "prev_loss": request.form.get('prev_loss', 0),
        "debug": request.form.get('debug', 'false'),
        "fx_mode": request.form.get('fx_mode', 'auto')
    }

    try:
        file_bytes = io.BytesIO(file.read())
        results = process_pdf(file_bytes, config)
        csv_bytes = _build_csv_report(results)
        return send_file(
            io.BytesIO(csv_bytes),
            as_attachment=True,
            download_name=f"SaxoTax_Report_{results.get('year', 'export')}.csv",
            mimetype="text/csv"
        )
    except Exception as e:
        app.logger.exception("CSV export failed")
        return jsonify({"error": f"Fehler beim CSV-Export: {str(e)}"}), 500


if __name__ == "__main__":
    app.run(debug=os.environ.get("FLASK_DEBUG", "False") == "True")
