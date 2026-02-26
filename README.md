# SaxoTax

A web application for calculating German capital-gains tax (*Abgeltungsteuer*) from **Saxo Bank** PDF account statements.

## Features

- Upload a Saxo Bank PDF statement directly in the browser
- Automatically parses closed **stock** and **stock-option** transactions
- Identifies open positions and cash flows
- Calculates German tax figures:
  - *Kapitalertragsteuer* (25 %)
  - *Solidaritätszuschlag* (5.5 %)
  - *Kirchensteuer* (optional, configurable %)
- Applies the *Freistellungsauftrag* (tax-free allowance)
- Carries forward option losses (capped at –20 000 € per year)
- Deducts a carried-over loss from the previous year
- Displays a detailed breakdown of every transaction and open position

## Requirements

- Python 3.9 or later
- See `requirements.txt` for Python package dependencies

## Installation

```bash
git clone https://github.com/jankal13/saxotax.git
cd saxotax
pip install -r requirements.txt
```

## Running

```bash
python app.py
```

Then open [http://localhost:5000](http://localhost:5000) in your browser.

To enable debug mode set the environment variable:

```bash
FLASK_DEBUG=True python app.py
```

## Usage

1. Enter your tax configuration in the form:
   | Field | Description | Default |
   |-------|-------------|---------|
   | Steuerjahr | Tax year | 2025 |
   | Kirchensteuer (%) | Church tax rate (e.g. 8 or 9) | 0 |
   | Freistellungsauftrag (€) | Tax-free allowance | 1000 |
   | Verlustvortrag Vorjahr (€) | Loss carried over from previous year | 0 |

2. Click **PDF auswählen & verarbeiten** and choose your Saxo Bank statement PDF.
3. Results are displayed immediately:
   - **Summary cards** — P&L per product type, tax figures, carry-forward
   - **Transactions table** — every parsed closed trade (expandable)
   - **Open positions table** — current unrealised P&L (expandable)

## API

`POST /api/process`

Accepts `multipart/form-data` with:

| Field | Type | Description |
|-------|------|-------------|
| `file` | PDF file | Saxo Bank statement |
| `year` | integer | Tax year (default 2025) |
| `church` | float | Church tax rate in % (default 0) |
| `fsa` | float | *Freistellungsauftrag* in € (default 1000) |
| `prev_loss` | float | Loss carry-forward from previous year in € (default 0) |

Returns JSON with fields `transactions`, `openPositions`, `cashFlows`, `costs`, `optionsPL`, `stocksPL`, `totalPL`, `tradingCosts`, and `taxes`.

## Running Tests

```bash
pip install pytest
pytest
```

## Project Structure

```
saxotax/
├── app.py            # Flask application & PDF parsing logic
├── requirements.txt  # Python dependencies
├── templates/
│   └── index.html    # Single-page frontend
└── tests/
    └── test_app.py   # Unit & integration tests
```

## Disclaimer

This tool is provided for informational purposes only and does **not** constitute tax advice. Always verify results with a qualified tax adviser or the official tax authority (*Finanzamt*).
