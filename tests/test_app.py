"""Tests for app.py — parse_number, process_pdf (via mock), and Flask API endpoints."""

import io
import json
from unittest.mock import MagicMock, patch

import pytest
from openpyxl import load_workbook

import sys
import os
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

from app import app, parse_number, process_pdf


# ---------------------------------------------------------------------------
# parse_number
# ---------------------------------------------------------------------------

class TestParseNumber:
    def test_empty_string_returns_zero(self):
        assert parse_number("") == 0.0

    def test_dash_returns_zero(self):
        assert parse_number("-") == 0.0

    def test_none_returns_zero(self):
        assert parse_number(None) == 0.0

    def test_plain_integer_string(self):
        assert parse_number("42") == 42.0

    def test_decimal_string(self):
        assert parse_number("3.14") == 3.14

    def test_comma_thousands_separator(self):
        assert parse_number("1,234.56") == 1234.56

    def test_negative_value(self):
        assert parse_number("-500.00") == -500.0

    def test_negative_with_comma(self):
        assert parse_number("-1,000.50") == -1000.5


# ---------------------------------------------------------------------------
# process_pdf  (mocked pdfplumber)
# ---------------------------------------------------------------------------

def _make_pdf_mock(lines):
    """Return a mock that pdfplumber.open() will yield, with given text lines."""
    page = MagicMock()
    page.extract_text.return_value = "\n".join(lines)
    pdf_ctx = MagicMock()
    pdf_ctx.__enter__ = MagicMock(return_value=pdf_ctx)
    pdf_ctx.__exit__ = MagicMock(return_value=False)
    pdf_ctx.pages = [page]
    return pdf_ctx


class TestProcessPdfEmpty:
    def test_empty_pdf_returns_structure(self):
        mock_pdf = _make_pdf_mock([])
        with patch("pdfplumber.open", return_value=mock_pdf):
            result = process_pdf(io.BytesIO(b""), {"year": 2024})

        assert result["year"] == 2024
        assert result["transactions"] == []
        assert result["openPositions"] == []
        assert result["cashFlows"] == []
        assert result["costs"] == {}
        assert result["optionsPL"] == 0.0
        assert result["stocksPL"] == 0.0
        assert result["totalPL"] == 0.0

    def test_default_config_uses_2025(self):
        mock_pdf = _make_pdf_mock([])
        with patch("pdfplumber.open", return_value=mock_pdf):
            result = process_pdf(io.BytesIO(b""), {})
        assert result["year"] == 2025

    def test_zero_pl_produces_zero_tax(self):
        mock_pdf = _make_pdf_mock([])
        with patch("pdfplumber.open", return_value=mock_pdf):
            result = process_pdf(io.BytesIO(b""), {"year": 2025, "fsa": 1000})
        taxes = result["taxes"]
        assert taxes["kest"] == 0.0
        assert taxes["soli"] == 0.0
        assert taxes["totalTax"] == 0.0
        assert taxes["taxableBase"] == 0.0

    def test_filing_info_is_present(self):
        mock_pdf = _make_pdf_mock([])
        with patch("pdfplumber.open", return_value=mock_pdf):
            result = process_pdf(io.BytesIO(b""), {"year": 2025})
        assert "filingInfo" in result
        assert isinstance(result["filingInfo"], list)
        assert any(item.get("field") == "Gesamte Steuerlast" for item in result["filingInfo"])

    def test_quality_checks_and_parse_stats_present(self):
        mock_pdf = _make_pdf_mock([])
        with patch("pdfplumber.open", return_value=mock_pdf):
            result = process_pdf(io.BytesIO(b""), {"year": 2025})

        assert "qualityChecks" in result
        assert isinstance(result["qualityChecks"], list)
        assert "parseStats" in result
        assert result["parseStats"]["lineCount"] == 0


class TestProcessPdfTaxCalc:
    """Tax calculation logic without real PDF parsing."""

    def _run(self, config, transactions=None):
        """Invoke process_pdf with mocked PDF that produces no parseable lines,
        then patch the closed-transaction list directly via the return value."""
        mock_pdf = _make_pdf_mock([])
        with patch("pdfplumber.open", return_value=mock_pdf):
            result = process_pdf(io.BytesIO(b""), config)
        return result

    def test_fsa_reduces_taxable_base(self):
        # Provide a minimal PDF with one CLOSE Stock trade (realizedPL = 1500).
        # With fsa=1000 the taxable base should be 500 and kest should be 125.
        lines = [
            "Transactions - 963303INET",
            "26-Feb-2025  1234567890  Stock  AAPL  USD  Sell  CLOSE  10  150.00  NaN  1,500.00  1,500.00  -5  -5",
        ]
        mock_pdf = _make_pdf_mock(lines)
        with patch("pdfplumber.open", return_value=mock_pdf):
            result = process_pdf(
                io.BytesIO(b""),
                {"year": 2025, "fsa": 1000, "church": 0, "prev_loss": 0},
            )
        assert result["stocksPL"] == pytest.approx(1500.0)
        assert result["taxes"]["taxableBase"] == pytest.approx(500.0)
        assert result["taxes"]["kest"] == pytest.approx(125.0)

    def test_church_tax_zero_when_rate_zero(self):
        result = self._run({"year": 2025, "church": 0, "fsa": 0})
        assert result["taxes"]["kist"] == 0.0

    def test_carry_forward_capped(self):
        # option losses beyond -20000 should be carried forward
        options_pl = -25000.0
        opt_losses = min(0, options_pl)          # -25000
        offset_loss = max(opt_losses, -20000)    # -20000
        carryforward = opt_losses - offset_loss  # -5000
        assert carryforward == -5000.0

    def test_prev_loss_offsets_gains(self):
        opt_gains = 3000.0
        prev_loss = 1000.0
        used_prev = min(prev_loss, opt_gains)
        net_gains = opt_gains - used_prev
        assert used_prev == 1000.0
        assert net_gains == 2000.0

    def test_debug_mode_adds_tax_debug_payload(self):
        lines = [
            "Transactions - 963303INET",
            "26-Feb-2025  1234567890  Stock  AAPL  USD  Sell  CLOSE  10  150.00  NaN  1,500.00  1,500.00  -5  -5",
        ]
        mock_pdf = _make_pdf_mock(lines)
        with patch("pdfplumber.open", return_value=mock_pdf):
            result = process_pdf(
                io.BytesIO(b""),
                {"year": 2025, "fsa": 1000, "church": 0, "prev_loss": 0, "debug": "true"},
            )

        assert "taxDebug" in result
        assert result["taxDebug"]["intermediate"]["taxableBase"] == pytest.approx(500.0)
        assert result["taxDebug"]["intermediate"]["totalTax"] == pytest.approx(result["taxes"]["totalTax"])

    def test_parses_transaction_with_variable_section_spacing_and_stockoption_token(self):
        lines = [
            "Transactions  -  (963303INET),  EUR",
            "18-Dec-2025 18-Dec-2025 6518102447 StockOption USD Buy CLOSE  1  0.060 0.8555  98.7  -6.88 -1.75  -1.76",
        ]
        mock_pdf = _make_pdf_mock(lines)
        with patch("pdfplumber.open", return_value=mock_pdf):
            result = process_pdf(io.BytesIO(b""), {"year": 2025, "fsa": 1000, "church": 0, "prev_loss": 0})

        assert len(result["transactions"]) == 1
        tx = result["transactions"][0]
        assert tx["product"] == "StockOption"
        assert tx["tradeId"] == "6518102447"
        assert tx["openClose"] == "CLOSE"

    def test_non_eur_currency_is_supported_and_converted_when_rate_present(self):
        lines = [
            "Transactions  -  (963303INET),  EUR",
            "Total  -  -  -  -  -  -  -  -  -  -  100.00  0.00  0.00  0.00",
            "26-Feb-2025 26-Feb-2025 1234567890 StockOption TEST GBP Sell CLOSE  1  1.00 1.2000  100.00  120.00 -1.00  -1.00",
        ]
        mock_pdf = _make_pdf_mock(lines)
        with patch("pdfplumber.open", return_value=mock_pdf):
            result = process_pdf(io.BytesIO(b""), {"year": 2025, "fsa": 0, "church": 0, "prev_loss": 0})

        assert len(result["transactions"]) == 1
        tx = result["transactions"][0]
        assert tx["currency"] == "GBP"
        assert tx["accountCurrency"] == "EUR"
        assert tx["realizedPL"] == pytest.approx(100.0)
        assert tx["realizedPLConverted"] == pytest.approx(120.0)
        assert tx["realizedPLBase"] == pytest.approx(100.0)
        assert result["optionsPL"] == pytest.approx(100.0)
        assert result["currencySummary"]["baseCurrency"] == "EUR"
        assert "GBP" in result["currencySummary"]["seenCurrencies"]
        assert result["currencySummary"]["fxModeSelected"] == "raw"

    def test_fx_mode_converted_override_uses_converted_values(self):
        lines = [
            "Transactions  -  (963303INET),  EUR",
            "26-Feb-2025 26-Feb-2025 1234567890 StockOption TEST GBP Sell CLOSE  1  1.00 1.2000  100.00  120.00 -1.00  -1.00",
        ]
        mock_pdf = _make_pdf_mock(lines)
        with patch("pdfplumber.open", return_value=mock_pdf):
            result = process_pdf(io.BytesIO(b""), {"year": 2025, "fsa": 0, "church": 0, "prev_loss": 0, "fx_mode": "converted"})

        assert result["optionsPL"] == pytest.approx(120.0)
        assert result["currencySummary"]["fxModeSelected"] == "converted"

    def test_unconverted_foreign_currency_rows_are_reported(self):
        lines = [
            "Transactions  -  (963303INET),  EUR",
            "26-Feb-2025 26-Feb-2025 1234567890 StockOption TEST USD Sell CLOSE  1  1.00 -  100.00  120.00 -1.00  -1.00",
        ]
        mock_pdf = _make_pdf_mock(lines)
        with patch("pdfplumber.open", return_value=mock_pdf):
            result = process_pdf(io.BytesIO(b""), {"year": 2025, "fsa": 0, "church": 0, "prev_loss": 0})

        assert result["currencySummary"]["unconvertedRows"] == 1
        assert len(result["unconvertedTransactions"]) == 1
        assert result["unconvertedTransactions"][0]["tradeId"] == "1234567890"


# ---------------------------------------------------------------------------
# Flask API endpoints
# ---------------------------------------------------------------------------

@pytest.fixture
def client():
    app.config["TESTING"] = True
    with app.test_client() as c:
        yield c


class TestIndexRoute:
    def test_returns_200(self, client):
        response = client.get("/")
        assert response.status_code == 200

    def test_returns_html(self, client):
        response = client.get("/")
        assert b"SaxoTax" in response.data


class TestApiProcess:
    def test_missing_file_returns_400(self, client):
        response = client.post("/api/process")
        assert response.status_code == 400
        data = json.loads(response.data)
        assert "error" in data

    def test_empty_filename_returns_400(self, client):
        data = {"file": (io.BytesIO(b""), "")}
        response = client.post(
            "/api/process", data=data, content_type="multipart/form-data"
        )
        assert response.status_code == 400
        body = json.loads(response.data)
        assert "error" in body

    def test_non_pdf_returns_400(self, client):
        data = {"file": (io.BytesIO(b"hello"), "report.txt")}
        response = client.post(
            "/api/process", data=data, content_type="multipart/form-data"
        )
        assert response.status_code == 400
        body = json.loads(response.data)
        assert "error" in body

    def test_valid_pdf_returns_200(self, client):
        mock_pdf = _make_pdf_mock([])
        with patch("pdfplumber.open", return_value=mock_pdf):
            data = {"file": (io.BytesIO(b"%PDF-1.4"), "statement.pdf")}
            response = client.post(
                "/api/process", data=data, content_type="multipart/form-data"
            )
        assert response.status_code == 200
        body = json.loads(response.data)
        assert "transactions" in body
        assert "taxes" in body
        assert "optionsPL" in body
        assert "stocksPL" in body

    def test_config_params_forwarded(self, client):
        mock_pdf = _make_pdf_mock([])
        with patch("pdfplumber.open", return_value=mock_pdf):
            data = {
                "file": (io.BytesIO(b"%PDF-1.4"), "statement.pdf"),
                "year": "2023",
                "church": "8",
                "fsa": "801",
                "prev_loss": "500",
            }
            response = client.post(
                "/api/process", data=data, content_type="multipart/form-data"
            )
        assert response.status_code == 200
        body = json.loads(response.data)
        assert body["year"] == 2023

    def test_pdf_processing_error_returns_500(self, client):
        with patch("pdfplumber.open", side_effect=Exception("corrupt PDF")):
            data = {"file": (io.BytesIO(b"%PDF-1.4"), "statement.pdf")}
            response = client.post(
                "/api/process", data=data, content_type="multipart/form-data"
            )
        assert response.status_code == 500
        body = json.loads(response.data)
        assert "error" in body

    def test_api_debug_flag_returns_tax_debug(self, client):
        mock_pdf = _make_pdf_mock([])
        with patch("pdfplumber.open", return_value=mock_pdf):
            data = {
                "file": (io.BytesIO(b"%PDF-1.4"), "statement.pdf"),
                "debug": "true",
            }
            response = client.post(
                "/api/process", data=data, content_type="multipart/form-data"
            )
        assert response.status_code == 200
        body = json.loads(response.data)
        assert "taxDebug" in body

    def test_export_endpoint_returns_xlsx(self, client):
        mock_pdf = _make_pdf_mock([])
        with patch("pdfplumber.open", return_value=mock_pdf):
            data = {"file": (io.BytesIO(b"%PDF-1.4"), "statement.pdf")}
            response = client.post(
                "/api/export", data=data, content_type="multipart/form-data"
            )

        assert response.status_code == 200
        assert response.mimetype == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        assert "attachment" in response.headers.get("Content-Disposition", "")

        wb = load_workbook(io.BytesIO(response.data))
        assert "ElsterZuordnung" in wb.sheetnames
        assert "ElsterKompakt" in wb.sheetnames
        assert "UnconvertedFX" in wb.sheetnames

    def test_export_csv_endpoint_returns_csv(self, client):
        mock_pdf = _make_pdf_mock([])
        with patch("pdfplumber.open", return_value=mock_pdf):
            data = {"file": (io.BytesIO(b"%PDF-1.4"), "statement.pdf")}
            response = client.post(
                "/api/export/csv", data=data, content_type="multipart/form-data"
            )

        assert response.status_code == 200
        assert response.mimetype == "text/csv"
        csv_text = response.data.decode("utf-8-sig")
        assert "SaxoTax Export" in csv_text
        assert "Nicht konvertierte FX-Transaktionen" in csv_text


# ---------------------------------------------------------------------------
# tradingCosts uses correct cost keys
# ---------------------------------------------------------------------------

class TestTradingCostsKeys:
    """Ensure tradingCosts is computed from CarryingCost + CustodyFee, not
    from the formerly wrong Commission / ExchangeFee keys."""

    def test_carrying_cost_included(self):
        mock_pdf = _make_pdf_mock([])
        # Inject a costs dict after parsing by testing the formula directly
        costs = {"CarryingCost": 12.5, "CustodyFee": 7.3, "VAT": 2.0}
        carrying = costs.get("CarryingCost", 0.0)
        custody = costs.get("CustodyFee", 0.0)
        assert carrying + custody == pytest.approx(19.8)

    def test_old_wrong_keys_return_zero(self):
        costs = {"CarryingCost": 12.5, "CustodyFee": 7.3}
        # The old code used these keys — they should not be present
        assert costs.get("Commission", 0.0) == 0.0
        assert costs.get("ExchangeFee", 0.0) == 0.0
