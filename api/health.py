"""
GET /api/health

Builds a small workbook from fixed data inside the running deployment and
reports what came out: the band colour, the date format, the check rows, the
palette. It exists so a deployment can be verified without downloading and
opening a binary.

Takes no input and touches no network.
"""

import json
import os
import sys
import tempfile
from http.server import BaseHTTPRequestHandler

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)

YEARS = [2024, 2025, 2026]


def probe():
    from openpyxl import load_workbook
    from _model import build_workbook

    def row(*v):
        return {y: x * 1e7 for y, x in zip(YEARS, v)}

    income = {
        'Total Revenue': row(1000, 1200, 1400),
        'Cost Of Revenue': row(600, 700, 800),
        'Operating Expense': row(150, 180, 200),
        'EBITDA': row(250, 320, 400),
        'Operating Income': row(200, 260, 330),
        'Reconciled Depreciation': row(50, 60, 70),
        'Pretax Income': row(180, 240, 310),
        'Tax Provision': row(45, 60, 78),
        'Net Income': row(135, 180, 232),
        'Interest Expense': row(20, 20, 20),
        'Diluted Average Shares': row(100, 100, 100),
    }
    balance = {
        'Cash And Cash Equivalents': row(100, 120, 150),
        'Current Assets': row(400, 450, 520),
        'Total Assets': row(1500, 1650, 1800),
        'Current Liabilities': row(300, 320, 350),
        'Total Liabilities Net Minority Interest': row(700, 720, 750),
        'Total Equity Gross Minority Interest': row(800, 930, 1050),
    }
    cash = {
        'Operating Cash Flow': row(200, 250, 300),
        'Investing Cash Flow': row(-150, -180, -200),
        'Financing Cash Flow': row(-30, -50, -70),
        'Beginning Cash Position': row(80, 100, 120),
        'End Cash Position': row(100, 120, 150),
    }
    meta = {'ticker': 'HEALTH.NS', 'name': 'Health probe', 'basis': 'probe',
            'source': 'built in', 'pulled': 'n/a'}

    path = os.path.join(tempfile.gettempdir(), 'health.xlsx')
    build_workbook(meta, income, balance, cash, YEARS, path)

    ws = load_workbook(path)['Model']
    band_fill = band_fmt = None
    checks, labels = [], []
    for r in range(1, ws.max_row + 1):
        c = ws.cell(r, 2)
        if c.value:
            labels.append(str(c.value).strip())
        if band_fill is None and c.fill and c.fill.patternType and c.value:
            band_fill = (c.fill.fgColor.rgb or '')[-6:]
            band_fmt = ws.cell(r, 3).number_format
    checks = [l for l in labels if ' ties ' in l or l.startswith('Balance sheet balances')]

    return {
        'ok': True,
        'band_fill': band_fill,
        'period_format': band_fmt,
        'first_period_cell_is_date': 'date' in type(ws.cell(
            next(r for r in range(1, 30) if ws.cell(r, 3).number_format not in
                 ('General', '#,##0;(#,##0);-')), 3).value).__name__.lower(),
        'check_rows': len(checks),
        'checks': checks,
        'shares_label': next((l for l in labels if 'hares' in l), None),
        'rows': ws.max_row,
        'symbols': symbol_count(),
    }


def symbol_count():
    try:
        with open(os.path.join(ROOT, 'data', 'nse_symbols.json')) as fh:
            return len(json.load(fh))
    except Exception:
        return None


class handler(BaseHTTPRequestHandler):
    def do_GET(self):
        try:
            payload = probe()
        except Exception as e:
            payload = {'ok': False, 'error': type(e).__name__, 'detail': str(e)[:300]}
        body = json.dumps(payload, indent=2).encode()
        self.send_response(200 if payload.get('ok') else 500)
        self.send_header('Content-Type', 'application/json')
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        self.end_headers()
        self.wfile.write(body)

    def log_message(self, *a):
        pass
