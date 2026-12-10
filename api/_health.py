"""
The /api/health probe, routed from model.py.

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

    import datetime as _dt
    daily = []
    d = _dt.date(YEARS[0] - 1, 4, 1)
    px = 100.0
    while d <= _dt.date(YEARS[-1], 3, 31):
        if d.weekday() < 5:
            px *= 1.0004
            daily.append((d, px, px * 1.01, px * 0.99, px, 100000))
        d += _dt.timedelta(days=1)
    monthly, bucket = [], {}
    for row in daily:
        bucket.setdefault((row[0].year, row[0].month), []).append(row)
    for _k, rows in sorted(bucket.items()):
        monthly.append((rows[-1][0], rows[0][1], max(r[2] for r in rows),
                        min(r[3] for r in rows), rows[-1][4], sum(r[5] for r in rows)))
    fy = [{'year': y, 'close': 100.0 + y, 'avg': 99.0 + y, 'shares': 100.0}
          for y in YEARS]

    path = os.path.join(tempfile.gettempdir(), 'health.xlsx')
    build_workbook(meta, income, balance, cash, YEARS, path,
                   daily=daily, monthly=monthly, fy=fy)

    wb = load_workbook(path)
    ws = wb['Model']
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
        'sheets': wb.sheetnames,
        'price_charts': len(wb['Prices']._charts) if 'Prices' in wb.sheetnames else 0,
        'symbols': symbol_count(),
    }


def symbol_count():
    try:
        with open(os.path.join(ROOT, 'data', 'nse_symbols.json')) as fh:
            return len(json.load(fh))
    except Exception:
        return None


