"""
Run the site locally.

    python3 scripts/dev_server.py              # real data from the feed
    python3 scripts/dev_server.py --mock       # invented data, no network

Then open http://localhost:8000
"""

import argparse
import datetime
import os
import sys
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
sys.path.insert(0, os.path.join(ROOT, 'api'))

import model as api  # noqa: E402

YEARS = [2022, 2023, 2024, 2025, 2026]


def mock_fetch(ticker):
    """A coherent set of statements, built so that every check row reads zero."""
    C = 1e7
    rev = [792756, 976524, 974864, 1001122, 1075430]
    cogs = [560000, 690000, 680000, 700000, 750000]
    opex = [120000, 150000, 148000, 152000, 160000]
    dep = [29782, 40303, 50832, 53500, 56000]
    oinc = [8000, 9000, 11000, 12000, 13000]
    inte = [14584, 19571, 23118, 24500, 25000]
    capex = [110000, 120000, 130000, 135000, 140000]
    wc = [-20000, -25000, -18000, -20000, -22000]
    othop = [5000, 6000, 7000, 7500, 8000]
    othinv = [-30000, -35000, -38000, -40000, -42000]
    netdebt = [95000, 105000, 130000, 140000, 150000]
    div = [5000, 5500, 6000, 6500, 7000]
    othfin = [-2000, -2200, -2400, -2600, -2800]
    shares = [676.6, 676.6, 676.6, 1353.2, 1353.2]

    pat, ocf, icf, fin, net = [], [], [], [], []
    ebitda_l, ebit_l, pbt_l = [], [], []
    for i in range(5):
        ebitda = rev[i] - cogs[i] - opex[i]
        pbt = ebitda - dep[i] + oinc[i] - inte[i]
        tax = round(pbt * 0.26)
        ebitda_l.append(ebitda)
        ebit_l.append(ebitda - dep[i])
        pbt_l.append(pbt)
        pat.append(pbt - tax)
        ocf.append(pat[i] + dep[i] + wc[i] + othop[i])
        icf.append(-capex[i] + othinv[i])
        fin.append(netdebt[i] - div[i] + othfin[i])
        net.append(ocf[i] + icf[i] + fin[i])
    tax = [round((rev[i] - cogs[i] - opex[i] - dep[i] + oinc[i] - inte[i]) * 0.26)
           for i in range(5)]

    cash0, cash1 = [], []
    c = 28000
    for i in range(5):
        cash0.append(c)
        c = c + net[i]
        cash1.append(c)

    # equity rolls forward on retained profit, so the balance sheet is self-consistent
    equity, e = [], 480000
    for i in range(5):
        e = e + pat[i] - div[i]
        equity.append(e)

    sti = [70000, 75000, 80000, 85000, 90000]
    recv = [29610, 34000, 36000, 38000, 40000]
    invt = [126797, 140000, 145000, 150000, 155000]
    othca = [50000, 55000, 58000, 60000, 62000]
    ppe = [800000, 850000, 900000, 950000, 1000000]
    gw = [100000, 105000, 110000, 112000, 115000]
    ltinv = [200000, 210000, 220000, 230000, 240000]
    pay = [140000, 150000, 155000, 160000, 165000]
    stdebt = [100000, 110000, 115000, 120000, 125000]
    othcl = [180000, 190000, 195000, 200000, 205000]
    ltdebt = [250000, 260000, 270000, 275000, 280000]
    mi = [100000, 105000, 110000, 113000, 115000]

    ca, cl, tl, ta, othnca, othncl = [], [], [], [], [], []
    for i in range(5):
        ca.append(cash1[i] + sti[i] + recv[i] + invt[i] + othca[i])
        cl.append(pay[i] + stdebt[i] + othcl[i])
        oncl = 120000 + i * 5000
        othncl.append(oncl)
        tl.append(cl[i] + ltdebt[i] + oncl)
        ta.append(tl[i] + equity[i] + mi[i])          # forced to balance
        othnca.append(ta[i] - ca[i] - ppe[i] - gw[i] - ltinv[i])

    def r(v):
        return {y: x * C for y, x in zip(YEARS, v)}

    return {
        'meta': {'ticker': ticker + '.NS', 'name': f'{ticker} (mock data)',
                 'basis': 'Mock data. Every figure here is invented.',
                 'source': 'Local mock',
                 'sector': 'Consumer Cyclical', 'industry': 'Lodging',
                 'employees': 32000, 'profile_key': 'services',
                 'profile': api.SECTOR_PROFILES['services'],
                 'summary': 'Mock hospitality group used to exercise the builder '
                            'offline. Operates hotels and restaurants across India.',
                 'pulled': datetime.datetime.utcnow().strftime('%Y-%m-%d %H:%M UTC')},
        'income': {
            'Total Revenue': r(rev), 'Cost Of Revenue': r(cogs),
            'Operating Expense': r(opex), 'Reconciled Depreciation': r(dep),
            'Other Non Operating Income Expenses': r(oinc),
            'Interest Expense': r(inte), 'Tax Provision': r(tax),
            'Diluted Average Shares': r(shares),
            'EBITDA': r(ebitda_l), 'Operating Income': r(ebit_l),
            'Pretax Income': r(pbt_l), 'Net Income': r(pat),
        },
        'balance': {
            'Cash And Cash Equivalents': r(cash1), 'Other Short Term Investments': r(sti),
            'Accounts Receivable': r(recv), 'Inventory': r(invt),
            'Net PPE': r(ppe), 'Goodwill And Other Intangible Assets': r(gw),
            'Investments And Advances': r(ltinv), 'Accounts Payable': r(pay),
            'Current Debt': r(stdebt), 'Long Term Debt': r(ltdebt),
            'Capital Stock': r([6765, 6766, 6766, 13532, 13532]),
            'Retained Earnings': r([x - 6765 for x in equity]),
            'Minority Interest': r(mi),
            'Current Assets': r(ca), 'Total Assets': r(ta),
            'Current Liabilities': r(cl),
            'Total Liabilities Net Minority Interest': r(tl),
            'Total Equity Gross Minority Interest': r([equity[i] + mi[i] for i in range(5)]),
        },
        'cashflow': {
            'Change In Working Capital': r(wc), 'Capital Expenditure': r(capex),
            'Net Issuance Payments Of Debt': r(netdebt),
            'Cash Dividends Paid': r(div),
            'Beginning Cash Position': r(cash0), 'End Cash Position': r(cash1),
            'Operating Cash Flow': r(ocf), 'Investing Cash Flow': r(icf),
            'Financing Cash Flow': r(fin),
        },
        'years': YEARS,
        'daily': _mock_daily(),
        'monthly': _mock_monthly(),
        'fy': _mock_fy(),
    }


def _mock_daily():
    import math, random
    random.seed(7)
    out, px = [], 180.0
    d = datetime.date(YEARS[0] - 1, 4, 1)
    while d <= datetime.date(YEARS[-1], 3, 31):
        if d.weekday() < 5:
            px *= (1 + random.gauss(0.0007, 0.015))
            o = px * (1 + random.gauss(0, 0.004))
            hi = max(o, px) * (1 + abs(random.gauss(0, 0.006)))
            lo = min(o, px) * (1 - abs(random.gauss(0, 0.006)))
            out.append((d, o, hi, lo, px, random.randint(400000, 9000000)))
        d += datetime.timedelta(days=1)
    return out


def _mock_monthly():
    bucket = {}
    for d, o, hi, lo, c, v in _mock_daily():
        bucket.setdefault((d.year, d.month), []).append((d, o, hi, lo, c, v))
    out = []
    for (y, m), rows in sorted(bucket.items()):
        rows.sort(key=lambda r: r[0])
        out.append((rows[-1][0], rows[0][1], max(r[2] for r in rows),
                    min(r[3] for r in rows), rows[-1][4], sum(r[5] for r in rows)))
    return out


def _mock_fy():
    daily = _mock_daily()
    out = []
    for i, y in enumerate(YEARS):
        end = datetime.date(y, 3, 31)
        start = datetime.date(y - 1, 4, 1)
        upto = [r for r in daily if r[0] <= end]
        within = [r[4] for r in daily if start <= r[0] <= end]
        out.append({'year': y,
                    'close': upto[-1][4] if upto else None,
                    'avg': sum(within) / len(within) if within else None,
                    'shares': [676.6, 676.6, 676.6, 1353.2, 1353.2][i]})
    return out


class Router(SimpleHTTPRequestHandler, api.handler):
    def __init__(self, *a, **kw):
        super().__init__(*a, directory=ROOT, **kw)

    def do_GET(self):
        if self.path.split('?')[0].rstrip('/') == '/api/model':
            self.headers = dict(self.headers)
            self.headers.setdefault('x-forwarded-for', self.client_address[0])
            api.handler.do_GET(self)
            return
        super().do_GET()

    def log_message(self, fmt, *a):
        sys.stderr.write('  %s\n' % (fmt % a))


if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('--mock', action='store_true', help='serve invented data, no network')
    ap.add_argument('--port', type=int, default=8000)
    args = ap.parse_args()
    if args.mock:
        api.fetch = mock_fetch
        print('MOCK MODE: figures are invented')
    srv = ThreadingHTTPServer(('127.0.0.1', args.port), Router)
    print(f'serving {ROOT} on http://localhost:{args.port}  (ctrl-c to stop)')
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
