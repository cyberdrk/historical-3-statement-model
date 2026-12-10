"""
GET /api/model?ticker=RELIANCE  ->  xlsx download

Controls in this handler:
  - Ticker validated against a regex, so arbitrary text never reaches the fetch.
  - 10 requests per IP per hour.
  - 24 hour cache per ticker in /tmp, which survives within a warm instance.
"""

import json
import os
import re
import sys
import time
import datetime
import tempfile
from http.server import BaseHTTPRequestHandler

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)

TICKER_RE = re.compile(r'^[A-Z0-9&\-]{1,20}$')
MAX_YEARS = 5
RATE_LIMIT = 10
RATE_WINDOW = 3600
CACHE_TTL = 24 * 3600
CACHE_DIR = os.path.join(tempfile.gettempdir(), 'nse_model_cache')
RATE_FILE = os.path.join(tempfile.gettempdir(), 'nse_model_rate.json')

BASIS_NOTE = ('Consolidated where the source reports it. '
              'The source does not label standalone vs consolidated.')


# --------------------------------------------------------------- rate limiting

def rate_ok(ip):
    now = time.time()
    try:
        with open(RATE_FILE) as fh:
            hits = json.load(fh)
    except Exception:
        hits = {}
    recent = [t for t in hits.get(ip, []) if now - t < RATE_WINDOW]
    if len(recent) >= RATE_LIMIT:
        return False, int(RATE_WINDOW - (now - recent[0]))
    recent.append(now)
    hits[ip] = recent
    cutoff = now - RATE_WINDOW
    hits = {k: [t for t in v if t > cutoff] for k, v in hits.items()}
    hits = {k: v for k, v in hits.items() if v}
    try:
        with open(RATE_FILE, 'w') as fh:
            json.dump(hits, fh)
    except Exception:
        pass
    return True, 0


# ---------------------------------------------------------------------- fetch

def frame_to_rows(df, years):
    """DataFrame indexed by label, columns of dates -> {label: {year: value}}."""
    out = {}
    if df is None or getattr(df, 'empty', True):
        return out
    bycol = {}
    for col in df.columns:
        try:
            y = col.year
        except AttributeError:
            continue
        if y in years:
            bycol[y] = col
    for label in df.index:
        row = {}
        for y, col in bycol.items():
            v = df.at[label, col]
            try:
                if v is None or v != v:      # NaN check without importing pandas
                    continue
                row[y] = float(v)
            except (TypeError, ValueError):
                continue
        if row:
            out[str(label)] = row
    return out


def fiscal_years(frames, required):
    """Years the source actually has a profit and loss for.

    Taking the union across all three statements produced empty columns, because
    the cash flow sometimes carries a year the income statement does not.
    """
    seen = set()
    for df in frames:
        if df is None or getattr(df, 'empty', True):
            continue
        for col in df.columns:
            try:
                seen.add(col.year)
            except AttributeError:
                pass
    have = set()
    if required is not None and not getattr(required, 'empty', True):
        for label in ['Total Revenue', 'Operating Revenue']:
            if label in required.index:
                for col in required.columns:
                    v = required.at[label, col]
                    try:
                        if v is not None and v == v:
                            have.add(col.year)
                    except (TypeError, ValueError):
                        pass
    if have:
        seen &= have
    return sorted(seen)[-MAX_YEARS:]


def price_series(yt, years):
    """Daily OHLCV, a monthly roll-up, and the per-financial-year price points."""
    try:
        h = yt.history(period='6y', interval='1d', auto_adjust=False)
    except Exception:
        return [], [], []
    if h is None or getattr(h, 'empty', True):
        return [], [], []

    daily = []
    for ts, row in h.iterrows():
        try:
            daily.append((ts.date(), float(row['Open']), float(row['High']),
                          float(row['Low']), float(row['Close']), float(row['Volume'])))
        except (TypeError, ValueError, KeyError):
            continue

    monthly, bucket = [], {}
    for d, o, hi, lo, c, v in daily:
        bucket.setdefault((d.year, d.month), []).append((d, o, hi, lo, c, v))
    for (y, m), rows in sorted(bucket.items()):
        rows.sort(key=lambda r: r[0])
        monthly.append((rows[-1][0], rows[0][1], max(r[2] for r in rows),
                        min(r[3] for r in rows), rows[-1][4], sum(r[5] for r in rows)))

    fy = []
    for y in years:
        end = datetime.date(y, 3, 31)
        start = datetime.date(y - 1, 4, 1)
        upto = [r for r in daily if r[0] <= end]
        within = [r[4] for r in daily if start <= r[0] <= end]
        fy.append({
            'year': y,
            'close': upto[-1][4] if upto else None,
            'avg': (sum(within) / len(within)) if within else None,
        })
    return daily, monthly, fy


SECTOR_PROFILES = {
    'lender': {
        'label': 'bank, non-bank lender or insurer',
        'altman': 'none', 'nd_ebitda': None, 'ic_min': None,
        'inventory': False, 'ev_ebitda': False, 'capex': False, 'conversion': False,
        'note': 'A lender funds itself with deposits and borrowings, so debt is raw '
                'material rather than leverage. Inventory, creditor days, capital '
                'employed and EV/EBITDA carry no meaning here. Read asset quality, '
                'net interest margin and capital adequacy from the filing instead.',
    },
    'it': {
        'label': 'IT services or software company',
        'altman': 'zdd', 'nd_ebitda': 1.5, 'ic_min': 8.0,
        'inventory': False, 'ev_ebitda': True, 'capex': True, 'conversion': True,
        'note': 'Asset light, usually net cash, and carrying no inventory. '
                'Receivable days and cash conversion are the ratios that matter.',
    },
    'services': {
        'label': 'consumer or services business',
        'altman': 'zdd', 'nd_ebitda': 3.0, 'ic_min': 3.0,
        'inventory': False, 'ev_ebitda': True, 'capex': True, 'conversion': True,
        'note': 'Little or no inventory, so stock days are noise. Altman Z double '
                'prime is the right variant, because the original Z is calibrated '
                'on listed manufacturers.',
    },
    'manufacturing': {
        'label': 'manufacturer',
        'altman': 'z', 'nd_ebitda': 3.0, 'ic_min': 3.0,
        'inventory': True, 'ev_ebitda': True, 'capex': True, 'conversion': True,
        'note': 'The original Altman Z applies. Inventory days, creditor days and '
                'the cash conversion cycle are the working capital story.',
    },
    'pharma': {
        'label': 'pharmaceutical or healthcare company',
        'altman': 'z', 'nd_ebitda': 3.0, 'ic_min': 4.0,
        'inventory': True, 'ev_ebitda': True, 'capex': True, 'conversion': True,
        'note': 'Inventory and receivable days run long by nature. Research spend '
                'sits inside operating cost and is not separated by the source.',
    },
    'utility': {
        'label': 'utility or infrastructure operator',
        'altman': 'zdd', 'nd_ebitda': 5.0, 'ic_min': 2.0,
        'inventory': False, 'ev_ebitda': True, 'capex': True, 'conversion': True,
        'note': 'Long-lived regulated assets funded with debt. Five times EBITDA is '
                'ordinary here and would be a flag almost anywhere else.',
    },
    'realestate': {
        'label': 'real estate developer',
        'altman': 'zdd', 'nd_ebitda': 5.0, 'ic_min': 2.0,
        'inventory': True, 'ev_ebitda': True, 'capex': False, 'conversion': False,
        'note': 'Inventory is unsold and under-construction property, so stock days '
                'run into years. Operating cash flow swings with launches and is not '
                'comparable year to year.',
    },
    'general': {
        'label': 'company',
        'altman': 'zdd', 'nd_ebitda': 3.0, 'ic_min': 3.0,
        'inventory': True, 'ev_ebitda': True, 'capex': True, 'conversion': True,
        'note': 'No sector profile matched, so general thresholds are applied.',
    },
}


def classify(sector, industry):
    """Pick the lens to read the ratios through."""
    sec = (sector or '').lower()
    ind = (industry or '').lower()
    if 'financial' in sec or any(k in ind for k in (
            'bank', 'credit', 'insurance', 'capital market', 'asset management',
            'mortgage', 'financial')):
        return 'lender'
    if 'real estate' in sec or 'real estate' in ind:
        return 'realestate'
    if 'utilities' in sec or any(k in ind for k in ('utilit', 'power produc')):
        return 'utility'
    if 'technology' in sec or any(k in ind for k in (
            'software', 'information technology', 'consulting services',
            'semiconductor')):
        return 'it'
    if any(k in ind for k in ('drug manufactur', 'pharmac', 'biotech',
                              'medical', 'healthcare plan', 'diagnostic')):
        return 'pharma'
    if any(k in sec for k in ('industrial', 'basic materials', 'energy')) or any(
            k in ind for k in ('steel', 'cement', 'chemical', 'auto', 'machinery',
                               'aerospace', 'packaging', 'paper', 'textile',
                               'building material', 'metal', 'mining', 'refin')):
        return 'manufacturing'
    if any(k in sec for k in ('consumer', 'communication', 'healthcare')) or any(
            k in ind for k in ('lodging', 'restaurant', 'retail', 'travel',
                               'leisure', 'entertainment', 'airline', 'telecom',
                               'advertis', 'education')):
        return 'services'
    return 'general'


def fetch(ticker):
    import yfinance as yf
    yt = yf.Ticker(ticker + '.NS')
    inc, bal, cfl = yt.income_stmt, yt.balance_sheet, yt.cashflow
    years = fiscal_years([inc, bal, cfl], inc)
    if not years:
        raise LookupError('no annual statements returned for this ticker')
    name, sector, industry, summary, staff = ticker, '', '', '', None
    try:
        info = yt.get_info() or {}
        name = info.get('longName') or info.get('shortName') or ticker
        sector = info.get('sector') or ''
        industry = info.get('industry') or ''
        summary = (info.get('longBusinessSummary') or '')[:1400]
        staff = info.get('fullTimeEmployees')
    except Exception:
        pass
    profile_key = classify(sector, industry)
    income = frame_to_rows(inc, years)
    balance = frame_to_rows(bal, years)
    cash = frame_to_rows(cfl, years)

    # The EBITDA anchor is needed to tie the operating block. Rebuild it from
    # operating profit plus depreciation where the source omits it.
    if 'EBITDA' not in income and 'Operating Income' in income:
        dep = income.get('Reconciled Depreciation') or {}
        income['EBITDA'] = {y: income['Operating Income'][y] + abs(dep.get(y, 0.0))
                            for y in income['Operating Income']}

    # Share count sometimes appears only on the balance sheet.
    if not any(k in income for k in ('Diluted Average Shares', 'Basic Average Shares')):
        for label in ('Ordinary Shares Number', 'Share Issued', 'Common Stock Equity'):
            if label in balance:
                income['Basic Average Shares'] = dict(balance[label])
                break

    daily, monthly, fy = price_series(yt, years)
    shares_pit = balance.get('Ordinary Shares Number') or balance.get('Share Issued') or {}
    for row in fy:
        v = shares_pit.get(row['year'])
        row['shares'] = (float(v) / 1e7) if v else None

    return {
        'daily': daily,
        'monthly': monthly,
        'fy': fy,
        'meta': {
            'ticker': ticker + '.NS',
            'name': name,
            'basis': BASIS_NOTE,
            'sector': sector,
            'industry': industry,
            'summary': summary,
            'employees': staff,
            'profile_key': profile_key,
            'profile': SECTOR_PROFILES[profile_key],
            'source': 'Yahoo Finance via yfinance',
            'pulled': datetime.datetime.utcnow().strftime('%Y-%m-%d %H:%M UTC'),
        },
        'income': income,
        'balance': balance,
        'cashflow': cash,
        'years': years,
    }


# ---------------------------------------------------------------------- cache

def cached_path(ticker):
    os.makedirs(CACHE_DIR, exist_ok=True)
    path = os.path.join(CACHE_DIR, f'{ticker}.xlsx')
    if os.path.exists(path) and time.time() - os.path.getmtime(path) < CACHE_TTL:
        return path, True
    return path, False


def workbook_for(ticker):
    path, hit = cached_path(ticker)
    if hit:
        return path
    from _model import build_workbook      # deferred: needs openpyxl
    d = fetch(ticker)
    build_workbook(d['meta'], d['income'], d['balance'], d['cashflow'],
                   d['years'], path,
                   daily=d.get('daily'), monthly=d.get('monthly'), fy=d.get('fy'))
    return path


# -------------------------------------------------------------------- handler

class handler(BaseHTTPRequestHandler):

    def _json(self, code, payload):
        body = json.dumps(payload).encode()
        self.send_response(code)
        self.send_header('Content-Type', 'application/json')
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        self.send_header('X-Content-Type-Options', 'nosniff')
        self.end_headers()
        self.wfile.write(body)

    STATIC = {
        '/': ('index.html', 'text/html; charset=utf-8'),
        '/index.html': ('index.html', 'text/html; charset=utf-8'),
        '/assets/app.css': ('assets/app.css', 'text/css; charset=utf-8'),
        '/assets/app.js': ('assets/app.js', 'text/javascript; charset=utf-8'),
        '/data/nse_symbols.json': ('data/nse_symbols.json', 'application/json'),
    }

    def _static(self, path):
        rel, ctype = self.STATIC[path]
        full = os.path.join(ROOT, rel)
        if not os.path.exists(full):
            return self._json(404, {'error': 'not found'})
        with open(full, 'rb') as fh:
            blob = fh.read()
        self.send_response(200)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(blob)))
        self.send_header('X-Content-Type-Options', 'nosniff')
        self.send_header('Cache-Control', 'public, max-age=60')
        self.end_headers()
        self.wfile.write(blob)

    def do_GET(self):
        bare = self.path.split('?')[0]
        if bare in self.STATIC:
            return self._static(bare)

        # Everything under /api reaches this one function, because the runtime
        # entrypoint is declared as api.model:handler. Route health here.
        if bare.rstrip('/') == '/api/health':
            try:
                from _health import probe
                return self._json(200, probe())
            except Exception as e:
                return self._json(500, {'ok': False, 'error': type(e).__name__,
                                        'detail': str(e)[:300]})

        raw = ''
        if '?' in self.path:
            from urllib.parse import parse_qs
            raw = (parse_qs(self.path.split('?', 1)[1]).get('ticker') or [''])[0]
        ticker = raw.strip().upper().removesuffix('.NS')

        if not ticker:
            return self._json(400, {'error': 'Enter an NSE ticker, for example RELIANCE.'})
        if not TICKER_RE.match(ticker):
            return self._json(400, {'error': 'That is not a valid NSE ticker. '
                                             'Use letters, digits, & and - only.'})

        ip = (self.headers.get('x-forwarded-for') or '0.0.0.0').split(',')[0].strip()
        ok, wait = rate_ok(ip)
        if not ok:
            return self._json(429, {'error': f'Limit of {RATE_LIMIT} models an hour reached. '
                                             f'Try again in {wait // 60 + 1} minutes.'})

        try:
            path = workbook_for(ticker)
        except LookupError as e:
            return self._json(404, {'error': f'No annual financials found for {ticker}. '
                                             f'Check the ticker on nseindia.com. ({e})'})
        except Exception as e:
            return self._json(502, {'error': 'The data source did not respond. '
                                             'Try again in a minute.',
                                    'detail': type(e).__name__})

        with open(path, 'rb') as fh:
            blob = fh.read()
        fname = f'{ticker}_3statement_model.xlsx'
        self.send_response(200)
        self.send_header('Content-Type',
                         'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        self.send_header('Content-Disposition', f'attachment; filename="{fname}"')
        self.send_header('Content-Length', str(len(blob)))
        self.send_header('Cache-Control', 'private, no-store, max-age=0')
        self.send_header('X-Content-Type-Options', 'nosniff')
        self.end_headers()
        self.wfile.write(blob)

    def log_message(self, *a):
        pass
