"""
Replace the starter symbol list with the full NSE equity list.

Run this on your own machine. NSE blocks datacenter IP ranges, so it fails in CI.

    python3 scripts/refresh_symbols.py

It writes data/nse_symbols.json with roughly 2,000 symbols.
"""

import csv
import io
import json
import os
import sys
import urllib.request

URL = 'https://nsearchives.nseindia.com/content/equities/EQUITY_L.csv'
OUT = os.path.join(os.path.dirname(__file__), '..', 'data', 'nse_symbols.json')

HEADERS = {
    'User-Agent': ('Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) '
                   'AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0 Safari/537.36'),
    'Accept': 'text/csv,*/*',
    'Accept-Language': 'en-GB,en;q=0.9',
}


def main():
    req = urllib.request.Request(URL, headers=HEADERS)
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            body = r.read().decode('utf-8', 'replace')
    except Exception as e:
        sys.exit(f'Could not reach NSE: {e}\n'
                 f'Download {URL} in a browser and pass the path as argv[1].')

    rows = list(csv.DictReader(io.StringIO(body)))
    out = []
    for row in rows:
        sym = (row.get('SYMBOL') or '').strip()
        name = (row.get('NAME OF COMPANY') or '').strip()
        series = (row.get(' SERIES') or row.get('SERIES') or '').strip()
        if series and series != 'EQ':
            continue
        if sym:
            out.append([sym, name])
    out.sort(key=lambda x: x[0])
    with open(os.path.abspath(OUT), 'w') as fh:
        fh.write('[\n' + ',\n'.join(json.dumps(r, ensure_ascii=False) for r in out) + '\n]\n')
    print(f'wrote {len(out)} symbols to {OUT}')


if __name__ == '__main__':
    main()
