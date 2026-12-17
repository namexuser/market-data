"""One-off test: what do the FMP, EODHD and Massive free keys return for SPY / VOO / IVV?
Prints the HTTP status and any field that looks like P/E, price/book or price/sales. Keys are never printed."""
import json, os, re, urllib.request, urllib.error

KEYS = {n: os.environ.get(n + '_API_KEY', '').strip() for n in ('FMP', 'EODHD', 'MASSIVE')}
LOOK = re.compile(r'(^|_)(pe|pb|ps)(_|$)|p/?e.?ratio|price.?to.?(book|sales|earn)|book|sales|pricebook|pricesales|peratio', re.I)

def hits(o, path='', out=None):
    out = [] if out is None else out
    if isinstance(o, dict):
        for k, v in o.items():
            p = f'{path}.{k}' if path else str(k)
            if isinstance(v, (dict, list)): hits(v, p, out)
            elif LOOK.search(str(k)) and isinstance(v, (int, float, str)): out.append(f'{p} = {v}')
    elif isinstance(o, list):
        for i, v in enumerate(o[:3]): hits(v, f'{path}[{i}]', out)
    return out

def probe(label, url, secret):
    if not secret: print(f'[{label}] skipped: no key set'); return
    shown = url.replace(secret, '***')
    try:
        with urllib.request.urlopen(urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'}), timeout=40) as r:
            body = r.read().decode('utf-8', 'replace'); st = r.status
    except urllib.error.HTTPError as e: body, st = e.read().decode('utf-8', 'replace'), e.code
    except Exception as e: print(f'[{label}] {shown}\n   failed: {e}'); return
    print(f'[{label}] {shown}\n   status {st}, {len(body)} bytes')
    try: j = json.loads(body); h = hits(j)
    except Exception: print('   not JSON:', body[:160].replace('\n', ' ')); return
    print('   valuation-like fields:', h[:12] if h else 'none'); 
    if st != 200 or not h: print('   start of reply:', body[:200].replace(chr(10), ' '))

k = KEYS['FMP']
for sym in ('SPY', 'VOO', 'IVV'):
    probe('FMP ratios-ttm ' + sym, f'https://financialmodelingprep.com/stable/ratios-ttm?symbol={sym}&apikey={k}', k)
    probe('FMP key-metrics-ttm ' + sym, f'https://financialmodelingprep.com/stable/key-metrics-ttm?symbol={sym}&apikey={k}', k)
probe('FMP etf info SPY', f'https://financialmodelingprep.com/stable/etf/info?symbol=SPY&apikey={k}', k)
k = KEYS['EODHD']
probe('EODHD ETF fundamentals SPY', f'https://eodhd.com/api/fundamentals/SPY.US?api_token={k}&fmt=json&filter=ETF_Data::Valuations_Growth', k)
k = KEYS['MASSIVE']
for host in ('api.massive.com', 'api.polygon.io'):
    probe(f'Massive {host} ticker SPY', f'https://{host}/v3/reference/tickers/SPY?apiKey={k}', k)
    probe(f'Massive {host} financials SPY', f'https://{host}/vX/reference/financials?ticker=SPY&limit=1&apiKey={k}', k)
