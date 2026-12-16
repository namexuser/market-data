"""Fetches the five S&P 500 valuation readings and writes data.json (same format the guide reads).
Order for each reading: GuruFocus, then multpl.com. Backup for P/E, price/book, price/sales and
dividend yield: computed from S&P Dow Jones Indices' official earnings file and the Cboe S&P 500 close."""
import json, re, io, os, sys, datetime, urllib.parse, urllib.request

UA = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36',
      'Accept': 'text/html,application/xhtml+xml,application/xml,text/csv,*/*;q=0.8', 'Accept-Language': 'en-US,en;q=0.9'}
TODAY = datetime.date.today().isoformat()
SKEY = os.environ.get('SCRAPERAPI_KEY', '').strip()   # optional: free key from scraperapi.com (set as a GitHub secret)

def get(url, binary=False):
    if url.startswith('scraper:'):   # fetched through ScraperAPI's rotating addresses, which the data sites do not block
        url = 'https://api.scraperapi.com/?api_key=' + SKEY + '&url=' + urllib.parse.quote(url[8:], safe='')
        with urllib.request.urlopen(urllib.request.Request(url), timeout=90) as r: return r.read().decode('utf-8', 'replace')
    with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=40) as r:
        b = r.read()
    return b if binary else b.decode('utf-8', 'replace')

def text(html):
    t = re.sub(r'<(script|style)[\s\S]*?</\1>', ' ', html, flags=re.I)
    t = re.sub(r'<[^>]+>', ' ', t).replace('&amp;', '&').replace('&nbsp;', ' ')
    return re.sub(r'\s+', ' ', t)

num = lambda s: float(str(s).replace(',', ''))

def parse_multpl(html):
    t = text(html); c = re.search(r'Current[^:]{0,60}:\s*([\d.,]+)\s*%?', t)
    if not c: raise ValueError('current value not found')
    o = {'v': num(c.group(1)), 'asOf': TODAY}
    s = re.search(r'Mean:\s*([\d.,]+)%?\s*Median:\s*([\d.,]+)%?\s*Min:\s*([\d.,]+)%?\s*\(([^)]*)\)\s*Max:\s*([\d.,]+)%?\s*\(([^)]*)\)', t)
    if s: o.update(mean=num(s[1]), median=num(s[2]), min=num(s[3]), minW=s[4], max=num(s[5]), maxW=s[6])
    return o

def parse_guru(html):
    t = text(html); m = re.search(r' was ([\d.,]+)%? as of (\d{4}-\d{2}-\d{2})', t)
    if not m: raise ValueError('value not found')
    o = {'v': num(m[1]), 'asOf': m[2]}
    q = re.search(r'record high of (\d[\d,]*(?:\.\d+)?) and a record low of (\d[\d,]*(?:\.\d+)?), the median value is (\d[\d,]*(?:\.\d+)?)', t)
    if q: o.update(max=num(q[1]), min=num(q[2]), median=num(q[3]), mean=None, maxW='', minW='')
    return o

def gf(i, slug): return [(f'https://{h}/economic_indicators/{i}/{slug}', parse_guru, 'S&P Dow Jones Indices data via GuruFocus') for h in ('www.gurufocus.com', 'm.gurufocus.com')]
def mp(p): return ([(f'scraper:https://www.multpl.com/{p}', parse_multpl, 'multpl.com (live, via ScraperAPI)')] if SKEY else []) + [(f'https://www.multpl.com/{p}', parse_multpl, 'multpl.com'), (f'wayback:https://www.multpl.com/{p}', parse_multpl, 'multpl.com (latest archived copy, Internet Archive)')]
SPEC = {
  'pe':   ((3, 200),  gf(57, 'pe-ratio-ttm-for-the-sp-500') + mp('s-p-500-pe-ratio')),
  'cape': ((5, 80),   gf(56, 'shiller-pe-ratio-for-the-sp-500') + mp('shiller-pe')),
  'dy':   ((0.3, 15), gf(150, 'sp-500-dividend-yield') + mp('s-p-500-dividend-yield')),
  'pb':   ((0.5, 15), gf(4240, 'sp-500-price-to-book-value') + mp('s-p-500-price-to-book')),
  'ps':   ((0.3, 10), gf(4238, 'sp-500-price-to-sales') + mp('s-p-500-price-to-sales')),
}

def wayback(src):
    """Asks the Internet Archive to capture the page now (its own servers are not blocked), then reads the newest capture."""
    import time
    for variant in (src, src + '/'):
        try: get('https://web.archive.org/save/' + variant); time.sleep(6); break
        except Exception: time.sleep(3)
    last = 'no archived copy'
    for variant in (src, src + '/', src.replace('www.', '')):
        try:
            av = json.loads(get('https://archive.org/wayback/available?timestamp=' + TODAY.replace('-', '') + '&url=' + variant))
            snap = (av.get('archived_snapshots') or {}).get('closest')
            if snap: return get(snap['url']), snap['timestamp']
        except Exception as e: last = str(e)
    raise ValueError(last)

def spx_close():
    rows = get('https://cdn.cboe.com/api/global/us_indices/daily_prices/SPX_History.csv').strip().split('\n')
    head = rows[0].upper().split(','); ci = head.index('CLOSE') if 'CLOSE' in head else 1
    for r in reversed(rows[1:]):
        c = r.split(','); m = re.match(r'(\d{2})/(\d{2})/(\d{4})', c[0])
        if m: return float(c[ci]), f'{m[3]}-{m[1]}-{m[2]}'
    raise ValueError('no SPX rows')

def sp_official():
    """Best-effort backup. Downloads S&P DJI's earnings workbook and prints the column headers it finds so
    the matching words below can be adjusted after the first run if S&P renamed anything."""
    import openpyxl
    UA.update({'Referer': 'https://www.spglobal.com/spdji/en/indices/equity/sp-500/', 'Accept': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,*/*'})
    raw = get('https://www.spglobal.com/spdji/en/documents/additional-material/sp-500-eps-est.xlsx', binary=True)
    wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)
    price, pdate = spx_close(); out = {}
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True)); hdr = None
        for i, r in enumerate(rows[:80]):
            cells = [str(c).lower() if c else '' for c in r]
            if any('as reported' in c for c in cells) and any('book' in c for c in cells) and any('sales' in c for c in cells):
                hdr = i; break
        if hdr is None: continue
        heads = [' '.join(str(rows[k][j] or '') for k in range(max(0, hdr - 2), hdr + 1)).lower() for j in range(len(rows[hdr]))]
        print('S&P file sheet', ws.title, 'headers:', [h.strip() for h in heads if h.strip()])
        col = lambda *w: next((j for j, h in enumerate(heads) if all(x in h for x in w)), None)
        c_eps, c_bv, c_sales, c_div = col('as reported', 'eps') or col('as reported'), col('book'), col('sales'), col('dividend')
        data = [r for r in rows[hdr + 1:] if r and isinstance(r[0], (datetime.datetime, datetime.date)) and r[0].date() <= datetime.date.today()] if rows else []
        last = lambda c: next((r[c] for r in reversed(data) if c is not None and isinstance(r[c], (int, float)) and r[c] > 0), None)
        for k, v, f in (('pe', last(c_eps), lambda x: price / x), ('pb', last(c_bv), lambda x: price / x), ('ps', last(c_sales), lambda x: price / x), ('dy', last(c_div), lambda x: x / price * 100)):
            if v: out[k] = {'v': round(f(v), 2), 'asOf': pdate, 'src': 'Computed: S&P Dow Jones Indices earnings file and S&P 500 close',
                            'url': 'https://www.spglobal.com/spdji/en/indices/equity/sp-500/#data'}
        if out: break
    return out

items, errs = {}, []
for k, ((lo, hi), chain) in SPEC.items():
    for url, parse, src in chain:
        try:
            if url.startswith('wayback:'):
                src_url = url[8:]; html, ts = wayback(src_url)
                o = parse(html); o['asOf'] = f'{ts[:4]}-{ts[4:6]}-{ts[6:8]}'; url = src_url
            else:
                o = parse(get(url))
            assert lo <= o['v'] <= hi, 'value out of range'
            o['src'] = src
            if 'multpl' not in src: o['url'] = url
            items[k] = o; break
        except Exception as e: errs.append(f'{k}: {src}: {e}')
missing = [k for k in ('pe', 'pb', 'ps', 'dy') if k not in items]
if missing:
    try:
        for k, v in sp_official().items():
            if k in missing: items[k] = v
    except Exception as e: errs.append('S&P official file: ' + str(e))
print(json.dumps({'ok': sorted(items), 'errors': errs}, indent=1))
if items or not os.path.exists('data.json'):
    json.dump({'generated': datetime.datetime.now(datetime.timezone.utc).isoformat(), 'items': items, 'errors': errs}, open('data.json', 'w'), indent=1)
print('Reachability check from this server (for troubleshooting):')
for u in ('https://web.archive.org/', 'https://archive.org/wayback/available?url=multpl.com/shiller-pe', 'http://www.econ.yale.edu/~shiller/data/ie_data.xls', 'https://www.ssga.com/us/en/intermediary/etfs/spdr-sp-500-etf-trust-spy', 'https://www.ishares.com/us/products/239726/ishares-core-sp-500-etf'):
    try:
        with urllib.request.urlopen(urllib.request.Request(u, headers=UA), timeout=25) as r: print(' ', r.status, u)
    except Exception as e: print(' ', str(e)[:60], u)
