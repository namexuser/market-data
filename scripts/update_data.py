"""Builds data.json for the Market Reading Guide from official sources only (no multpl.com, no GuruFocus):
  P/E, price/book, price/sales, dividend yield = S&P 500 close (Cboe) / official S&P Dow Jones Indices per-share figures.
  CAPE = Robert Shiller's published series (monthly).
It also writes sp_file_preview.txt so the column matching can be checked after the first run."""
import json, re, io, os, sys, datetime, urllib.parse, urllib.request

UA = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36',
      'Accept': '*/*', 'Accept-Language': 'en-US,en;q=0.9'}
SKEY = os.environ.get('SCRAPERAPI_KEY', '').strip()   # optional fallback for files that block GitHub's servers
TODAY = datetime.date.today()
errs, items, PREV = [], {}, []

def get(url, referer=None):
    h = dict(UA); 
    if referer: h['Referer'] = referer
    with urllib.request.urlopen(urllib.request.Request(url, headers=h), timeout=60) as r: return r.read()

def get_any(url, referer=None):
    try: return get(url, referer)
    except Exception as e:
        if not SKEY: raise
        errs.append(f'direct download failed ({e}); retrying through ScraperAPI: {url}')
        for extra in ('', '&premium=true'):   # premium addresses cost 10 credits but pass stricter blocks
            try:
                u = 'https://api.scraperapi.com/?api_key=' + SKEY + '&url=' + urllib.parse.quote(url, safe='') + extra
                with urllib.request.urlopen(urllib.request.Request(u), timeout=150) as r: return r.read()
            except Exception as e2: errs.append(f'ScraperAPI{" premium" if extra else ""} failed: {e2}')
        raise ValueError('all download routes failed')

def spx_close():
    rows = get('https://cdn.cboe.com/api/global/us_indices/daily_prices/SPX_History.csv').decode().strip().split('\n')
    head = rows[0].upper().split(','); ci = head.index('CLOSE') if 'CLOSE' in head else 1
    for r in reversed(rows[1:]):
        c = r.split(','); m = re.match(r'(\d{2})/(\d{2})/(\d{4})', c[0])
        if m: return float(c[ci]), f'{m[3]}-{m[1]}-{m[2]}'
    raise ValueError('no SPX rows')

def sp_official(price, pdate):
    import openpyxl
    raw = get_any('https://www.spglobal.com/spdji/en/documents/additional-material/sp-500-eps-est.xlsx', 'https://www.spglobal.com/spdji/en/indices/equity/sp-500/')
    wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True); out, prev = {}, PREV
    isdate = lambda x: isinstance(x, (datetime.datetime, datetime.date))
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True)); prev.append(f'=== sheet: {ws.title} ({len(rows)} rows)')
        for r in rows[:45]: prev.append(' | '.join('' if c is None else str(c)[:22] for c in r[:14]))
        first = next((i for i, r in enumerate(rows) if r and isdate(r[0])), None)
        if first is None: continue
        heads = [' '.join(str(rows[k][j] or '') for k in range(max(0, first - 4), first) if j < len(rows[k])).lower() for j in range(max(len(r) for r in rows[:first + 1]))]
        data = [r for r in rows[first:] if r and isdate(r[0]) and r[0].date() <= TODAY]
        def col(*alts):
            for words in alts:
                j = next((j for j, h in enumerate(heads) if all(w in h for w in words)), None)
                if j is not None: return j, heads[j]
            return None, ''
        def latest(j): return next(((r[j], r[0]) for r in reversed(data) if j is not None and j < len(r) and isinstance(r[j], (int, float)) and r[j] > 0), (None, None))
        def ttm(j, h):  # a 12-month column is used as is; a quarterly column is summed over the last four quarters
            if j is None: return None
            if '12' in h or 'ttm' in h or 'annual' in h: return latest(j)[0]
            vals = [r[j] for r in data if j < len(r) and isinstance(r[j], (int, float))][-4:]
            return sum(vals) if len(vals) == 4 else None
        e = ttm(*col(('as reported', 'eps'), ('as reported', 'earnings'), ('reported',)))
        s = ttm(*col(('sales',)));  d = ttm(*col(('dividend',)));  b = latest(col(('book',))[0])[0]
        print(f'sheet {ws.title}: eps={e} bv={b} sales={s} div={d}')
        if e: out['pe'] = round(price / e, 2)
        if b: out['pb'] = round(price / b, 2)
        if s: out['ps'] = round(price / s, 2)
        if d: out['dy'] = round(d / price * 100, 2)
        if out: break
    return out

def shiller():
    import xlrd
    raw = get_any('http://www.econ.yale.edu/~shiller/data/ie_data.xls')
    ws = xlrd.open_workbook(file_contents=raw).sheet_by_name('Data')
    hdr = next(i for i in range(0, 20) if any(str(c).strip().upper() == 'CAPE' for c in ws.row_values(i)))
    names = [str(c).strip().upper() for c in ws.row_values(hdr)]; j = names.index('CAPE')
    # the file keeps P, D, E (columns 1-3) in a different header row from CAPE, so look for them in any header row
    pde = next((r for r in (ws.row_values(i) for i in range(0, 20)) if [str(c).strip().upper() for c in r[1:4]] == ['P', 'D', 'E']), None)
    jd, je = 2, 3
    if pde is None: errs.append('Shiller file: P/D/E header not found; assuming columns 3 and 4')
    def last(col):
        for i in range(ws.nrows - 1, hdr, -1):
            v, d = ws.cell_value(i, col), ws.cell_value(i, 0)
            if isinstance(v, float) and v > 0 and isinstance(d, float):
                return v, f'{int(d)}-{int(round((d - int(d)) * 100)) or 10:02d}-01'
        raise ValueError('no rows')
    return last(j), last(je), last(jd)

SH = 'http://www.econ.yale.edu/~shiller/data.htm'
try: price, pdate = spx_close()
except Exception as e: price = None; errs.append('S&P 500 close: ' + str(e))
try:
    (cv, cd), (ev, _), (dv, _) = shiller()
    items['cape'] = {'v': round(cv, 2), 'asOf': cd, 'src': 'Robert Shiller, Yale (monthly series)', 'url': SH}
    if price:   # Shiller's E and D are S&P 500 as-reported earnings and dividends (index points per year)
        items['pe'] = {'v': round(price / ev, 2), 'asOf': pdate, 'src': 'S&P 500 close (Cboe) / as-reported earnings (S&P data via Shiller)', 'url': SH}
        items['dy'] = {'v': round(dv / price * 100, 2), 'asOf': pdate, 'src': 'Dividends (S&P data via Shiller) / S&P 500 close (Cboe)', 'url': SH}
except Exception as e: errs.append('Shiller series: ' + str(e))
try:
    if price:   # the official S&P file, when reachable, replaces P/E and dividend yield and adds price/book and price/sales
        for k, v in sp_official(price, pdate).items():
            items[k] = {'v': v, 'asOf': pdate, 'src': 'S&P 500 close (Cboe) / official S&P Dow Jones Indices per-share data', 'url': 'https://www.spglobal.com/spdji/en/indices/equity/sp-500/#data'}
except Exception as e: errs.append('S&P official file: ' + str(e))
# ---- daily rates from your own API keys (kept as GitHub secrets, never written to data.json)
FRED, AV = os.environ.get('FRED_API_KEY', '').strip(), os.environ.get('ALPHAVANTAGE_API_KEY', '').strip()
if FRED:
    for k, sid, src, lo, hi in (('vix', 'VIXCLS', 'Cboe VIX via FRED', 5, 100), ('t10', 'DGS10', 'U.S. Treasury 10-year yield via FRED', 0, 20), ('aaa', 'BAMLC0A1CAAAEY', 'ICE BofA AAA index yield via FRED', 1, 20)):
        try:
            j = json.loads(get('https://api.stlouisfed.org/fred/series/observations?series_id=' + sid + '&api_key=' + FRED + '&file_type=json&sort_order=desc&limit=10'))
            o = next(x for x in j['observations'] if x['value'] not in ('.', '') and lo <= float(x['value']) <= hi)
            items[k] = {'v': float(o['value']), 'asOf': o['date'], 'src': src, 'url': 'https://fred.stlouisfed.org/series/' + sid}
        except Exception as e: errs.append(f'FRED {sid}: {e}')
else: errs.append('FRED_API_KEY secret not set: skipping VIX, 10-year and AAA')
if AV and 't10' not in items:
    try:
        o = json.loads(get('https://www.alphavantage.co/query?function=TREASURY_YIELD&interval=daily&maturity=10year&apikey=' + AV))['data']
        o = next(x for x in o if x['value'] not in ('.', ''))
        items['t10'] = {'v': float(o['value']), 'asOf': o['date'], 'src': 'U.S. Treasury 10-year yield via Alpha Vantage', 'url': 'https://www.alphavantage.co/documentation/#treasury-yield'}
    except Exception as e: errs.append(f'Alpha Vantage 10-year: {e}')

print(json.dumps({'ok': sorted(items), 'errors': errs}, indent=1))
open('sp_file_preview.txt', 'w').write('RUN REPORT ' + datetime.datetime.now(datetime.timezone.utc).isoformat() + '\nreadings found: ' + ', '.join(sorted(items)) + '\n' + '\n'.join('ERROR: ' + e for e in errs) + '\n\n' + '\n'.join(PREV))
if items:   # keep earlier readings for anything not found this run
    try: old = json.load(open('data.json')).get('items', {})
    except Exception: old = {}
    json.dump({'generated': datetime.datetime.now(datetime.timezone.utc).isoformat(), 'items': {**old, **items}, 'errors': errs}, open('data.json', 'w'), indent=1)
