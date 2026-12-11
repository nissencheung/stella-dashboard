import json, urllib.request, datetime, openpyxl
from collections import OrderedDict

A = '/workspace/cse_dash/api/'
F = '/workspace/cse_feed_user/cse_20261210.xlsx'
TODAY = '2026-12-10'

wb = openpyxl.load_workbook(F, data_only=True)
data = json.load(open(A + 'cse/data.json'))
fx = json.load(open(A + 'fx_sgd_usd.json'))
PR = {r['channel']: {k: r[k] for k in ['product_id', 'product_label', 'product_url']} for r in data}
R = {}

for ws in wb.worksheets:
    CH = ws.title.strip().replace('-', '').replace(' ', '')
    assert CH in PR, f'Unknown channel {CH} from {ws.title}'
    prod = PR[CH]
    rows = list(ws.iter_rows(values_only=True))
    H = [str(h).strip() for h in rows[0]]
    ix = lambda n: next(i for i, h in enumerate(H) if h.lower().startswith(n))
    iD, iC, iR, iI, iK, iE = ix('date'), ix('country'), ix('ad req'), ix('impr'), ix('clicks'), ix('estimated')

    def pd(v):
        if isinstance(v, (datetime.date, datetime.datetime)):
            return v.strftime('%Y-%m-%d')
        v = str(v).strip()
        for fmt in ('%Y-%m-%d', '%a, %b %d, %Y', '%b %d, %Y', '%Y/%m/%d'):
            try:
                return datetime.datetime.strptime(v, fmt).strftime('%Y-%m-%d')
            except Exception:
                pass
        raise ValueError(v)

    num = lambda v: float(str(v).replace('SGD', '').replace(',', '').strip() or 0) if v not in (None, '—', '-') else 0.0
    X = []
    for r in rows[1:]:
        if not r or r[iD] in (None, '') or str(r[iD]).strip().lower() in ('all', 'average', 'total'):
            continue
        d = pd(r[iD])
        if d >= TODAY:
            print(f'Skipping partial/today date {d} in {CH}')
            continue
        X.append((d, str(r[iC]).strip(), int(num(r[iR])), int(num(r[iI])), int(num(r[iK])), num(r[iE])))

    new_dates = sorted({d for d, *_ in X})
    print(f'[{CH}] file rows={len(X)}, dates={new_dates}')

    old = [r for r in data if r['date'] in new_dates and r['channel'] == CH]
    print(f'[{CH}] overlapping old rows={len(old)}')
    for d in sorted({r['date'] for r in old}):
        o = [r for r in old if r['date'] == d]
        print(f'  old {d}: rows={len(o)}, req={sum(r["requests"] for r in o)}, imp={sum(r["impressions"] for r in o)}, clk={sum(r["clicks"] for r in o)}, sgd={sum(r["revenue_sgd"] for r in o):.2f}')

    data = [r for r in data if not (r['date'] in new_dates and r['channel'] == CH)]
    for d in new_dates:
        if d in R:
            continue
        j = json.load(urllib.request.urlopen(urllib.request.Request(f'https://api.frankfurter.app/{d}?from=SGD&to=USD', headers={'User-Agent': 'x'})))
        R[d] = (j['rates']['USD'], j['date'])
        fx[j['date']] = j['rates']['USD']
        print(f'  FX {d}: 1 SGD = {j["rates"]["USD"]} USD (fx_date={j["date"]})')

    for d, ct, q, i, c, sg in X:
        rate, fd = R[d]
        data.append(dict(
            date=d, channel=CH, country=ct,
            requests=q, impressions=i, clicks=c,
            revenue=round(sg * rate, 4), currency='USD',
            revenue_sgd=round(sg, 2), fx_sgd_usd=rate, fx_date=fd,
            **prod
        ))

    for d in new_dates:
        z = [x for x in X if x[0] == d]
        rate, fd = R[d]
        sgd_sum = sum(x[5] for x in z)
        usd_sum = sum(round(x[5] * rate, 4) for x in z)
        print(f'  new {d} [{CH}]: req={sum(x[2] for x in z)}, imp={sum(x[3] for x in z)}, clk={sum(x[4] for x in z)}, sgd={sgd_sum:.2f}, usd={usd_sum:.4f}')

data.sort(key=lambda r: (r['date'], r['channel'], -r['requests']))
fx = dict(sorted(fx.items()))
json.dump(fx, open(A + 'fx_sgd_usd.json', 'w'))

pm = {r['channel']: {k: r[k] for k in ['product_id', 'product_label', 'product_url']} for r in data}

def agg(keys, withfx=False, withprod=False):
    g = OrderedDict()
    for r in data:
        k = tuple(r[x] for x in keys)
        a = g.setdefault(k, dict(zip(keys, k), requests=0, impressions=0, clicks=0, revenue=0.0, revenue_sgd=0.0))
        for f in ['requests', 'impressions', 'clicks', 'revenue', 'revenue_sgd']:
            a[f] += r[f]
        if withfx:
            a['fx_sgd_usd'] = r['fx_sgd_usd']
            a['fx_date'] = r['fx_date']
    out = []
    for a in g.values():
        a['revenue'] = round(a['revenue'], 4)
        a['revenue_sgd'] = round(a['revenue_sgd'], 2)
        a['currency'] = 'USD'
        if withprod:
            a.update(pm[a['channel']])
        out.append(a)
    return sorted(out, key=lambda x: tuple(str(x[k]) for k in keys))

for r in data:
    r['month'] = r['date'][:7]
S = {
    'summary_date': agg(['date'], True),
    'summary_month': agg(['month']),
    'summary_channel': agg(['channel'], withprod=True),
    'summary_country': agg(['country']),
    'summary_date_channel': agg(['date', 'channel'], True, True),
}
for r in data:
    del r['month']

def sgd(rows):
    o = []
    for r in rows:
        r = dict(r)
        r['revenue_usd'] = r['revenue']
        r['revenue'] = r['revenue_sgd']
        r['currency'] = 'SGD'
        o.append(r)
    return o

json.dump(data, open(A + 'cse/data.json', 'w'), ensure_ascii=False, separators=(',', ':'))
json.dump(sgd(data), open(A + 'cse/sgd/data.json', 'w'), ensure_ascii=False, separators=(',', ':'))
for n, v in S.items():
    json.dump(v, open(A + f'cse/{n}.json', 'w'), ensure_ascii=False, separators=(',', ':'))
    json.dump(sgd(v), open(A + f'cse/sgd/{n}.json', 'w'), ensure_ascii=False, separators=(',', ':'))

print('total rows:', len(data), {n: len(v) for n, v in S.items()})

import shutil, subprocess, os
# Keep cse_deploy in sync with cse_dash, then enrich metrics and data_recent
shutil.copy2(A + 'fx_sgd_usd.json', '/workspace/cse_deploy/api/fx_sgd_usd.json')
# Copy regenerated CSE JSON (do not touch products.json)
for root, dirs, files in os.walk(A + 'cse'):
    rel = os.path.relpath(root, A + 'cse')
    dest_root = os.path.join('/workspace/cse_deploy/api/cse', rel)
    os.makedirs(dest_root, exist_ok=True)
    for fn in files:
        if fn == 'products.json':
            continue
        shutil.copy2(os.path.join(root, fn), os.path.join(dest_root, fn))
subprocess.run(['/workspace/cse_postprocess.sh', '/workspace/cse_deploy', '/workspace/cse_dash'], check=True)
