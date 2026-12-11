#!/usr/bin/env python3
"""Sync feed metrics from backstage Report API into CSE dashboard static JSON.
Credentials: /workspace/sve_feed/.report_api.json (mode 600; never deploy).
Usage: python3 sync_api.py [--no-deploy] [--start YYYY-MM-DD] [--end YYYY-MM-DD]
       python3 sync_api.py --import-xls-default [--no-deploy]  # default product only, from day.xls
"""
import json, os, sys, html, re, fcntl, datetime, subprocess, urllib.request, urllib.parse, urllib.error
from collections import defaultdict
from zoneinfo import ZoneInfo

SHANGHAI = ZoneInfo('Asia/Shanghai')

B = '/workspace/sve_feed'
CFG_PATH = f'{B}/.report_api.json'
SRC = '/workspace/cse_dash'
DEP = '/workspace/cse_deploy'
LOCK = f'{B}/.sync.lock'
STORE = f'{B}/store_day.json'
DEF = 'stell-browser-netwrok'
# Default network aggregate fallback: sum these stell-brow-* children only (not ls/min).
DEF_CHILD_PIDS = [
    'stell-brow-gl-en', 'stell-brow-indonesia', 'stell-brow-malaysia', 'stell-brow-philippine',
    'stell-brow-thailand', 'stell-brow-us', 'stell-brow-vietnam',
]
UI_PIDS = [
    'stell-brow-gl-en','stell-brow-indonesia','stell-brow-malaysia','stell-brow-philippine',
    'stell-brow-thailand','stell-brow-us','stell-brow-vietnam','stell-browser-netwrok',
    'stell-ls-gl-en','stell-ls-network','stell-ls-us','stell-min-gl-us','stell-min-indonesia',
    'stell-min-malaysia','stell-min-netwrok','stell-min-philippine','stell-min-thailand',
    'stell-min-us','stell-min-vietnam','stell-network',
]

def redact(s, cfg):
    s = str(s)
    for k in (cfg.get('api_key',''), cfg.get('cid','')):
        if k: s = s.replace(k, '[REDACTED]')
    return s

def load_cfg():
    if not os.path.exists(CFG_PATH):
        raise SystemExit(f'missing private config {CFG_PATH}')
    cfg = json.load(open(CFG_PATH))
    if not cfg.get('api_key') or not cfg.get('cid'):
        raise SystemExit('config missing api_key/cid')
    cfg.setdefault('base', 'https://backstage.sve.cc')
    return cfg

def api_get(cfg, path, extra=None, timeout=120):
    q = {'api_key': cfg['api_key'], 'cid': cfg['cid']}
    if extra: q.update(extra)
    url = f"{cfg['base']}{path}?{urllib.parse.urlencode(q)}"
    safe = f"{cfg['base']}{path}?[REDACTED]"
    try:
        req = urllib.request.Request(url, headers={'User-Agent': 'nissen-feed-sync/1.0'})
        with urllib.request.urlopen(req, timeout=timeout) as r:
            body = r.read()
            return r.status, json.loads(body), safe, None
    except urllib.error.HTTPError as e:
        b = e.read()[:300].decode('utf-8', 'replace')
        return e.code, None, safe, redact(b, cfg)
    except Exception as e:
        return 'ERR', None, safe, redact(f'{type(e).__name__}:{e}', cfg)

def fnum(v):
    if v is None: return 0.0
    if isinstance(v, (int, float)): return float(v)
    return float(str(v).replace('$','').replace(',','').replace('%','').strip() or 0)

def row_day(x, today):
    pv = int(fnum(x.get('views', x.get('page_views', 0))))
    va = int(fnum(x.get('views_with_ads', 0)))
    clicks = int(fnum(x.get('clicks', 0)))
    # API ctr / views_pct are percent strings (e.g. "5.46")
    ctr_raw = fnum(x.get('ctr', 0))
    pct_raw = fnum(x.get('views_pct', x.get('pct_with_ads', 0)))
    ctr = round(ctr_raw/100.0, 4) if ctr_raw > 1 else round(ctr_raw, 4)
    pct = round(pct_raw/100.0, 4) if pct_raw > 1 else round(pct_raw, 4)
    rev = round(fnum(x.get('revenue', 0)), 2)
    o = {
        'date': x['date'],
        'page_views': pv,
        'pct_with_ads': pct,
        'views_with_ads': va,
        'ctr': ctr,
        'clicks': clicks,
        'cpc': round(fnum(x.get('cpc', 0)), 4),
        'rpm': round(fnum(x.get('rpm', 0)), 2),
        'revenue': rev,
        'currency': 'USD',
        'source': 'backstage.sve.cc/v1/report',
        'partial': x['date'] >= today,
    }
    return o

def agg_country(rows):
    buckets = defaultdict(lambda: {'page_views':0,'views_with_ads':0,'clicks':0,'revenue':0.0})
    for x in rows:
        c = x.get('country') or x.get('code') or 'Unknown'
        b = buckets[c]
        b['page_views'] += int(fnum(x.get('views', x.get('page_views', 0))))
        b['views_with_ads'] += int(fnum(x.get('views_with_ads', 0)))
        b['clicks'] += int(fnum(x.get('clicks', 0)))
        b['revenue'] += fnum(x.get('revenue', 0))
    out = []
    for c, b in buckets.items():
        pv, va, cl, rv = b['page_views'], b['views_with_ads'], b['clicks'], round(b['revenue'], 2)
        out.append({
            'country': c,
            'page_views': pv,
            'pct_with_ads': round(va/pv, 4) if pv else 0,
            'views_with_ads': va,
            'ctr': round(cl/va, 4) if va else 0,
            'clicks': cl,
            'cpc': round(rv/cl, 4) if cl else 0,
            'rpm': round(rv/va*1000, 2) if va else 0,
            'revenue': rv,
            'currency': 'USD',
            'source': 'backstage.sve.cc/v1/report',
        })
    return sorted(out, key=lambda o: -o['revenue'])

def agg_metrics(rs):
    pv = sum(r['page_views'] for r in rs)
    va = sum(r['views_with_ads'] for r in rs)
    c = sum(r['clicks'] for r in rs)
    rv = round(sum(r['revenue'] for r in rs), 2)
    return dict(page_views=pv, views_with_ads=va, clicks=c, revenue=rv,
                pct_with_ads=round(va/pv,4) if pv else 0, ctr=round(c/va,4) if va else 0,
                cpc=round(rv/c,4) if c else 0, rpm=round(rv/va*1000,2) if va else 0, currency='USD')

def xls_rows(p):
    s = open(p, encoding='utf-8').read()
    out = [[html.unescape(x).strip() for x in re.findall(r'<Data[^>]*>(.*?)</Data>', r, re.S)]
           for r in re.findall(r'<Row.*?</Row>', s, re.S)]
    return out[0], [r for r in out[1:] if r and r[0] != 'Total']

def rec_xls(r, key):
    return {
        key: r[0],
        'page_views': int(fnum(r[1])),
        'pct_with_ads': round(fnum(r[2])/100, 4),
        'views_with_ads': int(fnum(r[3])),
        'ctr': round(fnum(r[4])/100, 4),
        'clicks': int(fnum(r[5])),
        'cpc': fnum(r[6]),
        'rpm': fnum(r[7]),
        'revenue': fnum(r[8]),
        'currency': 'USD',
        'source': 'backstage.sve.cc',
    }

def load_existing_day(ui):
    if ui == DEF:
        p = f'{DEP}/api/feed/data.json'
    else:
        p = f'{DEP}/api/feed/pid/{ui}/data.json'
    if os.path.exists(p):
        try: return json.load(open(p))
        except Exception: return []
    return []

def total_rev(rows):
    return round(sum(r.get('revenue', 0) for r in rows), 2)

def map_pids(api_list):
    api = set(api_list)
    mapping = {}
    missing = []
    for u in UI_PIDS:
        if u in api:
            mapping[u] = u
        elif ('ume-' + u) in api:
            mapping[u] = 'ume-' + u
        else:
            missing.append(u)
    return mapping, missing


def make_day_from_sums(date, pv, va, clicks, rev, today, source_label):
    """Build a day row from summed totals; match existing ctr/rpm semantics (vs views_with_ads)."""
    pv, va, clicks = int(pv), int(va), int(clicks)
    rev = round(float(rev), 2)
    return {
        'date': date,
        'page_views': pv,
        'pct_with_ads': round(va / pv, 4) if pv else 0,
        'views_with_ads': va,
        'ctr': round(clicks / va, 4) if va else 0,
        'clicks': clicks,
        'cpc': round(rev / clicks, 4) if clicks else 0,
        'rpm': round(rev / va * 1000, 2) if va else 0,
        'revenue': rev,
        'currency': 'USD',
        'source': source_label,
        'partial': date >= today,
    }

def sum_child_day_rows(pid_days, child_pids, today):
    """Sum daily metrics across child PIDs → date-keyed rows labeled 子产品汇总."""
    buckets = defaultdict(lambda: {'page_views': 0, 'views_with_ads': 0, 'clicks': 0, 'revenue': 0.0})
    for pid in child_pids:
        for r in pid_days.get(pid) or []:
            b = buckets[r['date']]
            b['page_views'] += int(r.get('page_views', 0) or 0)
            b['views_with_ads'] += int(r.get('views_with_ads', 0) or 0)
            b['clicks'] += int(r.get('clicks', 0) or 0)
            b['revenue'] += float(r.get('revenue', 0) or 0)
    out = []
    for d in sorted(buckets):
        b = buckets[d]
        out.append(make_day_from_sums(d, b['page_views'], b['views_with_ads'], b['clicks'], b['revenue'], today, '子产品汇总'))
    return out

def sum_child_countries(child_pids):
    """Sum country summaries of child PIDs (best-effort for default fallback)."""
    buckets = defaultdict(lambda: {'page_views': 0, 'views_with_ads': 0, 'clicks': 0, 'revenue': 0.0})
    for pid in child_pids:
        p = f'{DEP}/api/feed/pid/{pid}/summary_country.json'
        if not os.path.exists(p):
            continue
        try:
            rows = json.load(open(p))
        except Exception:
            continue
        for r in rows:
            c = r.get('country') or 'Unknown'
            b = buckets[c]
            b['page_views'] += int(r.get('page_views', 0) or 0)
            b['views_with_ads'] += int(r.get('views_with_ads', 0) or 0)
            b['clicks'] += int(r.get('clicks', 0) or 0)
            b['revenue'] += float(r.get('revenue', 0) or 0)
    out = []
    for c, b in buckets.items():
        pv, va, cl, rv = b['page_views'], b['views_with_ads'], b['clicks'], round(b['revenue'], 2)
        out.append({
            'country': c,
            'page_views': pv,
            'pct_with_ads': round(va / pv, 4) if pv else 0,
            'views_with_ads': va,
            'ctr': round(cl / va, 4) if va else 0,
            'clicks': cl,
            'cpc': round(rv / cl, 4) if cl else 0,
            'rpm': round(rv / va * 1000, 2) if va else 0,
            'revenue': rv,
            'currency': 'USD',
            'source': '子产品汇总',
        })
    return sorted(out, key=lambda o: -o['revenue'])



def date_in_shanghai(ts=None):
    """Calendar date in Asia/Shanghai. ts is a unix timestamp; default now."""
    if ts is None:
        return datetime.datetime.now(tz=SHANGHAI).date()
    return datetime.datetime.fromtimestamp(ts, tz=SHANGHAI).date()

def xls_export_date(path=None):
    """Export calendar date of a day.xls, from file mtime in Asia/Shanghai.

    Imported-row completeness is judged against this date, not the sync run date.
    If mtime is unavailable, fall back to the workbook's max row date when readable.
    """
    path = path or f'{B}/day.xls'
    if path and os.path.exists(path):
        try:
            return date_in_shanghai(os.path.getmtime(path)).isoformat()
        except Exception:
            pass
        try:
            _, dr = xls_rows(path)
            if dr:
                return max(r[0] for r in dr)
        except Exception:
            pass
    return date_in_shanghai().isoformat()


def def_xls_is_fresh(existing_days):
    """True when /workspace/sve_feed/day.xls exists and is fresher than the stale kept snapshot."""
    day_p = f'{B}/day.xls'
    if not os.path.exists(day_p):
        return False
    mtime = date_in_shanghai(os.path.getmtime(day_p))
    today = date_in_shanghai()
    if mtime >= today:
        return True
    try:
        _, dr = xls_rows(day_p)
        if not dr:
            return False
        xls_end = max(r[0] for r in dr)
        if not existing_days:
            return True
        exist_end = max(r['date'] for r in existing_days)
        if xls_end > exist_end:
            return True
        if xls_end == exist_end:
            last = max(existing_days, key=lambda r: r['date'])
            if last.get('partial'):
                return True
        return False
    except Exception:
        return False

def is_official_source(r):
    src = r.get('source') or ''
    if src == '子产品汇总':
        return False
    return src.startswith('backstage.sve.cc') or src in ('后台导出', 'backstage_export')

def is_official_complete(r, today=None):
    """Official day is complete only when it is not marked partial.

    Do not infer completeness from the sync run date: a midday export's
    same-day row stays partial even after the calendar rolls over.
    `today` is accepted for call-site compatibility but ignored.
    """
    if not is_official_source(r):
        return False
    return not r.get('partial', False)

def merge_official_xls(existing_days, xls_days, today=None, export_date=None, xls_path=None):
    """Upsert day.xls official rows into the existing default series (do not drop history).

    A row is complete only if its date is strictly before the export's date
    (day.xls mtime in Asia/Shanghai, else the workbook's max row date).
    Rows for the export date or later stay partial=true and are never promoted
    to a complete official day on later runs of the same export. A later fresh
    export with a complete row (date < new export date) still replaces a partial one.
    """
    if not export_date:
        export_date = xls_export_date(xls_path or f'{B}/day.xls')
    by = {r['date']: dict(r) for r in (existing_days or [])}
    for r in xls_days or []:
        o = dict(r)
        o['source'] = 'backstage.sve.cc'
        # Completeness follows the export date, never the run date (`today`).
        o['partial'] = o['date'] >= export_date
        existing = by.get(o['date'])
        # A later complete official day must not be overwritten by a same-day or
        # older partial export. If the existing "complete" row is the same
        # snapshot (values match) it was only mis-promoted after midnight —
        # demote the flag, do not change the numbers.
        if existing and is_official_complete(existing) and o['partial']:
            same = (existing.get('page_views') == o.get('page_views')
                    and existing.get('revenue') == o.get('revenue'))
            if same:
                e = dict(existing)
                e['source'] = 'backstage.sve.cc'
                e['partial'] = True
                by[o['date']] = e
            continue
        by[o['date']] = o
    return [by[d] for d in sorted(by)]

def fill_default_from_children(official_days, pid_days, today):
    """Preserve official days (complete or partial); child sum only fills dates with no official data.

    Never overwrite official complete days. Also do not overwrite official
    partial days (wait for a fresh official export), and never promote a
    partial official row to complete based on the run date.
    """
    child_rows = sum_child_day_rows(pid_days, DEF_CHILD_PIDS, today)
    if not child_rows:
        return official_days or [], False
    child_by = {r['date']: r for r in child_rows}
    official = official_days or []
    off_by = {r['date']: r for r in official}
    out_by = {}
    for d, r in off_by.items():
        if is_official_source(r):
            # Keep official as-is, including a midday partial for the export date.
            out_by[d] = r
        else:
            # Keep non-official history if child sum has no row for that date
            if d not in child_by:
                out_by[d] = r
    for d, r in child_by.items():
        if d in out_by and is_official_source(out_by[d]):
            continue  # never overwrite official days (complete or partial)
        out_by[d] = r
    days = [out_by[d] for d in sorted(out_by)]
    return days, True

def write_pid(ui, days, countries, meta, is_default=False):
    for root in (SRC, DEP):
        # Default product must update BOTH root api/feed AND pid/<DEF>/ (avoid stale pid stub).
        if is_default:
            targets = [f'{root}/api/feed', f'{root}/api/feed/pid/{ui}']
        else:
            targets = [f'{root}/api/feed/pid/{ui}']
        for a in targets:
            os.makedirs(a, exist_ok=True)
            json.dump(days, open(f'{a}/data.json', 'w'), ensure_ascii=False)
            json.dump(countries, open(f'{a}/summary_country.json', 'w'), ensure_ascii=False)
            json.dump(meta, open(f'{a}/meta.json', 'w'), ensure_ascii=False)
            if is_default and a.endswith('/api/feed'):
                months = {}
                for r in days:
                    months.setdefault(r['date'][:7], []).append(r)
                summ = [{'month': m, **agg_metrics(v)} for m, v in sorted(months.items())]
                json.dump(summ, open(f'{a}/summary_month.json', 'w'), ensure_ascii=False)

def build_from_xls(ui, today):
    if ui == DEF:
        day_p, cty_p = f'{B}/day.xls', f'{B}/country.xls'
    else:
        day_p, cty_p = f'{B}/pids/{ui}/day.xls', f'{B}/pids/{ui}/country.xls'
    if not os.path.exists(day_p):
        return None, None, 'no_xls'
    _, dr = xls_rows(day_p)
    days = sorted([rec_xls(r, 'date') for r in dr], key=lambda o: o['date'])
    export_date = xls_export_date(day_p)
    for o in days:
        # Completeness vs export date, not the sync run date (`today`).
        o['partial'] = o['date'] >= export_date
    # drop leading all-zero like legacy sync
    first = next((i for i, o in enumerate(days) if o['page_views'] > 0), len(days))
    days = days[first:]
    countries = []
    if os.path.exists(cty_p):
        _, cr = xls_rows(cty_p)
        countries = sorted([rec_xls(r, 'country') for r in cr], key=lambda o: -o['revenue'])
    return days, countries, 'xls'

def import_default_from_xls(today, no_deploy=True):
    """Default-product-only import from /workspace/sve_feed/day.xls.
    Merges official rows into existing stell-browser-netwrok history; does not rewrite pids.json
    or touch CSE / test_cse / other feed PIDs.
    """
    now = datetime.datetime.now()
    xd, xc, xs = build_from_xls(DEF, today)
    if not xd:
        print('FAIL: no default day.xls to import')
        return 1
    existing = load_existing_day(DEF)
    days = merge_official_xls(existing, xd, today)
    if days:
        first = next((i for i, o in enumerate(days) if o.get('page_views', 0) > 0 or o.get('revenue', 0) > 0), 0)
        if any(o.get('page_views', 0) > 0 or o.get('revenue', 0) > 0 for o in days):
            days = days[first:]
    # Keep existing country summary; default country.xls may be stale vs this day export
    cp = f'{DEP}/api/feed/summary_country.json'
    countries = json.load(open(cp)) if os.path.exists(cp) else (xc or [])
    checked_at = now.strftime('%Y-%m-%d %H:%M') + ' (UTC+8)'
    prev_meta = {}
    mp = f'{DEP}/api/feed/meta.json'
    if os.path.exists(mp):
        try: prev_meta = json.load(open(mp))
        except Exception: prev_meta = {}
    meta = {
        'source': 'backstage.sve.cc',
        'pid': DEF,
        'api_pid': prev_meta.get('api_pid', DEF),
        'pull_source': 'backstage_export',
        'status': 'ok',
        'stale': False,
        'currency': 'USD',
        'synced_at': checked_at,
        'last_source_sync': checked_at,
        'checked_at': checked_at,
        'latest_date': days[-1]['date'] if days else None,
        'latest_partial': bool(days and days[-1].get('partial')),
        'country_range': prev_meta.get('country_range', {}),
        'days': len(days),
        'tz_note': 'Report API dates treated as account calendar days (UTC+8)',
        'source_label': '后台导出',
        'xls_export_date': xls_export_date(f'{B}/day.xls'),
        'note': '使用 backstage.sve.cc 网页导出的 day.xls 更新默认产品官方日（完整历史保留；仅早于导出日的行为 complete，导出日及之后为 partial）',
    }
    write_pid(DEF, days, countries, meta, is_default=True)
    store = {r['date']: {k: v for k, v in r.items() if k != 'partial'} for r in days}
    for o in store.values():
        o.setdefault('source', 'backstage.sve.cc')
    json.dump([store[d] for d in sorted(store)], open(STORE, 'w'))
    # Update default entry in existing pids.json only (do not regenerate / smash other pids)
    for root in (SRC, DEP):
        pp = f'{root}/api/feed/pids.json'
        if not os.path.exists(pp):
            continue
        try:
            plist = json.load(open(pp))
        except Exception:
            continue
        for p in plist.get('pids') or []:
            if p.get('pid') == DEF:
                p['has_data'] = bool(days)
                p['has_traffic'] = total_rev(days) > 0 or any(r.get('page_views', 0) > 0 for r in days)
                p['selectable'] = True
                p['status'] = 'ok'
                p['stale'] = False
                p['latest_date'] = days[-1]['date'] if days else None
                p['pull_source'] = 'backstage_export'
                p['last_source_sync'] = checked_at
                p['checked_at'] = checked_at
        plist['checked_at'] = checked_at
        json.dump(plist, open(pp, 'w'), ensure_ascii=False)
    print(f'DEF import_xls_default: days={len(days)} rev=${total_rev(days)} range={days[0]["date"] if days else None}..{days[-1]["date"] if days else None} latest_partial={bool(days and days[-1].get("partial"))}')
    subprocess.run(['python3', '/workspace/cse_build_dash_slim.py', SRC, DEP], capture_output=True, text=True)  # dashboard-only slim CSE data (20261209)
    if not no_deploy:
        r = subprocess.run(['surge', DEP, 'nissen-cse-avswrw.surge.sh'], capture_output=True, text=True)
        print('deploy:', 'OK' if r.returncode == 0 else 'FAILED')
        if r.returncode != 0:
            print(((r.stdout or '')[-400] + (r.stderr or '')[-400]))
            return 1
    return 0

def main():
    args = sys.argv[1:]
    no_deploy = '--no-deploy' in args
    import_xls_default = '--import-xls-default' in args
    today = datetime.date.today()
    start = '2026-01-01'
    end = today.isoformat()
    if '--start' in args:
        start = args[args.index('--start') + 1]
    if '--end' in args:
        end = args[args.index('--end') + 1]
    if import_xls_default:
        return import_default_from_xls(end, no_deploy)

    os.makedirs(B, exist_ok=True)
    lockf = open(LOCK, 'w')
    try:
        fcntl.flock(lockf, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except BlockingIOError:
        print('LOCKED: another sync in progress')
        return 2

    cfg = load_cfg()
    now = datetime.datetime.now()
    status, body, safe, err = api_get(cfg, '/v1/report/pids')
    if status != 200 or not body or body.get('success') not in ('OK', True, 'ok'):
        print(f'FAIL pids status={status} url={safe} err={err or body}')
        return 1
    api_pids = body['data']['pids']
    mapping, missing = map_pids(api_pids)
    if missing:
        print('WARN unmapped UI pids:', ','.join(missing))
    print(f'API pids={len(api_pids)} mapped={len(mapping)} range={start}..{end}')

    plist = []
    results = {}
    failures = []
    kept = []
    updated = []
    pid_days = {}

    for ui in UI_PIDS:
        ap = mapping.get(ui)
        days = None
        countries = None
        source = None
        api_ok = False
        if ap:
            st, body, safe, err = api_get(cfg, '/v1/report/day', {'pid': ap, 'start': start, 'end': end})
            if st != 200:
                failures.append((ui, f'http_{st}', err))
            elif body is None:
                failures.append((ui, 'bad_json', err))
            elif body.get('error'):
                failures.append((ui, 'api_error', redact(body.get('error'), cfg)))
            elif body.get('success') in ('OK', True, 'ok'):
                api_ok = True
                raw = body.get('data') or []
                # sort ascending by date
                raw = sorted(raw, key=lambda x: x['date'])
                days = [row_day(x, end) for x in raw]
                # country
                st2, body2, safe2, err2 = api_get(cfg, '/v1/report/country', {'pid': ap, 'start': start, 'end': end})
                if st2 == 200 and body2 and body2.get('success') in ('OK', True, 'ok'):
                    countries = agg_country(body2.get('data') or [])
                else:
                    countries = []
                source = 'report_api'
            else:
                failures.append((ui, 'unexpected', redact(str(body)[:200], cfg)))

        existing = load_existing_day(ui)
        exist_rev = total_rev(existing)

        # Guard: empty/failed API must not wipe good historical data
        if (not api_ok) or (days is not None and len(days) == 0 and exist_rev > 0):
            if exist_rev > 0:
                # Prefer curated existing JSON (esp. default store) over raw XLS
                days = existing
                cp = f'{DEP}/api/feed/summary_country.json' if ui == DEF else f'{DEP}/api/feed/pid/{ui}/summary_country.json'
                # Preserve prior partial flags — we did not refresh this pid from API
                countries = json.load(open(cp)) if os.path.exists(cp) else []
                source = 'kept_existing'
                kept.append(ui + f'(kept rev={exist_rev})')
                # Non-default aggregate with a webpage export: merge official rows (keep history)
                if ui != DEF:
                    _xp = f'{B}/pids/{ui}/day.xls'
                    _xd, _xc, _ = build_from_xls(ui, end)
                    if _xd:
                        _ed = xls_export_date(_xp)
                        days = merge_official_xls(existing, _xd, end, export_date=_ed, xls_path=_xp)
                        if _xc:
                            countries = _xc
                        if _ed >= end:
                            source = 'backstage_export'
                        kept[-1] = ui + f'(pid_xls export={_ed} rev={total_rev(days)})'
            else:
                xd, xc, xs = build_from_xls(ui, end)
                if xd is not None:
                    days, countries, source = xd, xc, xs
                    kept.append(ui + f'(xls_fallback rev={total_rev(xd)})')
                else:
                    days = days or []
                    countries = countries or []
                    source = source or 'report_api_empty'
                    updated.append(ui + '(empty)')
        else:
            updated.append(ui + f'(api n={len(days)} rev={total_rev(days)})')

        if days is None:
            days = []
        if countries is None:
            countries = []

        # Default stell-browser-netwrok when API empty/stale:
        # (a) merge official webpage/xls export if day.xls is fresh (do not replace history);
        # (b) child_sum only fills days lacking official complete data.
        # Official non-empty report_api data always wins (no overwrite).
        if ui == DEF and source in ('xls', 'xls_fallback'):
            xd, xc, xs = build_from_xls(DEF, end)
            existing = load_existing_day(DEF)
            if xd:
                days = merge_official_xls(existing or days, xd, end)
                countries = countries or xc or []
                source = 'backstage_export'
        elif ui == DEF and source in ('kept_existing', 'report_api_empty'):
            used_xls = False
            if def_xls_is_fresh(days):
                xd, xc, xs = build_from_xls(DEF, end)
                if xd:
                    days = merge_official_xls(days, xd, end)
                    # Keep existing country summary unless this export also has country.xls
                    if xc:
                        countries = xc
                    source = 'backstage_export'
                    used_xls = True
                    kept.append(ui + f'(backstage_export rev={total_rev(days)})')
                    print(f'DEF fallback: backstage_export merged from day.xls → days={len(days)} rev=${total_rev(days)} latest={days[-1]["date"] if days else None}')
            for cp in DEF_CHILD_PIDS:
                if cp not in pid_days:
                    pid_days[cp] = load_existing_day(cp)
            filled, did = fill_default_from_children(days, pid_days, end)
            if did and filled:
                days = filled
                # Only replace country summary when we actually used child-sum rows and have no official xls countries
                if not used_xls:
                    countries = sum_child_countries(DEF_CHILD_PIDS) or countries
                    source = 'child_sum'
                    kept.append(ui + f'(child_sum rev={total_rev(days)})')
                    print(f'DEF fallback: child_sum from {len(DEF_CHILD_PIDS)} stell-brow-* PIDs → days={len(days)} rev=${total_rev(days)} latest={days[-1]["date"] if days else None}')
                else:
                    # xls merged; child sum may still fill today / gaps, keep export as primary source
                    source = 'backstage_export'

        pid_days[ui] = days

        # drop leading all-zero for display continuity
        if days:
            first = next((i for i, o in enumerate(days) if o.get('page_views', 0) > 0 or o.get('revenue', 0) > 0), 0)
            # only trim if there is some non-zero later; keep empty as empty
            if any(o.get('page_views', 0) > 0 or o.get('revenue', 0) > 0 for o in days):
                days = days[first:]

        checked_at = now.strftime('%Y-%m-%d %H:%M') + ' (UTC+8)'
        # status: ok | ok_zero | kept_existing | failed
        if source == 'kept_existing':
            status = 'kept_existing'
        elif source == 'child_sum':
            status = 'child_sum'
        elif source == 'backstage_export':
            status = 'ok'
        elif source == 'report_api' and len(days) == 0:
            status = 'ok_zero'
        elif source in ('report_api', 'xls', 'xls_fallback'):
            status = 'ok' if days else 'ok_zero'
        elif source == 'report_api_empty':
            status = 'ok_zero'
        else:
            status = 'failed'

        # Preserve last successful SOURCE refresh time for stale kept_existing
        prev_meta = {}
        mp = f'{DEP}/api/feed/meta.json' if ui == DEF else f'{DEP}/api/feed/pid/{ui}/meta.json'
        if os.path.exists(mp):
            try: prev_meta = json.load(open(mp))
            except Exception: prev_meta = {}
        if status == 'kept_existing':
            last_source_sync = prev_meta.get('last_source_sync') or prev_meta.get('synced_at') or checked_at
            synced_at = last_source_sync
            stale = True
        else:
            last_source_sync = checked_at
            synced_at = checked_at
            stale = False

        meta = {
            'source': 'backstage.sve.cc',
            'pid': ui,
            'api_pid': ap,
            'pull_source': source,
            'status': status,
            'stale': stale,
            'currency': 'USD',
            'synced_at': synced_at,  # last successful SOURCE data refresh (not merely checked)
            'last_source_sync': last_source_sync,
            'checked_at': checked_at,
            'latest_date': days[-1]['date'] if days else None,
            'latest_partial': bool(days and days[-1].get('partial')),
            'country_range': {'start': start, 'end': end},
            'days': len(days),
            'tz_note': 'Report API dates treated as account calendar days (UTC+8)',
        }
        if source == 'child_sum':
            meta['source_label'] = '子产品汇总'
            meta['note'] = '默认聚合上游为空；完整官方日保留，其余日期为 stell-brow-* 子产品汇总（不含 stell-ls/stell-min）'
            meta['child_pids'] = list(DEF_CHILD_PIDS)
        elif source == 'backstage_export':
            meta['source_label'] = '后台导出'
            meta['note'] = 'Report API 聚合为空；使用 backstage.sve.cc 网页导出的 day.xls/country.xls（仅早于导出日的行为 complete，导出日及之后为 partial）'
            meta['xls_export_date'] = xls_export_date(f'{B}/day.xls' if ui == DEF else f'{B}/pids/{ui}/day.xls')
        write_pid(ui, days, countries, meta, is_default=(ui == DEF))
        if ui == DEF and days and source in ('report_api', 'xls', 'xls_fallback', 'child_sum', 'backstage_export'):
            store = {r['date']: {k: v for k, v in r.items() if k != 'partial'} for r in days}
            for o in store.values():
                o.setdefault('source', 'backstage.sve.cc')
            json.dump([store[d] for d in sorted(store)], open(STORE, 'w'))

        results[ui] = {'api_pid': ap, 'source': source, 'status': status, 'days': len(days),
                       'revenue': total_rev(days), 'latest': days[-1]['date'] if days else None}
        # selectable: all successfully addressed filters (incl. zero-traffic); only hard-fail disables
        selectable = status != 'failed'
        plist.append({
            'pid': ui,
            'api_pid': ap,
            'has_data': bool(days),           # rows present
            'has_traffic': total_rev(days) > 0 or any(r.get('page_views', 0) > 0 for r in days),
            'selectable': selectable,
            'status': status,                 # ok | ok_zero | kept_existing | failed
            'stale': stale,
            'default': ui == DEF,
            'latest_date': days[-1]['date'] if days else None,
            'pull_source': source,
            'last_source_sync': last_source_sync if status == 'kept_existing' else synced_at,
            'checked_at': checked_at,
        })

    for root in (SRC, DEP):
        os.makedirs(f'{root}/api/feed', exist_ok=True)
        json.dump({
            'default': DEF,
            'pids': plist,
            'mapping_note': 'UI filter pid maps to Report API pid; ume- prefix when present in /v1/report/pids. Default stell-browser-netwrok fallback when API empty: fresh day.xls webpage export (backstage_export), else stell-brow-* child sum (子产品汇总). Other network aggregates are not summed.',
            'status_legend': {
                'ok': 'fresh Report API data with rows',
                'ok_zero': 'Report API success, zero traffic (empty rows; still selectable)',
                'kept_existing': 'API empty/unavailable for this pid; serving last source snapshot (stale)',
                'child_sum': '子产品汇总 — official default aggregate empty; filled from stell-brow-* children (official complete days kept)',
                'backstage_export': '后台导出 — Report API empty; day.xls/country.xls webpage export used for default',
                'failed': 'pull failed',
            },
            'checked_at': now.strftime('%Y-%m-%d %H:%M') + ' (UTC+8)',
        }, open(f'{root}/api/feed/pids.json', 'w'), ensure_ascii=False)

    # summary print (no secrets)
    dres = results.get(DEF, {})
    print(f"default {DEF}: source={dres.get('source')} days={dres.get('days')} rev=${dres.get('revenue')} latest={dres.get('latest')}")
    y = (today - datetime.timedelta(days=1)).isoformat()
    def_days = load_existing_day(DEF)  # re-read written
    def_days = json.load(open(f'{DEP}/api/feed/data.json'))
    yrow = next((r for r in def_days if r['date'] == y), None)
    prior = [r for r in def_days if r['date'] < y and not r.get('partial')][-7:]
    mean7 = round(sum(r['revenue'] for r in prior)/len(prior), 2) if prior else None
    print(f"yesterday {y} rev=${yrow['revenue'] if yrow else None} prior7_mean=${mean7}")
    print('updated:', len(updated), 'kept:', len(kept), 'failures:', len(failures))
    for f in failures:
        print('  FAIL', f[0], f[1], f[2])
    for u in UI_PIDS:
        r = results[u]
        print(f"  {u:28s} api={r['api_pid'] or '-':32s} src={r['source'] or '-':16s} days={r['days']:4d} rev=${r['revenue']}")

    if failures and all(results[u]['source'] in (None, 'report_api_empty') and results[u]['revenue'] == 0 for u in UI_PIDS):
        print('ABORT: all failed/empty')
        return 1

    subprocess.run(['python3', '/workspace/cse_build_dash_slim.py', SRC, DEP], capture_output=True, text=True)  # dashboard-only slim CSE data (20261209)
    if not no_deploy:
        r = subprocess.run(['surge', DEP, 'nissen-cse-avswrw.surge.sh'], capture_output=True, text=True)
        print('deploy:', 'OK' if r.returncode == 0 else 'FAILED')
        if r.returncode != 0:
            out = redact((r.stdout or '')[-400] + (r.stderr or '')[-400], cfg)
            print(out)
            return 1
    return 0 if not failures else 0  # per-pid failures with fallbacks are ok

if __name__ == '__main__':
    try:
        raise SystemExit(main())
    except Exception as e:
        cfg = {}
        try: cfg = json.load(open(CFG_PATH))
        except Exception: pass
        print('CRASH', redact(f'{type(e).__name__}:{e}', cfg))
        raise
