#!/usr/bin/env python3
"""Build dashboard-only slim CSE data (columnar + dictionary-encoded dims).
Reads  api/cse/data.json and api/cse/data_recent.json (never modified).
Writes api/cse/dash_full.json and api/cse/dash_recent.json.
Format: {"v":1,"dates":[..],"channels":[..],"countries":[..],
         "cols":{"d":[..],"ch":[..],"co":[..],"requests":[..],"impressions":[..],
                 "clicks":[..],"revenue":[..],"revenue_sgd":[..]}}
Usage: python3 /workspace/cse_build_dash_slim.py [/workspace/cse_deploy] [/workspace/cse_dash]
"""
import json, os, sys

def slim(rows):
    dates = sorted({r['date'] for r in rows})
    chans = sorted({r['channel'] for r in rows})
    ctry = sorted({r['country'] for r in rows})
    di = {v: i for i, v in enumerate(dates)}; ci = {v: i for i, v in enumerate(chans)}; oi = {v: i for i, v in enumerate(ctry)}
    cols = {
        'd': [di[r['date']] for r in rows],
        'ch': [ci[r['channel']] for r in rows],
        'co': [oi[r['country']] for r in rows],
        'requests': [r.get('requests') or 0 for r in rows],
        'impressions': [r.get('impressions') or 0 for r in rows],
        'clicks': [r.get('clicks') or 0 for r in rows],
        'revenue': [r['revenue_usd'] if r.get('revenue_usd') is not None else (r.get('revenue') or 0) for r in rows],
        'revenue_sgd': [r.get('revenue_sgd') or 0 for r in rows],
    }
    return {'v': 1, 'dates': dates, 'channels': chans, 'countries': ctry, 'cols': cols}

def expand(o):
    c = o['cols']; n = len(c['d'])
    return [{'date': o['dates'][c['d'][i]], 'channel': o['channels'][c['ch'][i]], 'country': o['countries'][c['co'][i]],
             'requests': c['requests'][i], 'impressions': c['impressions'][i], 'clicks': c['clicks'][i],
             'revenue': c['revenue'][i], 'revenue_sgd': c['revenue_sgd'][i]} for i in range(n)]

def check(rows, o):
    ex = expand(o)
    if len(ex) != len(rows):
        return False
    for a, b in zip(rows, ex):
        rev = a['revenue_usd'] if a.get('revenue_usd') is not None else (a.get('revenue') or 0)
        if (a['date'], a['channel'], a['country'], a.get('requests') or 0, a.get('impressions') or 0, a.get('clicks') or 0) != \
           (b['date'], b['channel'], b['country'], b['requests'], b['impressions'], b['clicks']):
            return False
        if abs(rev - b['revenue']) > 1e-9 or abs((a.get('revenue_sgd') or 0) - b['revenue_sgd']) > 1e-9:
            return False
    return True

roots = sys.argv[1:] or ['/workspace/cse_deploy', '/workspace/cse_dash']
for root in roots:
    for src_name, out_name in [('data.json', 'dash_full.json'), ('data_recent.json', 'dash_recent.json')]:
        src = os.path.join(root, 'api/cse', src_name)
        if not os.path.exists(src):
            print('skip missing', src); continue
        rows = json.load(open(src, encoding='utf-8'))
        o = slim(rows)
        ok = check(rows, o)
        if not ok:
            print('VERIFY FAILED', src); sys.exit(1)
        out = os.path.join(root, 'api/cse', out_name)
        tmp = out + '.tmp'
        with open(tmp, 'w', encoding='utf-8') as f:
            json.dump(o, f, ensure_ascii=False, separators=(',', ':'))
        os.replace(tmp, out)
        print(root, out_name, 'rows', len(rows), 'bytes', os.path.getsize(out), 'verified OK')
