#!/usr/bin/env python3
"""Build api/cse/data_recent.json (last N days) for fast first paint.
Keeps full api/cse/data.json untouched. Run after CSE data regenerate.
Usage: python3 /workspace/cse_build_recent.py [/workspace/cse_deploy] [/workspace/cse_dash]
"""
import json, sys, os
from datetime import date, timedelta
DAYS = 45
roots = sys.argv[1:] or ['/workspace/cse_deploy', '/workspace/cse_dash']
for root in roots:
    src = os.path.join(root, 'api/cse/data.json')
    if not os.path.exists(src):
        print('skip missing', src); continue
    data = json.load(open(src))
    if not data:
        open(os.path.join(root, 'api/cse/data_recent.json'), 'w').write('[]'); continue
    end = max(r['date'] for r in data)
    start = (date.fromisoformat(end) - timedelta(days=DAYS - 1)).isoformat()
    recent = [r for r in data if r['date'] >= start]
    out = os.path.join(root, 'api/cse/data_recent.json')
    json.dump(recent, open(out, 'w'), ensure_ascii=False, separators=(',', ':'))
    meta = {'start': start, 'end': end, 'days': DAYS, 'rows': len(recent), 'full_rows': len(data)}
    json.dump(meta, open(os.path.join(root, 'api/cse/data_recent_meta.json'), 'w'), ensure_ascii=False)
    print(root, 'recent', start, end, 'rows', len(recent), 'bytes', os.path.getsize(out))
