#!/usr/bin/env python3
"""Import 小米观星 AFS → CPS实时变现数据 CSV export into Stella Dashboard.

Usage: python3 import_afs.py <csv_path> [--deploy]   (csv_path defaults to /home/box/Downloads/list.csv)
API sync (no deploy): python3 /workspace/afs/api/sync_afs_api.py

- Archives the CSV to raw/list_<YYYYMMDD_HHMM>.csv (skips if identical file already archived)
- Merges rows into afs_rows.json keyed by (date,country,channel); newer export overwrites
  the same key, dates/keys absent from a new export are kept.
- Writes api/afs/{data,summary_date,summary_country,summary_channel,summary_date_channel,meta}.json
  into cse_dash and cse_deploy.
- 类型规则：观星里「渠道」与「词库」是同一流量的两套拆分，不可加总。
    渠道：99996 / 99999（newsglideway）、80000（huntgo 布局渠道）；
          以及名称不含抽样/行业词/精确词的其它渠道号。
    词库：99993 / 99994 / 99995、80001 / 80002 / 80003；
          以及名称含「抽样」「行业词」「精确词」的渠道号。
    日/国家/区间合计（summary_date、summary_country）只统计类型=渠道的行；
    词库行保留在 data / summary_channel / summary_date_channel 明细中，并带 kind 字段。
- Metric rules (aggregates recomputed from sums):
    eCPM = revenue / impressions * 1000   (Xiaomi 观星 definition, = per-impression)
    CTR  = clicks / impressions
    CPC  = revenue / clicks
    coverage (广告覆盖率): per-row value kept as given (0-1 decimal). Aggregates use the
    impression-weighted mean of row coverage over rows with impressions>0 (the request
    denominator is not exported, so a true sum-based ratio is not derivable; approximate).
- Partial/realtime: a date is partial (实时, not complete) when it is >= the date of the row's
  更新时间 (source update time, UTC+8). Each row and summary carries partial=true/false.
- Revenue assumed USD. Idempotent: re-running with the same CSV yields identical output
  (except meta.imported_at).
"""
import csv, json, os, sys, shutil, hashlib, subprocess, datetime as dt

BASE = os.path.dirname(os.path.abspath(__file__))
STORE = os.path.join(BASE, 'afs_rows.json')
RAW = os.path.join(BASE, 'raw')
OUTS = ['/workspace/cse_dash/api/afs', '/workspace/cse_deploy/api/afs']
DEPLOY = ['surge', '/workspace/cse_deploy', 'nissen-cse-avswrw.surge.sh']
TZ8 = dt.timezone(dt.timedelta(hours=8))

CHANNEL_IDS = {'99996', '99999', '80000'}
LEXICON_IDS = {'99993', '99994', '99995', '80001', '80002', '80003'}
LEXICON_NAME_KEYS = ('抽样', '行业词', '精确词')


def row_kind(channel, channel_name=''):
    ch = str(channel or '').strip()
    if ch in CHANNEL_IDS:
        return '渠道'
    if ch in LEXICON_IDS:
        return '词库'
    name = channel_name or ''
    if any(k in name for k in LEXICON_NAME_KEYS):
        return '词库'
    return '渠道'


def f(x):
    try: return float(str(x).replace(',', '').replace('%', '').strip() or 0)
    except ValueError: return 0.0

def sha(p):
    return hashlib.sha256(open(p, 'rb').read()).hexdigest()

def archive(src):
    os.makedirs(RAW, exist_ok=True)
    h = sha(src)
    for n in sorted(os.listdir(RAW)):
        if sha(os.path.join(RAW, n)) == h:
            return os.path.join(RAW, n), False
    ts = dt.datetime.fromtimestamp(os.path.getmtime(src), TZ8).strftime('%Y%m%d_%H%M')
    dst = os.path.join(RAW, f'list_{ts}.csv'); i = 1
    while os.path.exists(dst):
        dst = os.path.join(RAW, f'list_{ts}_{i}.csv'); i += 1
    shutil.copy2(src, dst)
    return dst, True

def parse(path):
    rows = []
    with open(path, encoding='utf-8-sig', newline='') as fh:
        for r in csv.DictReader(fh):
            if not r.get('日期'): continue
            imp, clk, rev = int(f(r['展示次数'])), int(f(r['点击次数'])), round(f(r['收入']), 6)
            ch, name = r['渠道号'].strip(), r['渠道名'].strip()
            rows.append({
                'date': r['日期'].strip()[:10], 'product': r['产品'].strip(),
                'country': r['地区'].strip(), 'channel': ch,
                'channel_name': name, 'kind': row_kind(ch, name),
                'revenue': rev, 'impressions': imp, 'clicks': clk,
                'coverage': round(f(r['广告覆盖率']) / 100, 6),
                'api_ecpm': f(r['eCPM']), 'api_ctr': round(f(r['点击率']) / 100, 6), 'api_cpc': f(r['CPC']),
                'updated_at': r['更新时间'].strip(), 'currency': 'USD',
                'partial': r['日期'].strip()[:10] >= r['更新时间'].strip()[:10],
            })
    return rows

def der(o):
    i, c, r = o['impressions'], o['clicks'], o['revenue']
    o['revenue'] = round(r, 4)
    o['ecpm'] = round(r / i * 1000, 4) if i else 0.0
    o['ctr'] = round(c / i, 6) if i else 0.0
    o['cpc'] = round(r / c, 4) if c else 0.0
    return o

def agg(rows, *keys):
    m = {}
    for r in rows:
        k = tuple(r[x] for x in keys)
        o = m.setdefault(k, {**{x: r[x] for x in keys}, 'revenue': 0.0, 'impressions': 0, 'clicks': 0, '_cw': 0.0, 'rows': 0, 'partial': False})
        if 'channel' in keys:
            o['channel_name'] = r['channel_name']
            o['kind'] = r.get('kind') or row_kind(r['channel'], r.get('channel_name', ''))
        if 'product' in keys or 'channel' in keys:
            o['product'] = r.get('product') or o.get('product')
        o['partial'] = o['partial'] or r.get('partial', False)
        o['revenue'] += r['revenue']; o['impressions'] += r['impressions']; o['clicks'] += r['clicks']
        o['_cw'] += r['coverage'] * r['impressions']; o['rows'] += 1
    out = []
    for k in sorted(m):
        o = m[k]; cw = o.pop('_cw')
        o['coverage'] = round(cw / o['impressions'], 6) if o['impressions'] else None
        out.append(der(o))
    return out

def wj(path, obj):
    tmp = path + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as fh:
        json.dump(obj, fh, ensure_ascii=False, separators=(',', ':'))
    os.replace(tmp, path)

def import_csv(src, deploy=False):
    new = parse(src)
    if not new: sys.exit(f'no rows in {src}')
    arc, copied = archive(src)
    src_upd = max(r['updated_at'] for r in new)
    store = json.load(open(STORE)) if os.path.exists(STORE) else {}
    for r in new:
        k = f"{r['date']}|{r['country']}|{r['channel']}"
        old = store.get(k)
        if old is None or r['updated_at'] >= old.get('updated_at', ''):
            store[k] = r
    wj(STORE, dict(sorted(store.items())))
    for v in store.values():  # re-evaluate partial against the latest source update time
        v['kind'] = row_kind(v['channel'], v.get('channel_name', ''))
        v['partial'] = v['date'] >= max(v['updated_at'], src_upd)[:10]
    rows = [der(dict(v)) for v in sorted(store.values(), key=lambda r: (r['date'], 0 if r.get('kind')=='渠道' else 1, r['channel'], -r['revenue'], r['country']))]
    ch_rows = [r for r in rows if r.get('kind') == '渠道']
    lex_rows = [r for r in rows if r.get('kind') == '词库']
    sd, sc = agg(ch_rows, 'date'), agg(ch_rows, 'country')
    sch, sdc = agg(rows, 'channel'), agg(rows, 'date', 'channel')
    sd_lex = agg(lex_rows, 'date')
    for o in sc + sch: o.pop('partial', None)
    sc.sort(key=lambda o: (-o['revenue'], -o['impressions'], o['country']))
    dates = sorted({r['date'] for r in rows})
    products = sorted({r['product'] for r in rows if r.get('product')})
    kind_map = {}
    for r in rows:
        kind_map[r['channel']] = r['kind']
    meta = {
        'source': '小米观星 AFS CPS实时变现数据',
        'product': ' / '.join(products) if products else 'newsglideway.com',
        'products': products,
        'channels': sorted({r['channel'] for r in ch_rows}),
        'lexicon_channels': sorted({r['channel'] for r in lex_rows}),
        'channel_names': sorted({r['channel_name'] for r in rows}),
        'kind_map': kind_map,
        'currency': 'USD', 'first_date': dates[0], 'latest_date': dates[-1],
        'source_updated_at': max(r['updated_at'] for r in rows),
        'imported_at': dt.datetime.now(TZ8).strftime('%Y-%m-%d %H:%M:%S'),
        'rows': len(rows), 'channel_rows': len(ch_rows), 'lexicon_rows': len(lex_rows),
        'partial_dates': sorted({r['date'] for r in rows if r['partial']}),
        'latest_complete_date': max([d for d in dates if d not in {r['date'] for r in rows if r['partial']}], default=None),
        'channel_map': {r['channel']: r['channel_name'] for r in rows}, 'last_raw': os.path.basename(arc),
        'total_rule': '日/国家/区间合计仅统计类型=渠道的行；词库为同一流量的另一套拆分，明细可见但不计入合计，以免重复计算。',
        'coverage_note': '行级广告覆盖率按源数据保留；汇总为按展示加权的近似值',
    }
    for d in OUTS:
        os.makedirs(d, exist_ok=True)
        wj(os.path.join(d, 'data.json'), rows)
        wj(os.path.join(d, 'summary_date.json'), sd)
        wj(os.path.join(d, 'summary_date_lexicon.json'), sd_lex)
        wj(os.path.join(d, 'summary_country.json'), sc)
        wj(os.path.join(d, 'summary_channel.json'), sch)
        wj(os.path.join(d, 'summary_date_channel.json'), sdc)
        wj(os.path.join(d, 'meta.json'), meta)
    print(f"imported {len(new)} rows from {src} ({'archived' if copied else 'already archived'} → {arc}); store {len(rows)} rows, {meta['first_date']}..{meta['latest_date']}")
    print(f"  total rule: 合计仅渠道 {meta['channels']}；词库不计入 {meta['lexicon_channels']}")
    lex_by = {o['date']: o for o in sd_lex}
    for o in sd:
        lx = lex_by.get(o['date'])
        lex_s = f"  词库对照 ${lx['revenue']:.2f} / imp {lx['impressions']} / clk {lx['clicks']}" if lx else "  词库对照 无"
        print(f"  {o['date']}{' (实时)' if o['partial'] else ''}  渠道合计 ${o['revenue']:.2f}  impressions {o['impressions']}  clicks {o['clicks']}  eCPM {o['ecpm']}  CTR {o['ctr']*100:.2f}%  CPC {o['cpc']}{lex_s}")
    for o in sdc:
        print(f"    {o['date']} {o['kind']} {o['channel']} {o.get('channel_name','')}  ${o['revenue']:.2f}  imp {o['impressions']}  clk {o['clicks']}")
    if deploy:
        subprocess.run(DEPLOY, check=True)
    return {
        'src': src, 'archived': arc, 'copied': copied,
        'imported': len(new), 'store': len(rows),
        'first_date': meta['first_date'], 'latest_date': meta['latest_date'],
        'summary_date': sd, 'summary_date_lexicon': sd_lex,
        'summary_date_channel': sdc, 'meta': meta,
    }

def main():
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    src = args[0] if args else '/home/box/Downloads/list.csv'
    import_csv(src, deploy='--deploy' in sys.argv)

if __name__ == '__main__':
    main()
