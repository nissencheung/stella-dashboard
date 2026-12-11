#!/usr/bin/env python3
"""Sync backstage.sve.cc (pid stell-browser-netwrok) feed data into CSE dashboard.
Usage: put fresh day.xls / country.xls in /workspace/sve_feed/, then: python3 sync.py [--no-deploy]"""
import re, json, sys, os, shutil, subprocess, datetime, html
B='/workspace/sve_feed'; SRC='/workspace/cse_dash'; DEP='/workspace/cse_deploy'
STORE=f'{B}/store_day.json'; REVISE_DAYS=7
def rows(p):
    s=open(p,encoding='utf-8').read()
    out=[[html.unescape(x).strip() for x in re.findall(r'<Data[^>]*>(.*?)</Data>',r,re.S)] for r in re.findall(r'<Row.*?</Row>',s,re.S)]
    return out[0],[r for r in out[1:] if r and r[0]!='Total']
num=lambda v:float(v.replace('$','').replace(',','').replace('%','') or 0)
def rec(r,key):
    o={key:r[0],'page_views':int(num(r[1])),'pct_with_ads':round(num(r[2])/100,4),'views_with_ads':int(num(r[3])),'ctr':round(num(r[4])/100,4),
       'clicks':int(num(r[5])),'cpc':num(r[6]),'rpm':num(r[7]),'revenue':num(r[8]),'currency':'USD','source':'backstage.sve.cc'}
    return o
now=datetime.datetime.now()
store={r['date']:r for r in json.load(open(STORE))} if os.path.exists(STORE) else {}
_,dr=rows(f'{B}/day.xls'); new={r[0]:rec(r,'date') for r in dr}
cut=(max(new)>'' and (datetime.date.fromisoformat(max(new))-datetime.timedelta(days=REVISE_DAYS)).isoformat())
for d,o in new.items():
    if d not in store or d>=cut or store[d]!=o: store[d]=o   # upsert; fresh export always wins
today=now.date().isoformat()
for o in store.values(): o['partial']=o['date']>=today
data=[store[d] for d in sorted(store)]
first=next((i for i,o in enumerate(data) if o['page_views']>0),len(data))
json.dump(data,open(STORE,'w'))
data=data[first:]  # drop leading all-zero days (pre-launch)
_,cr=rows(f'{B}/country.xls'); ctry=sorted([rec(r,'country') for r in cr],key=lambda o:-o['revenue'])
ds=[r[0] for r in dr]; rng={'start':min(ds),'end':max(ds)}
def agg(rs):
    pv=sum(r['page_views'] for r in rs);va=sum(r['views_with_ads'] for r in rs);c=sum(r['clicks'] for r in rs);rv=round(sum(r['revenue'] for r in rs),2)
    return dict(page_views=pv,views_with_ads=va,clicks=c,revenue=rv,pct_with_ads=round(va/pv,4) if pv else 0,ctr=round(c/va,4) if va else 0,
                cpc=round(rv/c,4) if c else 0,rpm=round(rv/va*1000,2) if va else 0,currency='USD')
months={}
for r in data: months.setdefault(r['date'][:7],[]).append(r)
summ=[{'month':m,**agg(v)} for m,v in sorted(months.items())]
meta={'source':'backstage.sve.cc','pid':'stell-browser-netwrok','currency':'USD','synced_at':now.strftime('%Y-%m-%d %H:%M')+' (UTC+8)',
      'latest_date':data[-1]['date'],'latest_partial':data[-1]['partial'],'country_range':rng,'days':len(data)}
for root in (SRC,DEP):
    a=f'{root}/api/feed'; os.makedirs(a,exist_ok=True)
    json.dump(data,open(f'{a}/data.json','w'),ensure_ascii=False)
    json.dump(summ,open(f'{a}/summary_month.json','w'),ensure_ascii=False)
    json.dump(ctry,open(f'{a}/summary_country.json','w'),ensure_ascii=False)
    json.dump(meta,open(f'{a}/meta.json','w'),ensure_ascii=False)
# ---- multi-pid: per-pid exports in pids/<pid>/{day,country}.xls ----
PIDS=['stell-brow-gl-en','stell-brow-indonesia','stell-brow-malaysia','stell-brow-philippine','stell-brow-thailand','stell-brow-us','stell-brow-vietnam','stell-browser-netwrok','stell-ls-gl-en','stell-ls-network','stell-ls-us','stell-min-gl-us','stell-min-indonesia','stell-min-malaysia','stell-min-netwrok','stell-min-philippine','stell-min-thailand','stell-min-us','stell-min-vietnam','stell-network']
DEF='stell-browser-netwrok'; plist=[]
for pid in PIDS:
    if pid==DEF: pd_,pc_,pm_=data,ctry,meta
    else:
        d=f'{B}/pids/{pid}'
        if not os.path.exists(f'{d}/day.xls'): plist.append({'pid':pid,'has_data':False}); continue
        _,x=rows(f'{d}/day.xls'); pd_=[rec(r,'date') for r in sorted(x)]
        for o in pd_: o['partial']=o['date']>=today
        pc_=sorted([rec(r,'country') for r in rows(f'{d}/country.xls')[1]],key=lambda o:-o['revenue']) if os.path.exists(f'{d}/country.xls') else []
        pm_={**meta,'pid':pid,'latest_date':pd_[-1]['date'] if pd_ else None,'days':len(pd_)}
    plist.append({'pid':pid,'has_data':True,'default':pid==DEF,'latest_date':pm_['latest_date']})
    for root in (SRC,DEP):
        a=f'{root}/api/feed/pid/{pid}'; os.makedirs(a,exist_ok=True)
        json.dump(pd_,open(f'{a}/data.json','w'),ensure_ascii=False); json.dump(pc_,open(f'{a}/summary_country.json','w'),ensure_ascii=False); json.dump(pm_,open(f'{a}/meta.json','w'),ensure_ascii=False)
for root in (SRC,DEP): json.dump({'default':DEF,'pids':plist},open(f'{root}/api/feed/pids.json','w'),ensure_ascii=False)
if '--no-deploy' not in sys.argv:
    r=subprocess.run(['surge',DEP,'nissen-cse-avswrw.surge.sh'],capture_output=True,text=True)
    print('deploy:', 'OK' if r.returncode==0 else 'FAILED\n'+r.stdout[-500:]+r.stderr[-500:])
y=(now.date()-datetime.timedelta(days=1)).isoformat(); yr=store.get(y,{}).get('revenue')
t=agg(data)
print(f"latest={meta['latest_date']}{' (partial)' if meta['latest_partial'] else ''} | yesterday {y} revenue=${yr} | total {data[0]['date']}..{data[-1]['date']} revenue=${t['revenue']} pv={t['page_views']} clicks={t['clicks']} | synced {meta['synced_at']}")
