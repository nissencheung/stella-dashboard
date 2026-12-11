"""gofinds AFS -> 测试CSE. Usage: ./sync.sh [--no-deploy] [--days N]"""
import json,os,sys,datetime,subprocess,urllib.request
B='/workspace/gofinds';SRC='/workspace/cse_dash';DEP='/workspace/cse_deploy';API='https://ads.gofinds.xyz/prod-api/api/google/adSense/afsList'
tz=datetime.timezone(datetime.timedelta(hours=8));now=datetime.datetime.now(tz)
days=int(sys.argv[sys.argv.index('--days')+1]) if '--days' in sys.argv else 30
tok=os.environ.get('GOFINDS_API_TOKEN')
if not tok: sys.exit('ERROR: GOFINDS_API_TOKEN not set')
s=(now.date()-datetime.timedelta(days=days-1)).isoformat();e=now.date().isoformat()
rows=[];calls=0
for pn in (1,2,3):
    req=urllib.request.Request(API,json.dumps({'startDate':s,'endDate':e,'pageSize':500,'pageNum':pn,'timeZones':['ACCOUNT_TIME_ZONE','GOOGLE_TIME_ZONE']}).encode(),
        {'Authorization':'Bearer '+tok,'Content-Type':'application/json','User-Agent':'Mozilla/5.0'})
    calls+=1
    try: j=json.load(urllib.request.urlopen(req,timeout=60))
    except Exception as x: sys.exit(f'ERROR: API request failed ({type(x).__name__}: {str(x)[:120]}); data unchanged')
    if j.get('code')!=200: sys.exit(f"ERROR: API code={j.get('code')} msg={j.get('msg')}; data unchanged")
    rows+=j.get('data') or []
    if len(rows)>=int(j.get('total') or 0) or not j.get('data'): break
sp=f'{B}/store.json';store=json.load(open(sp)) if os.path.exists(sp) else {}
store={(k if k.count('|')==2 else k+'|ACCOUNT_TIME_ZONE'):{**v,'timeZone':v.get('timeZone','ACCOUNT_TIME_ZONE'),'tz_offset':v.get('tz_offset','UTC+8')} for k,v in store.items()}
tzs={r.get('timeZone') for r in rows}
if rows and tzs!={'ACCOUNT_TIME_ZONE','GOOGLE_TIME_ZONE'}: sys.exit(f'ERROR: expected both timezones, got {tzs}; data unchanged')
N=['clicks','impressions','totalRequests','matchingRequests','funnelClicks','funnelImpressions','funnelRequests']
for r in rows:
    o={'date':r['date'],'site':r['site'],'timeZone':r.get('timeZone') or 'ACCOUNT_TIME_ZONE','tz_offset':'UTC-7' if r.get('timeZone')=='GOOGLE_TIME_ZONE' else 'UTC+8','revenue':float(r.get('revenue') or 0),**{k:int(r.get(k) or 0) for k in N},
       'api_ctr':r.get('ctr'),'api_rpm':r.get('rpm'),'api_ecpm':r.get('averageEcpm'),'api_cpc':r.get('cpc'),'api_matchRate':r.get('matchRate'),'currency':'USD'}
    store[f"{r['site']}|{r['date']}|{o['timeZone']}"]=o
tmp=sp+'.tmp';json.dump(store,open(tmp,'w'),ensure_ascii=False);os.replace(tmp,sp)
def der(rs):
    rv=round(sum(r['revenue'] for r in rs),2);c=sum(r['clicks'] for r in rs);im=sum(r['impressions'] for r in rs);tr=sum(r['totalRequests'] for r in rs);mr=sum(r['matchingRequests'] for r in rs)
    return dict(revenue=rv,totalRequests=tr,matchingRequests=mr,impressions=im,clicks=c,ctr=round(c/im,4) if im else 0,matchRate=round(mr/tr,4) if tr else 0,
        rpm=round(rv/im*1000,2) if im else 0,ecpm=round(rv/tr*1000,2) if tr else 0,cpc=round(rv/c,4) if c else 0,currency='USD')
ALL=list(store.values());today=now.date().isoformat();summ=[]
TZ={'ACCOUNT_TIME_ZONE':('UTC+8','',datetime.timezone(datetime.timedelta(hours=8))),'GOOGLE_TIME_ZONE':('UTC-7','/google_tz',datetime.timezone(datetime.timedelta(hours=-7)))}
for TZN,(off,sub,zz) in TZ.items():
    data=sorted([r for r in ALL if r['timeZone']==TZN],key=lambda r:(r['date'],r['site']))
    td=datetime.datetime.now(zz).date().isoformat()
    for r in data: r.update(der([r])); r['partial']=r['date']>=td
    bd={};bs={}
    for r in data: bd.setdefault(r['date'],[]).append(r); bs.setdefault(r['site'],[]).append(r)
    sd=[{'date':d,'timeZone':TZN,**der(v)} for d,v in sorted(bd.items())];ss=[{'site':k,'timeZone':TZN,'first_date':v[0]['date'],'last_date':v[-1]['date'],**der(v)} for k,v in bs.items()]
    meta={'source':'ads.gofinds.xyz','endpoint':'POST /prod-api/api/google/adSense/afsList','timeZone':TZN,'tz_offset':off,'currency':'USD','refresh':'约20分钟',
     'synced_at':now.strftime('%Y-%m-%d %H:%M')+' (UTC+8)','latest_date':data[-1]['date'] if data else None,'first_date':data[0]['date'] if data else None,'rows':len(data),'sites':sorted(bs),
     'variants':{'ACCOUNT_TIME_ZONE':'api/test_cse/','GOOGLE_TIME_ZONE':'api/test_cse/google_tz/'}}
    for root in (SRC,DEP):
        a=f'{root}/api/test_cse{sub}';os.makedirs(a,exist_ok=True)
        for n,v in (('data',data),('summary_date',sd),('summary_site',ss),('meta',meta)):
            json.dump(v,open(f'{a}/{n}.json.tmp','w'),ensure_ascii=False);os.replace(f'{a}/{n}.json.tmp',f'{a}/{n}.json')
    t=der(data);summ.append(f"{off}: rows={len(data)} {meta['first_date']}..{meta['latest_date']} rev=${t['revenue']} req={t['totalRequests']} clicks={t['clicks']}")
for f in ('index.html','api.html'): subprocess.run(['cp',f'{SRC}/{f}',f'{DEP}/{f}'])
subprocess.run(['python3', '/workspace/cse_build_dash_slim.py', SRC, DEP], capture_output=True, text=True)  # dashboard-only slim CSE data (20261209)
dep='skipped'
if '--no-deploy' not in sys.argv:
    p=subprocess.run(['surge',DEP,'nissen-cse-avswrw.surge.sh'],capture_output=True,text=True);dep='OK' if p.returncode==0 else 'FAILED'
    if p.returncode: print(p.stdout[-300:]+p.stderr[-300:]);
print(f"test_cse: api_calls={calls} fetched={len(rows)} ({s}..{e}) | "+" | ".join(summ)+f" | synced {now.strftime('%H:%M')} UTC+8 | deploy {dep}")
sys.exit(0 if dep!='FAILED' else 3)
