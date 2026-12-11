#!/usr/bin/env python3
"""Add coverage/ctr/rpm/ecpm/cpc to CSE API JSON under api/cse (USD + sgd).
Unified: rpm = revenue/impressions*1000; ecpm = revenue/requests*1000.
Run from cse_dash or cse_deploy root after regenerating CSE data."""
import json,glob,sys
root=sys.argv[1] if len(sys.argv)>1 else 'api/cse'
for f in sorted(glob.glob(root+'/**/*.json',recursive=True)):
  if f.endswith('products.json'): continue
  d=json.load(open(f))
  if not isinstance(d,list): continue
  for o in d:
    req=float(o.get('requests') or 0); imp=float(o.get('impressions') or 0)
    clk=float(o.get('clicks') or 0); rev=float(o.get('revenue') or 0)
    o['coverage']=round(imp/req,6) if req else 0
    o['ctr']=round(clk/imp,6) if imp else 0
    o['rpm']=round(rev/imp*1000,4) if imp else 0
    o['ecpm']=round(rev/req*1000,4) if req else 0
    o['cpc']=round(rev/clk,6) if clk else 0
  json.dump(d,open(f,'w'),ensure_ascii=False,separators=(',',':'))
  print('ok',f,len(d))
