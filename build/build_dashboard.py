#!/usr/bin/env python3
"""
AR Health Monitor — monthly build.
Usage: python3 build_dashboard.py AR.xlsx
Reads the live A/R sheet export + build/reference/reference_data.json, writes ../index.html.
Self-contained: no WebPT files needed. Quarterly/yield/AR-days come from reference_data.json
(refresh that quarterly when new Paid Claims are processed). AR days for the newest month is
carried forward from the last known daily charge rate.
Methodology (locked): CMS 1500 -> Workers Comp/Auto/Paper; Network Health excluded;
status vs each payer's Jan-2025+ own avg (green<=3, yellow 3-8, red>8 pt over 90, or >5 over-180);
$10K floor; tab labeled by run date, displayed as represented (prior) month; newest tab = current.
"""
import openpyxl, json, re, sys, os
from collections import defaultdict

HERE=os.path.dirname(os.path.abspath(__file__))
REPO=os.path.dirname(HERE)
XLSX=sys.argv[1] if len(sys.argv)>1 else os.path.join(HERE,'AR.xlsx')
REF=json.load(open(os.path.join(HERE,'reference','reference_data.json')))
FLOOR=10000; START='2025.01'; BENCH=11

wb=openpyxl.load_workbook(XLSX, read_only=True, data_only=True)
def pp(v):
    try:
        y=int(v); m=int(round((float(v)-y)*100)); return f"{y}.{m:02d}" if 1<=m<=12 else None
    except: return None
def shift(p):
    y,m=p.split('.'); y=int(y); m=int(m)-1
    if m==0: m=12; y-=1
    return f"{y}.{m:02d}"
def nums(r): return [float(x) if isinstance(x,(int,float)) else 0.0 for x in r[1:10]]

snaps=sorted([n for n in wb.sheetnames if re.fullmatch(r'20\d\d\.\d{2}',n)])
LATEST_TAB=snaps[-1]; LATEST=shift(LATEST_TAB)
EXCL=lambda n:n.startswith('NETWORK HEALTH')
payer_tabs=[n for n in wb.sheetnames[1:33] if not EXCL(n)]

def series_payertab(name):
    ws=wb[name]; seen={}
    for r in list(ws.iter_rows(values_only=True))[2:]:
        if not r: continue
        tp=pp(r[0])
        if not tp or tp>LATEST_TAB: continue
        b=nums(r); bal=b[8]
        if bal<=0: continue
        dp=shift(tp); o90=sum(b[3:8]); o180=b[6]+b[7]
        seen[dp]={'period':dp,'balance':round(bal,2),'b0':b[0],'b1':b[1],'b2':b[2],
                  'over90':round(o90,2),'over180':round(o180,2),
                  'pct_over90':round(o90/bal*100,2),'pct_over180':round(o180/bal*100,2)}
    return [seen[k] for k in sorted(seen)]
ar_history={n:series_payertab(n) for n in payer_tabs}

snaps2=[n for n in snaps if '2024.04'<=n<=LATEST_TAB]
wc_m={};au_m={};wp_m={}
for s in snaps2:
    ws=wb[s]; rows=list(ws.iter_rows(values_only=True)); wi=None
    for i,r in enumerate(rows):
        if r and r[0] and str(r[0]).strip().lower().startswith('workers comp'): wc_m[s]=nums(r); wi=i; break
    if wi is not None:
        for r in rows[wi+1:wi+6]:
            if r and r[0] and str(r[0]).strip().lower()=='auto': au_m[s]=nums(r); break
    for r in rows:
        if r and r[0] and 'workers comp group format' in str(r[0]).strip().lower(): wp_m[s]=nums(r); break
cms_m={pp(r[0]):nums(r) for r in list(wb['CMS 1500'].iter_rows(values_only=True))[2:] if r and pp(r[0]) and '2024.04'<=pp(r[0])<=LATEST_TAB}
paper_m={}
for tp in cms_m:
    cms=cms_m[tp]; wp=wp_m.get(tp,[0]*9); pb=[max(0.0,cms[i]-wp[i]) for i in range(9)]; pb[8]=sum(pb[:8]); paper_m[tp]=pb
def to_series(bm):
    out=[]
    for tp in sorted(bm):
        b=bm[tp]; bal=b[8]
        if bal<=0: continue
        dp=shift(tp); o90=sum(b[3:8]); o180=b[6]+b[7]
        out.append({'period':dp,'balance':round(bal,2),'b0':b[0],'b1':b[1],'b2':b[2],
            'over90':round(o90,2),'over180':round(o180,2),'pct_over90':round(o90/bal*100,2),'pct_over180':round(o180/bal*100,2)})
    return out
split={'Workers Comp':to_series(wc_m),'Auto':to_series(au_m),'Paper Claims':to_series(paper_m)}

# practice
practice=[]
for r in list(wb['TOTAL AR'].iter_rows(values_only=True))[2:]:
    if not r: continue
    tp=pp(r[0])
    if not tp or tp>LATEST_TAB: continue
    b=nums(r); bal=b[8]
    if bal<=0: continue
    practice.append({'period':shift(tp),'balance':round(bal,2),'pct_over90':round(sum(b[3:8])/bal*100,2),'pct_over180':round((b[6]+b[7])/bal*100,2)})
practice.sort(key=lambda x:x['period'])
pbal={p['period']:p['balance'] for p in practice}

# AR days: reuse reference history; append newest month via carried-forward daily rate
ar_days=[x for x in REF['ar_days_history'] if x['period']<LATEST]
ref_days=REF['ar_days_history']
rate=None
if ref_days:
    lastp=ref_days[-1]['period']
    if lastp in pbal and ref_days[-1]['ar_days']>0:
        rate=pbal[lastp]/ref_days[-1]['ar_days']
if LATEST in pbal and rate and rate>0:
    ar_days.append({'period':LATEST,'ar_days':round(pbal[LATEST]/rate,1)})
elif ref_days and ref_days[-1]['period']==LATEST:
    ar_days.append(ref_days[-1])

quarterly=REF['quarterly']; yields=REF['yield']

def baseline(s,f):
    v=[x[f] for x in s if START<=x['period']<LATEST]; return round(sum(v)/len(v),2) if v else None
def status(cur,b90,b180,bal):
    if b90 is None: return 'nobase'
    if bal<FLOOR: return 'good'
    o=cur['pct_over90']-b90; o2=cur['pct_over180']-(b180 or 0)
    if o>8 or o2>5: return 'red'
    if o>3 or o2>2: return 'yellow'
    return 'good'
def entry(name,s):
    cur=s[-1]; bal=cur['balance']; b90=baseline(s,'pct_over90'); b180=baseline(s,'pct_over180')
    return {'name':name,'balance':round(bal,2),'pct_0_30':round(cur['b0']/bal*100,1),'pct_31_60':round(cur['b1']/bal*100,1),
        'pct_61_90':round(cur['b2']/bal*100,1),'pct_over90':cur['pct_over90'],'pct_over180':cur['pct_over180'],
        'base90':b90,'base180':b180,'status':status(cur,b90,b180,bal),'yield':yields.get(name),'assignee':None}
payers=[]
for n in payer_tabs:
    if n=='CMS 1500' or not ar_history[n]: continue
    payers.append(entry(n,ar_history[n]))
ar_history.pop('CMS 1500',None)
for name,s in split.items():
    ar_history[name]=s; payers.append(entry(name,s))

tot=sum(p['balance'] for p in payers)
concentration={'total':round(tot,2),'payers':sorted([{'name':p['name'],'balance':p['balance'],'share':round(p['balance']/tot*100,1)} for p in payers],key=lambda x:-x['balance'])}

tr=[r for r in list(wb['TOTAL AR'].iter_rows(values_only=True))[2:] if r and pp(r[0])==LATEST_TAB][0]
tb=nums(tr); tbal=tb[8]
p90=[x['pct_over90'] for x in practice if START<=x['period']<LATEST]; p180=[x['pct_over180'] for x in practice if START<=x['period']<LATEST]
tb90=round(sum(p90)/len(p90),2); tb180=round(sum(p180)/len(p180),2)
tc90=round(sum(tb[3:8])/tbal*100,2); tc180=round((tb[6]+tb[7])/tbal*100,2)
def ts(c90,c180,b90,b180):
    o=c90-b90;o2=c180-b180; return 'red' if (o>8 or o2>5) else ('yellow' if (o>3 or o2>2) else 'good')
total={'name':'TOTAL AR','balance':round(tbal,2),'pct_0_30':round(tb[0]/tbal*100,1),'pct_31_60':round(tb[1]/tbal*100,1),
    'pct_61_90':round(tb[2]/tbal*100,1),'pct_over90':tc90,'pct_over180':tc180,'base90':tb90,'base180':tb180,
    'status':ts(tc90,tc180,tb90,tb180),'yield':yields.get('__TOTAL__',47.0)}

bundle={'meta':{'latest':LATEST,'latest_tab':LATEST_TAB,'floor':FLOOR,'baseline_start':START,'ar_days_benchmark':BENCH,'yield_year':'2025','label_mode':'represented'},
    'payers':payers,'ar_history':ar_history,'quarterly':quarterly,'practice':practice,'ar_days':ar_days,'concentration':concentration,'total':total}

TEMPLATE=open(os.path.join(HERE,'template.html')).read()
html=TEMPLATE.replace('__DATA__',json.dumps(bundle,separators=(',',':')))
open(os.path.join(REPO,'index.html'),'w').write(html)
open(os.path.join(REPO,'ar_monitor.html'),'w').write(html)

# emit a machine-readable summary for the scheduled task
summ={'display_month':LATEST,'from_tab':LATEST_TAB,'total_ar':round(tbal),
      'pct_over90':tc90,'typ_over90':tb90,'total_status':total['status'],
      'ar_days':ar_days[-1]['ar_days'] if ar_days else None,
      'reds':[p['name'] for p in payers if p['status']=='red'],
      'yellows':[p['name'] for p in payers if p['status']=='yellow'],
      'payer_count':len(payers)}
print(json.dumps(summ))
