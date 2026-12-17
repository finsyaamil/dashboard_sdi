import sys,json,re,datetime,openpyxl
import os,argparse
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
from common2 import *
ap=argparse.ArgumentParser();ap.add_argument("xlsx");ap.add_argument("index");ap.add_argument("--ar");ap.add_argument("--so");A=ap.parse_args()
XL=A.xlsx
wb=openpyxl.load_workbook(XL,data_only=True,read_only=True)
S=lambda n: rows_xlsx(wb,n)
s=open(A.index,encoding='utf-8').read()
dec=json.JSONDecoder()
def span(s,marker):
    i=s.index(marker)+len(marker); o,e=dec.raw_decode(s[i:]); return i,i+e,o
# ---- parse
om=build_omzet(S('data_omset'),'SDInsani'); bu=build_omzet(S('data_budget_omset'),'SDI')
sa=build_saldo(S('data_saldo')); ca=build_cash(S('data_cash'),sa)
try:
    it=build_sched_items(S('data_schedule1')); sc=build_sched(it) if it else None
except Exception as ex:
    it=[]; sc=None
SCHED_OK = bool(it)
if not SCHED_OK: print('!! data_schedule1 kosong/#ERROR -> schedule TIDAK diubah')
def cfcell(v):
    if v is None: return ''
    if isinstance(v,(datetime.datetime,datetime.date)): return f'{MN[v.month-1]}-{v.year%100:02d}'
    if isinstance(v,bool): return str(v)
    if isinstance(v,(int,float)): return str(int(round(v))) if abs(v-round(v))<1e-9 or abs(v)>=1000 else repr(round(v,6))
    return str(v)
cfr=[[cfcell(v) for v in r] for r in S('link_cash_flow26')]
W=max(65,max(max([j for j,c in enumerate(r) if c!='']+[0])+1 for r in cfr)); cfr=[(r+['']*W)[:W] for r in cfr]
lpk=build_lpk(S('data_lpk'))
_,_,D0=span(s,'window.__DATA__ = ')
pnl=build_pnl(S('data_lr'),D0['pnlData']['accountOrder'])
lastSaldoRow=[x for x in sa if x['debit'] or x['kredit']][-1]
lastCashRow=[x for x in ca if x['realCashIn'] or x['realCashOut']][-1]
lastOm=[x['date'] for x in om if x['netto']>0][-1]
# ---- __DATA__
i,e,D=span(s,'window.__DATA__ = ')
if A.ar: latest_ar,ar_items,ar_tl,ar_dr=build_ar(read_ar(A.ar)); D['arItems']=ar_items
D.update(omzetRaw=om,budgetRaw=bu,saldoRaw=sa,cashProjRaw=[{k:v for k,v in x.items() if k!='saldoTersedia'} for x in ca],cfDetailRaw=cfr,pnlData=pnl,lastActualSaldo=lastSaldoRow['saldoAkhir'],lpk=lpk)
if SCHED_OK: D['sched']=sc
s=s[:i]+json.dumps(D,ensure_ascii=False)+s[e:]
# ---- CP
i,e,CP=span(s,'const CP = ')
CP.update(cashDaily=ca,lastActualCash=lastCashRow['date'],omzetNettoDaily={x['date']:x['netto'] for x in om},saldoDaily=sa,lastActualOmzet=lastOm,lastActualSaldo=lastSaldoRow['date'])
if SCHED_OK: CP['scheduleItems']=it
s=s[:i]+json.dumps(CP,ensure_ascii=False)+s[e:]
# ---- patch lpk
i,e,_o=span(s,'window.__DATA__.lpk = ')
s=s[:i]+json.dumps(lpk,ensure_ascii=False)+s[e:]

import re as _re
for marker in (() if not A.ar else ('const EXTRA = ','window.__EXTRA__ = ')):
    for m in list(_re.finditer(_re.escape(marker),s))[::-1]:
        if s[m.end()] not in '{': continue
        i=m.end(); o,e=dec.raw_decode(s[i:]); o['piutang_timeline']=ar_tl; o['piutang_cust_drill']=ar_dr
        s=s[:i]+json.dumps(o,ensure_ascii=False)+s[i+e:]
if A.ar:
    s,nsnap=_re.subn(r'AR_SNAPSHOT_DATE\s*=\s*"[^"]*"','AR_SNAPSHOT_DATE = "'+latest_ar+'"',s); assert nsnap>=1
# ---- SO Analysis DATA (const DATA kedua)
so={'rows':[]}
if A.so:
    pos=[m.start() for m in _re.finditer(r'const DATA = ',s)][1]
    i=pos+len('const DATA = '); o,e=dec.raw_decode(s[i:]); assert 'rows' in o
    so=build_so(A.so); o.update(so)
    s=s[:i]+json.dumps(o,ensure_ascii=False)+s[i+e:]
print('AR',latest_ar if A.ar else 'tetap','SO',len(so['rows']) if A.so else 'tetap')
open(A.index,'w',encoding='utf-8').write(s)
print('omzet',len(om),'last',lastOm,'| saldo',len(sa),lastSaldoRow['date'],lastSaldoRow['saldoAkhir'],'| cash',lastCashRow['date'],'| sched',len(it),'| cf',len(cfr),W,'| lpk',lpk['latestMonth'],'| pnl',len(pnl['data']))
