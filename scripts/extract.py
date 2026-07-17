#!/usr/bin/env python3
import openpyxl, re, json, datetime as dt
from collections import defaultdict

SRC = '/sessions/magical-pensive-wright/mnt/uploads/california-iso-payments-calendar-2026.xlsx'
wb = openpyxl.load_workbook(SRC, data_only=True)
ws = wb['2026 CAISO Pmt Calendar MSTT']

COL_CALDATE = 1
COL_DAY     = 2
MILESTONES = {
    'T+9B':  {'label':'Initial Statement',      'pub':6,  'dispute':7,  'dlabel':'T+31B'},
    'T+70B': {'label':'Recalc Statement',       'pub':9,  'dispute':10, 'dlabel':'T+92B'},
    'T+11M': {'label':'Recalc Statement',       'pub':12, 'dispute':13, 'dlabel':'T+256B'},
    'T+21M': {'label':'Recalc Statement',       'pub':14, 'dispute':15, 'dlabel':'T+468B'},
    'T+24M': {'label':'Recalc Statement (final)','pub':16, 'dispute':None,'dlabel':None},
}
COL_INV_PUB = 17
COL_INV_DUE = 18

def clean(v):
    if v is None: return ''
    return str(v).replace('_x000D_','').replace('\r',' ').replace('\n',' ').strip()

row_date = {}; row_daylabel = {}; caiso_days = {}
for r in range(3, ws.max_row+1):
    cd = ws.cell(row=r, column=COL_CALDATE).value
    if isinstance(cd, dt.datetime): d = cd.date()
    elif isinstance(cd, dt.date):   d = cd
    else: continue
    iso = d.isoformat(); row_date[r]=iso
    daylabel = clean(ws.cell(row=r, column=COL_DAY).value); row_daylabel[r]=daylabel
    caiso_days[iso]={'day':d.strftime('%A'),'holiday':'(H)' in daylabel,'weekend':d.weekday()>=5,
                     'business':(not ('(H)' in daylabel) and d.weekday()<5)}

def parse_ranges(text):
    text = clean(text)
    if not text: return []
    out=[]
    for tok in [t.strip() for t in text.split(',') if t.strip()]:
        ann=''
        mm = re.search(r'([A-Za-z]{3,9}\s+\d{4}\s+Monthly)', tok)
        if mm: ann=mm.group(1); tok=tok.replace(mm.group(1),'').strip()
        m = re.match(r'^(\d{1,2})/(\d{1,2})\s*-\s*(\d{1,2})/(\d{1,2})/(\d{4})$', tok)
        if m:
            m1,d1,m2,d2,yr = map(int,m.groups())
            end=dt.date(yr,m2,d2); sy=yr-1 if m1>m2 else yr; start=dt.date(sy,m1,d1)
            out.append((start,end,ann)); continue
        m = re.match(r'^(\d{1,2})/(\d{1,2})/(\d{4})$', tok)
        if m:
            mm2,dd,yy=map(int,m.groups()); d=dt.date(yy,mm2,dd); out.append((d,d,ann)); continue
    return out

def daterange(a,b):
    cur=a
    while cur<=b: yield cur; cur+=dt.timedelta(days=1)

trade = defaultdict(lambda: defaultdict(dict))
def ingest_column(col, milestone, field):
    for r, iso in row_date.items():
        for (s,e,ann) in parse_ranges(ws.cell(row=r,column=col).value):
            monthly = bool(ann) or (e-s).days>=20
            for d in daterange(s,e):
                td=d.isoformat(); trade[td][milestone][field]=iso
                if ann: trade[td][milestone]['ann']=ann
                if monthly: trade[td][milestone]['monthly']=True
for mk,info in MILESTONES.items():
    ingest_column(info['pub'], mk, 'publish')
    if info['dispute']: ingest_column(info['dispute'], mk, 'dispute')

INV_TYPE_RE = re.compile(r'(T\+\d+[BM]?)\s+(Initial|Recalc)\s*:\s*(.+)')
# inv_index: td -> gkey(type|kind|period) -> {type,kind,cadence,period,publish,due,pstart,pend}
inv_index = defaultdict(lambda: defaultdict(dict))
def ingest_invoice(col, field):
    for r, iso in row_date.items():
        raw = clean(ws.cell(row=r,column=col).value)
        if not raw: continue
        for tok in [t.strip() for t in raw.split(',') if t.strip()]:
            m=INV_TYPE_RE.search(tok)
            if not m: continue
            ttype=m.group(1); kind=m.group(2); rng=m.group(3).strip()
            for (s,e,ann) in parse_ranges(rng):
                period=f'{s.strftime("%m/%d/%Y")} - {e.strftime("%m/%d/%Y")}'
                span=(e-s).days+1
                cadence='Monthly' if span>=20 else ('Weekly' if span>=4 else 'Daily')
                gkey=f'{ttype}|{kind}|{period}'
                for d in daterange(s,e):
                    td=d.isoformat(); g=inv_index[td][gkey]
                    g['type']=ttype; g['kind']=kind; g['cadence']=cadence; g['period']=period
                    g['pstart']=s.isoformat(); g['pend']=e.isoformat(); g[field]=iso
ingest_invoice(COL_INV_PUB,'publish'); ingest_invoice(COL_INV_DUE,'due')

spine=[]; d=dt.date(2026,1,1)
while d<=dt.date(2026,12,31):
    td=d.isoformat()
    rec={'date':td,'day':d.strftime('%A'),'dow':d.weekday(),'weekend':d.weekday()>=5,'milestones':{},'invoices':[]}
    for mk,info in MILESTONES.items():
        m=trade.get(td,{}).get(mk,{})
        rec['milestones'][mk]={'kind':info['label'],'publish':m.get('publish'),'dispute':m.get('dispute'),
                               'dlabel':info['dlabel'],'monthly':m.get('monthly',False),'ann':m.get('ann')}
    invs=list(inv_index.get(td,{}).values())
    cad_order={'Weekly':0,'Daily':1,'Monthly':2}
    type_order={'T+9B':0,'T+70B':1,'T+11M':2,'T+21M':3,'T+24M':4}
    invs.sort(key=lambda g:(type_order.get(g['type'],9), cad_order.get(g.get('cadence'),9)))
    rec['invoices']=invs
    spine.append(rec); d+=dt.timedelta(days=1)

holidays_2026=sorted([iso for r,iso in row_date.items() if iso.startswith('2026') and '(H)' in row_daylabel.get(r,'')])
out={'meta':{'source':'california-iso-payments-calendar-2026.xlsx','sheet':ws.title,'title':'CAISO Payments Calendar 2026',
     'span':'January 1, 2026 - December 31, 2026','tz':'Pacific Time (PT) except as noted',
     'generated':dt.datetime.now().isoformat(timespec='seconds'),
     'milestone_defs':{
        'T+9B':'Initial Statement, 9 business days after trade date. SC dispute review closes T+31B.',
        'T+70B':'Recalculation Statement at 70 business days. SC dispute review closes T+92B.',
        'T+11M':'Recalculation Statement ~11 months (T+234B), optional. SC dispute review closes T+256B.',
        'T+21M':'Recalculation Statement ~21 months (T+446B), optional. SC dispute review closes T+468B.',
        'T+24M':'Final Recalculation Statement ~24 months (T+512B), optional. No further SC review.'}},
     'holidays_2026':holidays_2026,'trade_dates':spine}
json.dump(out, open('/sessions/magical-pensive-wright/mnt/outputs/caiso_data.json','w'), separators=(',',':'))

w9=sum(1 for x in spine if x['milestones']['T+9B']['publish'])
w70=sum(1 for x in spine if x['milestones']['T+70B']['publish'])
wi=sum(1 for x in spine if x['invoices'])
print('spine:',len(spine),'| T+9B pub:',w9,'| T+70B pub:',w70,'| w/invoice:',wi)
print('holidays 2026:',holidays_2026)
import pprint
for s in spine:
    if s['date'] in ('2026-01-15','2026-06-15','2026-09-30'): pprint.pprint(s)
