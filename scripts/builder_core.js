/* ==== CAISO seed (compact) — everything else is computed ==== */
const HOL=["2026-01-01","2026-01-19","2026-02-16","2026-05-25","2026-07-03","2026-09-07","2026-11-26","2026-11-27","2026-12-25"];
const INV=[[9,0,2,0,0,13,20],[9,0,1,0,30,48,54],[70,1,2,0,0,104,110],[70,1,1,0,30,139,146],[9,0,0,1,6,20,26],[70,1,0,1,6,111,117],[9,0,0,7,13,27,33],[70,1,0,7,13,118,124],[9,0,0,14,21,34,40],[70,1,0,14,21,125,131],[9,0,0,22,28,41,48],[70,1,0,22,28,132,138],[9,0,0,31,34,48,54],[9,0,1,31,58,76,82],[70,1,0,31,34,139,146],[70,1,1,31,58,167,173],[9,0,0,35,41,55,61],[70,1,0,35,41,146,152],[9,0,0,42,49,62,68],[70,1,0,42,49,153,159],[9,0,0,50,56,69,75],[70,1,0,50,56,160,166],[9,0,0,59,63,76,82],[9,0,1,59,89,104,110],[70,1,0,59,63,167,173],[70,1,1,59,89,195,201],[9,0,0,64,70,83,89],[70,1,0,64,70,174,180],[9,0,0,71,77,90,96],[70,1,0,71,77,181,188],[9,0,0,78,84,97,103],[70,1,0,78,84,188,194],[9,0,2,90,91,104,110],[9,0,1,90,119,132,138],[70,1,2,90,91,195,201],[70,1,1,90,119,223,229],[9,0,0,92,98,111,117],[70,1,0,92,98,202,208],[9,0,0,99,105,118,124],[70,1,0,99,105,209,215],[9,0,0,106,112,125,131],[70,1,0,106,112,216,222],[9,0,0,120,126,139,146],[9,0,1,120,150,167,173],[70,1,0,120,126,230,236],[70,1,1,120,150,258,264],[9,0,0,127,132,146,152],[70,1,0,127,132,237,243],[9,0,0,133,139,153,159],[70,1,0,133,139,244,251],[9,0,0,140,147,160,166],[70,1,0,140,147,251,257],[9,0,0,151,154,167,173],[9,0,1,151,180,195,201],[70,1,0,151,154,258,264],[70,1,1,151,180,286,292],[9,0,0,155,161,174,180],[70,1,0,155,161,265,271],[9,0,0,162,168,181,188],[70,1,0,162,168,272,278],[9,0,0,169,174,188,194],[70,1,0,169,174,279,285],[9,0,2,181,181,195,201],[9,0,1,181,211,230,236],[70,1,2,181,181,286,292],[70,1,1,181,211,321,327],[9,0,0,182,189,202,208],[70,1,0,182,189,293,299],[9,0,0,190,196,209,215],[70,1,0,190,196,300,306],[9,0,0,197,203,216,222],[70,1,0,197,203,307,313],[9,0,0,204,210,223,229],[70,1,0,204,210,314,320],[9,0,0,212,217,230,236],[9,0,1,212,242,258,264],[70,1,0,212,217,321,327],[70,1,1,212,242,349,355],[9,0,0,218,224,237,243],[70,1,0,218,224,328,336],[9,0,0,225,231,244,251],[70,1,0,225,231,335,341],[9,0,0,232,237,251,257],[70,1,0,232,237,342,348],[9,0,2,243,244,258,264],[9,0,1,243,272,286,292],[70,1,2,243,244,349,355],[9,0,0,245,252,265,271],[70,1,0,245,252,356,363],[9,0,0,253,259,272,278],[70,1,0,253,259,363,null],[9,0,0,260,266,279,285],[9,0,2,273,273,286,292],[9,0,1,273,303,321,327],[9,0,0,274,280,293,299],[9,0,0,281,287,300,306],[9,0,0,288,294,307,313],[9,0,0,295,301,314,320],[9,0,0,304,308,321,327],[9,0,1,304,333,349,355],[9,0,0,309,315,328,336],[9,0,0,316,320,335,341],[9,0,0,321,327,342,348],[9,0,2,334,336,349,355],[9,0,0,337,343,356,363],[9,0,0,344,349,363,null]];
const META={"source":"california-iso-payments-calendar-2026.xlsx","sheet":"2026 CAISO Pmt Calendar MSTT","title":"CAISO Payments Calendar 2026","span":"January 1, 2026 - December 31, 2026","tz":"Pacific Time (PT) except as noted","generated":"2026-07-16T17:56:29","milestone_defs":{"T+9B":"Initial Statement, 9 business days after trade date. SC dispute review closes T+31B.","T+70B":"Recalculation Statement at 70 business days. SC dispute review closes T+92B.","T+11M":"Recalculation Statement ~11 months (T+234B), optional. SC dispute review closes T+256B.","T+21M":"Recalculation Statement ~21 months (T+446B), optional. SC dispute review closes T+468B.","T+24M":"Final Recalculation Statement ~24 months (T+512B), optional. No further SC review."}};
const HS=new Set(HOL);
const _TC={9:'T+9B',70:'T+70B',11:'T+11M',21:'T+21M',24:'T+24M'};
const _CC={0:'Weekly',1:'Monthly',2:'Daily'};
const _NP={'T+9B':[9,31,'T+31B'],'T+70B':[70,92,'T+92B'],'T+11M':[234,256,'T+256B'],'T+21M':[446,468,'T+468B'],'T+24M':[512,null,null]};
const _MKN={'T+9B':'Initial Statement','T+70B':'Recalc Statement','T+11M':'Recalc Statement','T+21M':'Recalc Statement','T+24M':'Recalc Statement (final)'};
const _DFULL=['Monday','Tuesday','Wednesday','Thursday','Friday','Saturday','Sunday'];
const END='2026-12-31';
function _pd(iso){const p=iso.split('-').map(Number);return new Date(p[0],p[1]-1,p[2]);}
function _iso(d){return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0');}
function _isbiz(d){const w=d.getDay();return w!==0&&w!==6&&!HS.has(_iso(d));}
function _addbiz(startIso,n){let d=_pd(startIso),c=0;while(c<n){d.setDate(d.getDate()+1);if(_isbiz(d))c++;}return _iso(d);}
function _off(o){if(o==null)return null;const d=new Date(2026,0,1);d.setDate(d.getDate()+o);return _iso(d);}
function _fmtP(a,b){const x=_pd(a),y=_pd(b);const f=z=>String(z.getMonth()+1).padStart(2,'0')+'/'+String(z.getDate()).padStart(2,'0')+'/'+z.getFullYear();return f(x)+' - '+f(y);}
function buildData(){
  const invRows=INV.map(r=>({type:_TC[r[0]],kind:r[1]?'Recalc':'Initial',cadence:_CC[r[2]],pstart:_off(r[3]),pend:_off(r[4]),publish:_off(r[5]),due:_off(r[6])}));
  const to={'T+9B':0,'T+70B':1,'T+11M':2,'T+21M':3,'T+24M':4},co={'Weekly':0,'Daily':1,'Monthly':2};
  const out=[];let d=new Date(2026,0,1);const last=new Date(2026,11,31);
  while(d<=last){
    const td=_iso(d);const ms={};
    for(const k in _NP){const a=_NP[k];let pub=_addbiz(td,a[0]);if(pub>END)pub=null;let dis=a[1]?_addbiz(td,a[1]):null;if(dis&&dis>END)dis=null;ms[k]={kind:_MKN[k],publish:pub,dispute:dis,dlabel:a[2],monthly:false,ann:null};}
    const invs=invRows.filter(r=>r.pstart<=td&&td<=r.pend).map(r=>({type:r.type,kind:r.kind,cadence:r.cadence,pstart:r.pstart,pend:r.pend,publish:r.publish,due:r.due,period:_fmtP(r.pstart,r.pend)}));
    invs.sort((a,b)=>(to[a.type]-to[b.type])||(co[a.cadence]-co[b.cadence]));
    const wd=(d.getDay()+6)%7;
    out.push({date:td,day:_DFULL[wd],dow:wd,weekend:(d.getDay()===0||d.getDay()===6),milestones:ms,invoices:invs});
    d.setDate(d.getDate()+1);
  }
  return {meta:META,holidays_2026:HOL,trade_dates:out};
}