"""Checks prompted by an outside review: self-funding date, Minutes exit bar, market share, value of a kept shopper. -> review.json"""
import sys,os,json,contextlib,io; sys.dont_write_bytecode=True
HERE=os.path.dirname(os.path.abspath(__file__)); sys.path[:0]=[HERE,os.path.join(HERE,'mc')]
import mc, numpy as np
from engine import *
F,S,C=load(); B=S['Base']; O={}
_c=os.getcwd(); os.chdir(HERE)
with contextlib.redirect_stdout(io.StringIO()): import downside_response as dr
os.chdir(_c)
QQ=[f'Q{q} FY{y}' for y in (31,32,33,34) for q in (1,2,3,4)]
# 1. Self-funding: run-rate must cover interest, capex, Minutes setup, working capital and buybacks. After FY30 it keeps the FY30 pace.
def selff(steps,rate=None,repay=0):
    p=dict(B); ad,ca=dr.resp(p,steps) if steps else (np.zeros(16),np.zeros(4)); rr,dd,q=dr.roll(p,ad,ca,True); r_=rate or p['rate']
    fixed=p['capex']+(0 if 'exit' in steps else p['gate']*4*p['sc'])+p['wc30']+p['esop']
    need=(float(dd[3])-repay)*r_+fixed; x=float(rr[15]); s=(x-float(rr[11]))/4; k=int(np.ceil((need-x)/s)); return dict(debt=float(dd[3]),need=need,have=x,gap=need-x,step=s,quarter=QQ[k-1])
ek=F['ekrev']*B['ekm']*.2
O['self']={'plan':selff([]),'loans at 8.5%':selff([],.085),'sell 20% of Ekart, repay debt':selff([],None,ek),'leave Minutes':selff(['stores','exit']),'leave Minutes + 8.5%':selff(['stores','exit'],.085),'all three':selff(['stores','exit'],.085,ek),'ekart + 8.5%':selff([],.085,ek)}
# 2. Minutes: orders, yearly loss by quarter, and when the whole network covers its central costs on each growth path
def path(og):
    st=1330.; od=900.; out=[]
    for i in range(1,29):
        od*=1+og; st+=-26.6 if i<=4 else 30; need=1025+B['mov']*1e7/365/(st*W_)
        out.append((i,st,od,need))
    return out
# contribution per order from the workbook: need 2011.6 at 1343.6 stores and 1,200 overhead
W_=B['mov']*1e7/365/(1343.6*(2011.6-1025)); O['contrib']=W_
QA=[f'Q{q} FY{y}' for y in range(28,35) for q in (1,2,3,4)]
for og in (.025,.035,.045,.05,.06,.08):
    P=path(og); k=next((QA[i-1] for i,s,o,nn in P if o>=nn),'after FY34'); O.setdefault('net_be',{})[str(og)]=dict(q2fy29=P[5][2],network_breakeven=k,need_then=next((nn for i,s,o,nn in P if o>=nn),None))
n=100_000; z=mc.draw(n,77,1.); f,p,g=mc.params(z,'pert',True,True); od=p['ord']*(1+p['og'])**6
O['chance']={str(t):float((od>=t).mean()) for t in (1025,1100,1150,1200)}
# 3. Market share
mk=(566500+575300)/2; mk30=(1481700+1568900)/2; qc30=(566500+610100)/2; qc=mk*.165; g_all=(mk30/mk)**.2-1; oth=mk-qc; oth30=mk30-qc30; g_o=(oth30/oth)**.2-1
fk=mk*.55; grow=1.15*1.13*1.12*1.11; m29=mk*(1+g_all)**4; o29=oth*(1+g_o)**4
mnF=400*600*517.5*365/1e7; mn30=np.mean([1373.6*1396.2,1403.6*1466,1433.6*1539.3,1463.6*1616.3])*517.5*365/1e7
O['share']=dict(g_all=g_all,g_other=g_o,quick25=qc,minutes_fy26=mnF,minutes_fy30=float(mn30),other_share_now=(fk-mnF)/oth,other_share_fy30=(fk-mnF)*grow/o29,all_now=.55,all_fy30=float(((fk-mnF)*grow+mn30)/m29))
# 4. One point more shoppers kept
gm=fk; u=22e7; O['keep']=dict(gmv_per_user=gm*1e7/u,point_users=.01*u,point_gmv=gm*.01,point_contrib=gm*.01*B.get('cgm',.04),plan_gmv=gm*.0119,plan_orders_1200=gm*.0119*1e7/1200)
# 5. FY31 cash gap if the run-rate keeps the FY30 pace; all else (debt, investment, buybacks) as in FY30
P0=O['self']['plan']; qs=[P0['have']+P0['step']*i for i in range(1,6)]; gaps=[(v-P0['need'])/4 for v in qs]
O['fy31']=dict(quarters=gaps,ebitda=sum(qs[:4])/4,need=P0['need'],gap=-sum(gaps[:4]),gap_at_half_pace=-sum((P0['have']+P0['step']/2*i-P0['need'])/4 for i in range(1,5)),gap_flat=P0['need']-P0['have'])
# 6. Hand Minutes over after the Q2 FY29 test: four quarters from Q3 FY29, 0.5 crore a store to wind down, no sale price, openings stop
def late(og,hand):
    p=dict(B,og=og); ad,ca=np.zeros(16),np.zeros(4)
    if hand:
        _,me,mx,st=minutes(F,p); R=np.array([min(1,max(0,(i-9)/4)) for i in range(16)]); ad=np.array([-me[i]*R[i] for i in range(16)]); ca=np.array([0,0,sum(mx[10:12])-.25*st[9],sum(mx[12:16])-.25*st[9]])
    rr,dd,q=dr.roll(p,ad,ca,True); return dict(breakeven=next((Q[i] for i in range(16) if all(v>=0 for v in rr[i:])),'After FY30'),q4fy29=float(rr[11]),q4fy30=float(rr[15]),equity=float(q))
O['late']={f'{og} {"hand over" if h else "keep"}':late(og,h) for og in (0,.025,.04,.05) for h in (False,True)}
# 7. What chasing stores buys: 100 openings a month through FY28, against our pause; and share with no Minutes
r_=run(F,B,C,mode='c',plan=True); g_=minutes(F,B,'g'); c_=minutes(F,B,'c')
def gmv(m,og): return float(np.mean([(m[3][i-1]+m[3][i])/2*B['ord']*(1+og)**(i-3) for i in range(12,16)])*517.5*365/1e7)
gg,cc=gmv(g_,B['og']),gmv(c_,B['ogc']); base=(fk-mnF)*grow
O['chase']=dict(gmv_plan=gg,gmv_chase=cc,share_plan=(base+gg)/m29,share_chase=(base+cc)/m29,share_none=base/m29,breakeven=next((Q[i] for i in range(16) if all(v>=0 for v in r_['runrate_before'][i:])),'After FY30'),q4fy29=float(r_['runrate_before'][11]),equity=float(r_['equity'].sum()))
# what holding 55% would take from Minutes alone
O['chase']['gmv_for_55']=.55*m29-base; O['chase']['times_plan']=O['chase']['gmv_for_55']/gg
O['size']=dict(sales_fy26=fk,sales_fy30=base+gg)
json.dump(O,open(os.path.join(HERE,'review.json'),'w'),indent=1); print(json.dumps(O,indent=0))
