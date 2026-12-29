"""Reconciliations quoted in the deck, and a quantified response if the downside happens."""
import json, numpy as np
from engine import *
F,S,C=load(); B=S['Base']; D=S['Downside']; O={}
b=run(F,B,C); p=run(F,B,C,plan=True); L=dict(zip(LEVERS,b['levers'][11]*4))
sub=sum(L[k] for k in ('Cleartrip','super.money','Myntra')); core=sum(L[k] for k in ('Advertising','Core growth','Zero-commission fashion','Seller services'))
six=core+L['Freight']+sub+L['Minutes']; other=L['Overhead']+L['Customer programme']; head=L['Delivery GST']+L['Cost inflation']
O['portfolio']=dict(core=core,ekart=L['Freight'],three=sub,minutes=L['Minutes'],six=six,other=other,headwinds=head,total=six+other+head,check=float(b['runrate_before'][11]-(F['ebitda']+F['esopc'])))
eq=p['equity'].sum(); intr=float((b['finance']-p['finance']).sum()); O['equity']=dict(no_equity=float(b['debt'][3]),equity=float(eq),interest_saved=intr,plan=float(p['debt'][3]),check=float(b['debt'][3]-eq-intr-p['debt'][3]))
g=minutes(F,B,'g'); c=minutes(F,B,'c'); O['minutes']=dict(opened_c=1200,opened_g=float(sum(np.maximum(0,np.diff([1330]+list(g[3][4:]))))),setup=B['sc'],saved=float(sum(c[2][4:])-sum(g[2][4:])),stores_g=float(g[3][15]),stores_c=float(c[3][15]),orders_g=float(B['ord']*(1+B['og'])**12),orders_c=float(B['ord']*(1+B['ogc'])**12),ebitda=float(sum(g[1][4:])-sum(c[1][4:])),mix=B['mshare']*F['bem']+(1-B['mshare'])*F['bet'])
O['minutes']['daily_orders_g']=O['minutes']['stores_g']*O['minutes']['orders_g']/1e5; O['minutes']['daily_orders_c']=O['minutes']['stores_c']*O['minutes']['orders_c']/1e5
# bridge workings
ar=F['ads']/4; cr=F['core']/4
for i in range(12):
    y=27+i//4; e=2.5/4 if i==0 else .25; ar*=(1+B[f'ads{y}'])**e; cr*=(1+B[f'core{y}'])**e
O['bridge']=dict(ads_rr=ar*4,core_rr=cr*4,levers={k:float(v) for k,v in L.items()})
def stores_part(q,R):
    k=q['cpo']; be=q['mshare']*F['bem']+F['fixt']*F['bem']/F['bet']*(1-q['mshare'])*F['bet']; st=minutes(F,q)[3]; v=.15*q['mov']/4*R
    for i in range(6,16): v[i]-=.15*st[7]*k*(q['ord']*(1+q['og'])**(i-3)*.7*(F['mdem']+F['fixt']*F['bem']/F['bet']*(1-F['mdem']))-be)*365/4/1e7*R[i]
    return v
# ---- downside response: actions triggered at the end of Q2 FY28, effective from Q3 FY28 (index 6)
def resp(p0,steps):
    q=dict(p0); r=run(F,q,C); add=np.zeros(16); cash=np.zeros(4); note={}
    R=np.array([min(1,max(0,(i-5)/4)) for i in range(16)])
    if 'cleartrip' in steps: add+=F['clear']/4*np.maximum(0,.9*R-D['clr']*np.array([ramp(i,6,4) for i in range(16)]))
    if 'capex' in steps: cash+=np.array([0,.15,.3,.3])*q['capex']
    if 'reinvest' in steps: add+=np.array([r['levers'][i][0]/(1-q['reinv'])*(q['reinv']-.3)*R[i] for i in range(16)])
    if 'overhead' in steps: add+=(400-q['ovh'])/4*R
    if 'stores' in steps:   # stop FY29-30 openings, close a further 15% of stores, scale overhead with stores
        _,_,mx,st=minutes(F,q); cash+=np.array([sum(mx[4*n:4*n+4]) if n>=2 else 0 for n in range(4)]); add+=.15*q['mov']/4*R
        k=q['cpo']; be=q['mshare']*F['bem']+F['fixt']*F['bem']/F['bet']*(1-q['mshare'])*F['bet']; o=q['ord']
        for i in range(6,16):
            o=q['ord']*(1+q['og'])**(i-3); m=k*(o*.7*(F['mdem']+F['fixt']*F['bem']/F['bet']*(1-F['mdem']))-be)*365/4/1e7   # closed stores run at 70% of average orders
            add[i]-=.15*st[7]*m*R[i]
    if 'exit' in steps:     # replaces the store step: hand over or close Minutes over 4 quarters from Q3 FY28; wind-down 0.5 crore a store
        _,me,mx,st=minutes(F,q); add=add-stores_part(q,R); add+=np.array([-me[i]*R[i] for i in range(16)]); cash+=np.array([0,-.5*.5*st[7],-.5*.5*st[7],0])
    if 'buyback' in steps: cash+=np.array([0,0,1,1])*q['esop']*.5
    return add,cash
def roll(p0,add,cash,plan):
    """engine cash logic with an EBITDA add-on"""
    r=run(F,p0,C); eb=r['ebitda_q']+add; mx=minutes(F,p0)[2]; d,c_=F['debt'],F['cash']; Dd,Q=[],[]
    for n in range(4):
        cf=eb[4*n:4*n+4].sum()+F['esopc']-p0[f'wc{27+n}']-d*p0['rate']-p0['capex']-sum(mx[4*n:4*n+4])-p0['esop']+cash[n]+(p0['stk'] if n==0 else 0)-(C['build']+F['gst']*p0['gsth'] if n==1 else 0)+(F['ekrev']*p0['ekm']*p0['eks'] if n==3 else 0)
        q=max(0,-cf-(c_-p0['mincash'])) if plan and n>0 else 0; cf+=q; nd=max(0,d-cf-c_+p0['mincash']); c_+=cf+nd-d; d=nd; Dd.append(d); Q.append(q)
    return eb*4+F['esopc'],Dd,sum(Q)
z=np.zeros(16),np.zeros(4); x=roll(D,*z,False); assert abs(x[1][3]-run(F,D,C)['debt'][3])<1e-6
O['downside']={}; st=[]
for a in (None,'stores','cleartrip','reinvest','overhead','capex','buyback','exit'):
    if a: st.append(a)
    ad,ca=resp(D,st); rr,dd,_=roll(D,ad,ca,False); _,_,q=roll(D,ad,ca,True); O['downside']['+'+a if a else 'none']=dict(rr29=float(rr[11]),rr30=float(rr[15]),debt30=dd[3],equity=q)
json.dump(O,open('downside.json','w'),indent=1); [print(k,{a:round(b) for a,b in v.items()}) for k,v in O['downside'].items()]
