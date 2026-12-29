"""Vectorised copy of Flipkart_turnaround_model.xlsx (Rs crore). Parameters may be scalars or arrays of n draws."""
import os, numpy as np
from openpyxl import load_workbook
HERE=os.path.dirname(os.path.abspath(__file__)); XL=os.path.join(HERE,'..','Flipkart_turnaround_model.xlsx')
KEYS=['ads27','ads28','ads29','ads30','adf','reinv','core27','core28','core29','core30','corem','comm','infl','gstabs','serv','servm','frt','ovh','clr','sup','mynf','cpo','mshare','ord','og','ogc','close','gate','cont','mov','sc','s26','se26','o26','ov26','gm','cust','rate','wc27','wc28','wc29','wc30','capex','esop','stk','ekm','eks','gsth','mincash']
FACTS=['ebitda','ebitda25','ads','ads25','mkt','core','core25','freight','ekrev','clear','smkt','myn','debt','debt25','fin','cfo','cash','bem','bet','fixt','mdem','sales','setup','mktlo','share','mau','esopc','purch','cogs','gst']
LEVERS=['Advertising','Core growth','Zero-commission fashion','Seller services','Freight','Overhead','Cleartrip','super.money','Myntra','Minutes','Customer programme','Delivery GST','Cost inflation']
Q=[f'Q{q} FY{y}' for y in (27,28,29,30) for q in (1,2,3,4)]
def load():
    """-> facts, {'Downside':{},'Base':{},'Upside':{}}, customer dict (build, run, uplift). Order of keys checked against row count."""
    w=load_workbook(XL,data_only=True); A=w['Assumptions']; I=w['Case facts']; K=w['Customer']
    rows=[r for r in range(5,A.max_row+1) if A[f'D{r}'].value is not None]; assert len(rows)==len(KEYS)
    S={s:{k:float(A[f'{c}{r}'].value) for k,r in zip(KEYS,rows)} for s,c in zip(('Downside','Base','Upside'),'CDE')}
    F={k:float(I[f'B{r}'].value) for r,k in enumerate(FACTS,5)}
    C=dict(build=K['B11'].value,run=K['C11'].value,uplift=K['D11'].value)
    return F,S,C
def ramp(i,start,n): return min(1,max(0,(i-start+1)/n))
def minutes(F,p,mode='g',stores=(1000,1200,1300,1330)):
    m,d=p['mshare'],F['mdem']
    def eb(st,o,ov): return st*365/4/1e7*p['cpo']*(o*d-m*F['bem']+F['fixt']*F['bem']/F['bet']*(o*(1-d)-(1-m)*F['bet']))-ov/4
    b=eb(p['s26'],p['o26'],p['ov26']); prev,o=p['se26'],p['ord']; E,X,ST=[],[],[]; q4=stores[3]
    for i in range(16):
        y=27+i//4
        if i<4: st=stores[i]
        elif mode=='c': st=prev+(p['cont'] if y==28 else 0)
        elif y==28: st=prev-q4*p['close']/4
        else: st=prev+p['gate']
        if i>=4: o=o*(1+p['og' if mode=='g' else 'ogc'])
        E.append(eb((prev+st)/2,o,p['mov'])); X.append(np.maximum(0,st-prev)*p['sc']); ST.append(st); prev=st
    return b,E,X,ST
def run(F,p,C,on=None,mode='g',plan=False,equity=(0,0,0,0),extra_cash=(0,0,0,0),stores=(1000,1200,1300,1330)):
    """on: 13 lever multipliers (1 keep, 0 remove) for ablation. plan=True sizes FY28-30 equity to hold debt at FY27 level.
    extra_cash: added cash inflow per year (negative = shock). Returns arrays shaped (16,...) or (4,...)."""
    on=[1]*13 if on is None else on; mb,me,mx,_=minutes(F,p,mode,stores); ad=F['ads']/4; co=F['core']/4; LV=[]
    cust=F['mktlo']*F['share']*C['uplift']*p['gm']*p['cust']-C['run']
    for i in range(16):
        y=27+i//4; e=2.5/4 if i==0 else .25; ad=ad*(1+p[f'ads{y}'])**e; co=co*(1+p[f'core{y}'])**e
        l=[(ad-F['ads']/4)*p['adf']*(1-p['reinv']),(co-F['core']/4)*p['corem'],-F['mkt']/4*p['comm']*(i>=1),F['core']/4*p['serv']*p['servm']*ramp(i,5,6),
           F['freight']/4*(1-(1-p['frt'])**max(0,(i-3)/4)),p['ovh']/4*ramp(i,4,4),F['clear']/4*p['clr']*ramp(i,6,4),F['smkt']/4*p['sup']*ramp(i,4,4),F['myn']/4*p['mynf']*ramp(i,4,8),
           me[i]-mb,cust/4*ramp(i,5,6),-p['gstabs']/4*([0,0,2/3,1][i] if i<4 else 1),-p['infl']/4*(i+1)/4]
        LV.append([np.asarray(a*k,float) for a,k in zip(l,on)])
    lev=[np.broadcast_arrays(*x) for x in LV]; lev=np.array(lev); eb=F['ebitda']/4+lev.sum(1); rr=eb*4
    debt,cash=F['debt'],F['cash']; DD,EQ,FC=[],[],[]
    for n in range(4):
        fin=debt*p['rate']
        cf=eb[4*n:4*n+4].sum(0)+F['esopc']-p[f'wc{27+n}']-fin-p['capex']-sum(mx[4*n:4*n+4])-p['esop']+extra_cash[n]
        if n==0: cf=cf+p['stk']
        if n==1: cf=cf-C['build']-F['gst']*p['gsth']
        if n==3: cf=cf+F['ekrev']*p['ekm']*p['eks']
        q=np.maximum(0,-cf-(cash-p['mincash'])) if plan and n>0 else equity[n]
        cf=cf+q; new=np.maximum(0,debt-cf-cash+p['mincash']); cash=cash+cf+new-debt; debt=new
        DD.append(debt); EQ.append(q); FC.append(fin)
    f=lambda z:np.array(np.broadcast_arrays(*z),float)
    return dict(levers=lev,ebitda_q=eb,runrate_after=rr,runrate_before=rr+F['esopc'],debt=f(DD),equity=f(EQ),finance=f(FC))
def breakeven(rr):
    """index 0-15 of first quarter with run-rate >=0; 16 = after FY30"""
    h=rr>=0; return np.where(h.any(0),h.argmax(0),16)
