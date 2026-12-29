"""Stress, ablation and reverse-stress tests on tests/engine.py (read-only use). Run: python tests/stress/stress.py -> results.json. Rs crore."""
import os, sys, json, time, itertools, math
import numpy as np
HERE=os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0,os.path.join(HERE,'..'))
from openpyxl import load_workbook
from engine import load, run, breakeven, minutes, LEVERS, KEYS, Q, XL
T0=time.time(); F,S,C=load(); B=S['Base']; R={}; ESOP=F['esopc']; BD27=float(run(F,B,C)['debt'][0])
STORES=(1000,1200,1300,1330); QN=Q+['After FY30']; L=LEVERS
def fl(x): return np.asarray(x,float)
def mod(**k): return {**B,**k}
def shift(p,keys,d): return {**p,**{k:p[k]+d for k in keys}}
AD,CO,WC=[['%s%d'%(a,y) for y in (27,28,29,30)] for a in ('ads','core','wc')]

# ---------- own cash roll-forward (needed for delays, gates, fixed tranches); proved equal to the engine below
def cash(p,eq_q,mx,policy='none',fixed=(0,0,0,0),FF=F,ek_year=3,extra=(0,0,0,0),rate_add=(0,0,0,0)):
    """policy: none | plan (hold debt at own FY27 close) | strict (bring debt to base FY27 close 23,528) | fixed"""
    debt,c=FF['debt'],FF['cash']; D,E,I=[],[],[]
    for n in range(4):
        fin=debt*(p['rate']+rate_add[n]); cf=eq_q[4*n:4*n+4].sum(0)+FF['esopc']-p[f'wc{27+n}']-fin-p['capex']-sum(mx[4*n:4*n+4])-p['esop']+extra[n]
        if n==0: cf=cf+p['stk']
        if n==1: cf=cf-C['build']-FF['gst']*p['gsth']
        if n==ek_year: cf=cf+FF['ekrev']*p['ekm']*p['eks']
        tgt=debt if policy=='plan' else BD27
        q=np.maximum(0,debt-cf-c+p['mincash']-tgt) if policy in('plan','strict') and n>0 else fixed[n]
        cf=cf+q; new=np.maximum(0,debt-cf-c+p['mincash']); c=c+cf+new-debt; debt=new; D.append(debt);E.append(q);I.append(fin)
    f=lambda z:np.array(np.broadcast_arrays(*z),float); return f(D),f(E),f(I)
def full(p,FF=F,on=None,mode='g',extra=(0,0,0,0)):
    n=max(np.size(v) for v in p.values())   # engine fails if only some inputs are arrays, so broadcast all
    if n>1: p={k:np.broadcast_to(v,(n,)) for k,v in p.items()}
    r=run(FF,p,C,on=on,mode=mode); mx=minutes(FF,p,mode)[2]
    _,e,_=cash(p,r['ebitda_q'],mx,'plan',FF=FF,extra=extra); _,s,_=cash(p,r['ebitda_q'],mx,'strict',FF=FF,extra=extra); d,_,_=cash(p,r['ebitda_q'],mx,'none',FF=FF,extra=extra)
    return dict(rr=r['runrate_before'],be=breakeven(r['runrate_before']),q=r['runrate_before'][11],eq=e.sum(0),eqy=e,strict=s.sum(0),debt=d,peak=d.max(0),d27=d[0],ebq=r['ebitda_q'],mx=mx)
def row(m): return dict(breakeven=QN[int(m['be'])],q4fy28=round(float(m['rr'][7])),q4fy29=round(float(m['q'])),q4fy30=round(float(m['rr'][15])),equity=round(float(m['eq'])),equity_by_year=[round(float(x)) for x in m['eqy'][1:]],equity_to_base_fy27_debt=round(float(m['strict'])),peak_debt_no_equity=round(float(m['peak'])),fy27_debt=round(float(m['d27'])))
b=full(B); R['base']=row(b)
err=0
for s in S.values():
    for pl in (0,1):
        r=run(F,s,C,plan=bool(pl)); d,e,_=cash(s,r['ebitda_q'],minutes(F,s)[2],'plan' if pl else 'none'); err=max(err,abs(d-r['debt']).max(),abs(e-r['equity']).max())
assert err<1e-6; R['own_cash_vs_engine_max_diff']=float(err)

# ---------- 1 ablation
def on(z,v=0,base=1): o=[base]*13; [o.__setitem__(i,v) for i in z]; return o
def dl(m,ref=b): return {**row(m),'d_q4fy29':round(float(m['q']-ref['q']),1),'d_equity':round(float(m['eq']-ref['eq'])),'d_breakeven_q':int(m['be']-ref['be'])}
A={'remove_one':{L[i]:dl(full(B,on=on([i]))) for i in range(13)}}
z=full(B,on=[0]*13); A['do_nothing']=row(z); A['add_one_to_nothing']={L[i]:dl(full(B,on=on([i],1,0)),z) for i in range(13)}
one={i:full(B,on=on([i])) for i in range(13)}; iq=ie=0; ib=[]; top=[]
for i,j in itertools.combinations(range(13),2):
    m=full(B,on=on([i,j])); x=lambda k:float((m[k]-one[i][k])-(one[j][k]-b[k])); iq=max(iq,abs(x('q'))); ie=max(ie,abs(x('eq'))); top.append((round(x('eq')),L[i],L[j]))
    if x('be'): ib.append((int(x('be')),L[i],L[j]))
A['pairs']=dict(max_abs_interaction_q4fy29=iq,max_abs_interaction_equity=ie,largest_equity=sorted(top,key=lambda t:-abs(t[0]))[:5],pairs_with_breakeven_interaction=len(ib),largest_breakeven=sorted(ib,key=lambda t:-abs(t[0]))[:5])
bits=((np.arange(8192)[:,None]>>np.arange(13))&1).astype(float); m=full(B,on=[bits[:,i] for i in range(13)]); sh={}
w=np.array([math.factorial(k)*math.factorial(12-k)/math.factorial(13) for k in range(13)]); size=bits.sum(1).astype(int)
for k in('q','be','eq'):
    v=np.broadcast_to(fl(m[k]),(8192,)); sh[k]={}
    for i in range(13):
        idx=np.where(bits[:,i]==0)[0]; sh[k][L[i]]=round(float((w[size[idx]]*(v[idx|(1<<i)]-v[idx])).sum()),3)
A['shapley']={'q4fy29':sh['q'],'breakeven_quarters':sh['be'],'equity':sh['eq'],'note':'q4fy29 is additive, so Shapley = remove-one = add-one; breakeven date and equity are not additive'}
MG=[3,4,5,6,7,8,9,10]; GR=[0,1]; HW=[2,11,12]
lev=run(F,B,C)['levers'][11]*4; A['bridge_q4fy29']={L[i]:round(float(lev[i]),1) for i in range(13)}
A['groups']={n:dl(full(B,on=on(g,1,0))) for n,g in {'headwinds only':HW,'headwinds + management actions':HW+MG,'headwinds + market growth':HW+GR,'management actions, no headwinds':MG,'market growth, no headwinds':GR}.items()}
ung=full(B,mode='c'); A['groups']['growth + headwinds, Minutes expansion resumed (true do-not-act case)']=dl(full(B,on=on(HW+GR+[9],1,0),mode='c')); A['groups']['full plan but Minutes ungated']=dl(ung)
a,g,h=[float(lev[k].sum()) for k in(MG,GR,HW)]
A['split']=dict(management=round(a),growth=round(g),headwinds=round(h),net_improvement=round(a+g+h),management_share_of_gross=round(a/(a+g),3),growth_share_of_gross=round(g/(a+g),3),minutes_gating_vs_ungated_q4fy29=round(float(b['q']-ung['q'])),portfolio_three=round(float(lev[[6,7,8]].sum())),portfolio_share_of_5891=round(float(lev[[6,7,8]].sum())/5891,3),portfolio_share_of_2969=round(float(lev[[6,7,8]].sum())/2969,3))
R['ablation']=A

# ---------- 2 tornado
T={}; G={'All ad growth years':AD,'All ad inputs':AD+['adf','reinv'],'All core growth years':CO,'All working capital years':WC}
for n,ks in list(G.items())+[(k,[k]) for k in KEYS]:
    t={s:dl(full(mod(**{k:S[s][k] for k in ks}))) for s in('Downside','Upside')}; t['swing_q4fy29']=round(abs(t['Upside']['d_q4fy29']-t['Downside']['d_q4fy29']),1); t['swing_equity']=abs(t['Upside']['d_equity']-t['Downside']['d_equity']); t['inputs']={s:[S[s][k] for k in ks] for s in('Downside','Base','Upside')}; T[n]=t
R['tornado']=dict(sorted(T.items(),key=lambda x:-x[1]['swing_q4fy29']))

# ---------- 3 scenarios
Y3=(28,29,30); FM={**F,'mdem':1.0}
def rec(p): return {**p,**{f'core{y}':p[f'core{y}']/2 for y in Y3},**{f'ads{y}':p[f'ads{y}']-.08 for y in Y3}}
W=dict(wc27=3556,wc28=3556,wc29=3556,wc30=3556); st5={f'ads{y}':.05 for y in Y3}; GSTX=2000/F['gst']
SC={'Ad growth stalls at 5% from FY28':(mod(**st5),F),'Ad growth 5% from FY27 too':(mod(**{k:.05 for k in AD}),F),'Ad price war: reinvest 60%':(mod(reinv=.6),F),'GST demand 2,000 paid FY28':(mod(gsth=GSTX),F),
'Minutes orders per store flat':(mod(og=0),F),'Minutes all stores at metro breakeven (1,300)':(mod(mshare=1.0),FM),'Working capital 3,556 every year':(mod(**W),F),'Ekart stake sale fails':(mod(eks=0),F),'Ekart sold at 0.5x':(mod(ekm=.5),F),'Cleartrip fix fails':(mod(clr=0),F),'Interest rate +300bp':(mod(rate=B['rate']+.03),F),'Recession FY28-30':(rec(B),F),'Seller revolt: core growth zero FY28':(mod(core28=0),F),
'Severe A: recession + ad price war + working capital 3,556':({**rec(B),**W,'reinv':.6},F),'Severe B: ads 5% from FY28 + GST 2,000 + Ekart sale fails + rate +300bp + Minutes flat':(mod(**st5,gsth=GSTX,eks=0,rate=.13,og=0),F)}
R['scenarios']={}; M={}
for n,(p,FF) in SC.items():
    M[n]=(p,FF,full(p,FF)); R['scenarios'][n]=dl(M[n][2])
# first tranche a year late: FY28 zero, FY29 catches up to the FY27 level
def late(p,x):
    d1,_,_=cash(p,x['ebq'],x['mx'],'none'); q29=0
    for _ in range(60):
        d,_,_=cash(p,x['ebq'],x['mx'],'fixed',(0,0,q29,0)); q29+=float(d[2]-d[0])
    q30=0
    for _ in range(60):
        d,_,_=cash(p,x['ebq'],x['mx'],'fixed',(0,0,q29,q30)); q30+=float(d[3]-d[0])
    return dict(fy29=round(q29),fy30=round(q30),total=round(q29+q30),debt_fy28=round(float(d[1])),extra_vs_base=round(q29+q30-float(b['eq'])))
R['first_tranche_delayed_one_year']={**late(B,b),'breakeven':QN[int(b['be'])],'q4fy29':round(float(b['q'])),'peak_debt_no_equity':round(float(b['peak']))}
i27=F['debt']*B['rate']; avg=(F['debt']+BD27)/2*B['rate']; R['interest_on_average_fy27_debt_adds']=round(avg-i27)

# ---------- 4 reverse stress
rng=lambda k:(lambda x:mod(**{k:x}))
X={'Ad growth shift FY28-30 (points)':(lambda x:shift(B,AD[1:],x/100),0,-40,40),'Ad growth shift FY27-30 (points)':(lambda x:shift(B,AD,x/100),0,-40,40),'Core growth shift FY28-30 (points)':(lambda x:shift(B,CO[1:],x/100),0,-40,40),
'Ad flow-through':(rng('adf'),B['adf'],0,1),'Ad reinvestment':(rng('reinv'),B['reinv'],0,1),'Core incremental margin':(rng('corem'),B['corem'],-.1,.3),'Commission lost to fashion':(rng('comm'),B['comm'],0,1),'Cost inflation per year':(rng('infl'),B['infl'],0,2500),'Seller services take-up':(rng('serv'),B['serv'],0,.1),'Freight productivity p.a.':(rng('frt'),B['frt'],-.1,.2),'Overhead savings':(rng('ovh'),B['ovh'],-3000,3000),
'Minutes contribution per order':(rng('cpo'),B['cpo'],0,100),'Minutes orders per store FY27':(rng('ord'),B['ord'],200,1500),'Minutes order growth per quarter':(rng('og'),B['og'],-.1,.15),'Minutes overhead':(rng('mov'),B['mov'],0,6000),'Minutes metro share':(rng('mshare'),B['mshare'],0,1),
'Interest rate':(rng('rate'),B['rate'],0,.6),'Working capital added per year FY28-30':(lambda x:shift(B,WC[1:],x),0,-3000,12000),'Capex p.a. FY27-30':(rng('capex'),B['capex'],0,9000),'Ekart multiple':(rng('ekm'),B['ekm'],0,5),'GST paid FY28 (crore)':(lambda x:mod(gsth=x/F['gst']),0,0,20000)}
def cross(x,bad,b0):
    """nearest value to base on each side where bad flips from False to True"""
    o=[]; k=int(np.argmin(abs(x-b0)))
    if bad[k]: return 'already breached at base'
    for d in(-1,1):
        j=k
        while 0<=j<len(x) and not bad[j]: j+=d
        if 0<=j<len(x): o.append(float(x[j]))
    return sorted(o,key=lambda v:abs(v-b0)) or 'not reached in range'
V={}
for n,(f,b0,lo,hi) in X.items():
    x=np.linspace(lo,hi,40001); m=full(f(x)); rr=np.broadcast_to(m['rr'].reshape(16,-1),(16,len(x))); be=breakeven(rr); eq=np.broadcast_to(m['eq'],x.shape); se=np.broadcast_to(m['strict'],x.shape)
    V[n]=dict(base=b0,range=[lo,hi],later_than_Q2FY29=cross(x,be>9,b0),past_Q4FY29=cross(x,be>11,b0),past_Q4FY30=cross(x,be>15,b0),equity_over_15000=cross(x,eq>15000,b0),equity_over_23500=cross(x,eq>23500,b0),strict_equity_over_15000=cross(x,se>15000,b0),strict_equity_over_23500=cross(x,se>23500,b0),FY29_gate_fails=cross(x,rr[7]<=-1000,b0),FY30_gate_fails=cross(x,(rr[10]<0)|(rr[11]<0),b0))
R['reverse']=V
gs=[-15,-13,-10,-8,-5,-3,0,3,5]; gm=[.3,.4,.45,.5,.6,.7]; R['grid']=dict(shift_points_FY28_30=gs,flow_through=gm,q4fy29=[],breakeven=[],equity=[])
for a_ in gm:
    ms=[full({**shift(B,AD[1:],s/100),'adf':a_}) for s in gs]; R['grid']['q4fy29'].append([round(float(x['q'])) for x in ms]); R['grid']['breakeven'].append([QN[int(x['be'])] for x in ms]); R['grid']['equity'].append([round(float(x['eq'])) for x in ms])

# ---------- Minutes simulator with free opening path (gated from quarter `gs`)
def mins(p,adds,growth,close=None,FF=F):
    """adds: stores opened per quarter index 4..15; growth: order growth per quarter 4..15; close: stores shut"""
    g_=FF; m,d=p['mshare'],g_['mdem']
    def eb(st,o,ov): return st*365/4/1e7*p['cpo']*(o*d-m*g_['bem']+g_['fixt']*g_['bem']/g_['bet']*(o*(1-d)-(1-m)*g_['bet']))-ov/4
    E,Xx,prev,o,ST=[],[],p['se26'],p['ord'],[]
    for i in range(16):
        if i<4: s=STORES[i]
        else: s=prev+adds[i]-(close[i] if close is not None else 0); o=o*(1+growth[i])
        E.append(eb((prev+s)/2,o,p['mov'])); Xx.append(np.maximum(0,s-prev)*p['sc']); ST.append(s); prev=s
    return eb(p['s26'],p['o26'],p['ov26']),E,Xx,ST
def path(p,delay=0,rate=300):
    a_=[0]*16; g_=[0]*16; c_=[0]*16
    for i in range(4,16):
        if i<4+delay: a_[i]=rate; g_[i]=p['ogc']
        elif i<8+delay: c_[i]=1330*p['close']/4; g_[i]=p['og']
        else: a_[i]=p['gate']; g_[i]=p['og']
    return mins(p,a_,g_,c_)
assert max(abs(x-y) for x,y in zip(path(B)[1],minutes(F,B)[1]))<1e-9
# ---------- 5 slippage
R['slippage']={}
for dd in(0,1,2,4):
    lv=run(F,B,C)['levers'].copy()
    for k in(3,4,5,6,7,8,10): lv[:,k]=np.concatenate([np.zeros(dd),lv[:16-dd,k]])
    for lab,rate in(('expansion 300 a quarter while waiting',300),('about 100 a quarter while waiting',100)):
        mb,me,mx,_=path(B,dd,rate); l2=lv.copy(); l2[:,9]=fl(me)-mb; eq_=F['ebitda']/4+l2.sum(1); rr=eq_*4+ESOP; ek=99 if dd>=4 else 3
        d,_,_=cash(B,eq_,mx,'none',ek_year=ek); _,e,_=cash(B,eq_,mx,'plan',ek_year=ek)
        R['slippage'][f'{dd}Q, {lab}']=dict(breakeven=QN[int(breakeven(rr))],q4fy28=round(float(rr[7])),q4fy29=round(float(rr[11])),q4fy30=round(float(rr[15])),equity=round(float(e.sum())),peak_debt_no_equity=round(float(d.max())),FY29_gate=bool(rr[7]>-1500),FY30_gate=bool(rr[10]>=0 and rr[11]>=0))

# ---------- 6 gating
def cmp(p,adds=300,until=8,gg=None,gc=None):
    """gated minus expansion: EBITDA FY28-30, setup, total, Q4 FY30 run-rate"""
    gg=p['og'] if gg is None else gg; gc=p['ogc'] if gc is None else gc
    G_=path({**p,'og':gg}); a_=[adds if 4<=i<until else 0 for i in range(16)]; X_=mins(p,a_,[gc]*16)
    e=sum(G_[1][4:])-sum(X_[1][4:]); s=sum(X_[2][4:])-sum(G_[2][4:]); return e,s,e+s,4*(G_[1][15]-X_[1][15])
r4=lambda t:dict(zip(('ebitda_gain','setup_saved','total','q4fy30_runrate_gain'),[round(float(x)) for x in t]))
Gt={'base':r4(cmp(B))}; assert abs(cmp(B)[0]-1229.1247)<.01 and abs(cmp(B)[1]-1920)<1e-6
Gt['equal_growth']={f'{x:.0%}':r4(cmp(B,gg=x,gc=x)) for x in(0,.01,.02,.03,.04,.05,.06,.08)}
Gt['gated_5pct_expansion_growth']={f'{x:.0%}':r4(cmp(B,gc=x)) for x in(0,.01,.02,.03,.04,.05)}
x=np.linspace(-.02,.12,14001); 
def flip(x,v):
    k=np.where(np.diff(np.sign(v))!=0)[0]; return [round(float(x[i]),4) for i in k]
eqg=cmp(B,gg=x,gc=x); exg=cmp(B,gc=x)
Gt['flip']={'equal growth where gating stops winning (EBITDA only, total, Q4FY30 run-rate)':[flip(x,eqg[k]) for k in(0,2,3)],'expansion growth, gated at 5% (EBITDA only, total, Q4FY30 run-rate)':[flip(x,exg[k]) for k in(0,2,3)]}
Gt['flip_by_contribution_per_order']={c_:dict(equal_growth_total=flip(x,cmp(mod(cpo=c_),gg=x,gc=x)[2]),expansion_growth_total=flip(x,cmp(mod(cpo=c_),gc=x)[2])) for c_ in(15,25,35,40)}
rg=np.random.default_rng(27); N=200000; U=lambda a_,b_:rg.uniform(a_,b_,N)
P={**B,'cpo':U(15,40),'ord':U(800,1000),'mshare':U(.4,.5),'gate':U(10,50),'close':U(.05,.10),'sc':U(1.75,2.5),'mov':U(600,2000)}; g1,g2,fr=U(0,.08),U(0,.08),U(0,1)
def pr(t): return dict(ebitda=round(float((t[0]>0).mean()),3),total=round(float((t[2]>0).mean()),3),q4fy30_runrate=round(float((t[3]>0).mean()),3),median_total=round(float(np.median(t[2]))),p5_total=round(float(np.percentile(t[2],5))),p95_total=round(float(np.percentile(t[2],95))))
Gt['share_of_space_gating_wins']={"model ranges (gated 3-8%, expansion 0.5-1.5%)":pr(cmp(P,gg=U(.03,.08),gc=U(.005,.015))),'equal growth 0-8%':pr(cmp(P,gg=g1,gc=g1)),'expansion growth is a random share (0-100%) of gated growth':pr(cmp(P,gg=g1,gc=g1*fr)),'independent 0-8% each':pr(cmp(P,gg=g1,gc=g2))}
for n_,gc_ in(('ogc 1%',.01),('growth interpolated 3.7%',B['og']-(B['og']-B['ogc'])/3),('same 5% as gated',.05)): Gt[f'vs middle path 100 a quarter, {n_}']={'FY28 only':r4(cmp(B,100,8,gc=gc_)),'FY28-FY30':r4(cmp(B,100,16,gc=gc_))}
Gt['flip_vs_middle_path_growth_total']={'FY28 only':flip(x,cmp(B,100,8,gc=x)[2]),'FY28-30':flip(x,cmp(B,100,16,gc=x)[2])}
# cohort check: mature stores grow 5% in both modes; new stores open at `s0` of the mature average, catch up over 6 quarters; share `can` of their orders taken from old stores
def cohort(s0,can,g0=.05,adds=300):
    o=B['ord']; co=[]; av=[]; tot=[]
    for i in range(4,16):
        o*=1+g0; 
        if i<8: co.append([i,adds])
        new=sum(n*o*min(1,s0+(1-s0)*(i-j)/6) for j,n in co); nst=sum(n for _,n in co); tot.append((1330*o+new*(1-can))/(1330+nst))
    gq=(tot[-1]/B['ord'])**(1/12)-1; gr=np.array([v/u-1 for u,v in zip([B['ord']]+tot[:-1],tot)]); X_=mins(B,[300 if 4<=i<8 else 0 for i in range(16)],[0]*4+list(gr)); G_=path(B)
    e=sum(G_[1][4:])-sum(X_[1][4:]); s=sum(X_[2][4:])-sum(G_[2][4:]); return dict(implied_average_growth_per_quarter=round(gq,4),ebitda_gain_from_gating=round(float(e)),total_gain=round(float(e+s)),q4fy30_runrate_gain=round(4*float(G_[1][15]-X_[1][15])))
Gt['cohort_test']={f'new store opens at {s0:.0%}, {can:.0%} cannibalised':cohort(s0,can) for s0 in(.4,.6) for can in(0,.3,.6,.9)}
Gt['cpo_effect_on_plan_q4fy29']={c_:round(float(full(mod(cpo=c_))['q'])) for c_ in(15,25,35,40)}
R['gating']=Gt

# ---------- 7 tranches
DECK=[float(v) for v in b['eqy']]; TR={}
def gates(rr):
    two=[i for i in range(1,16) if rr[i]>=0 and rr[i-1]>=0]; g29=next((i for i in range(16) if i>=4 and rr[i]>-1500),16)
    return dict(q4fy28=round(float(rr[7])),FY29_gate_on_time=bool(rr[7]>-1500),FY29_gate_first_met=QN[g29],FY30_gate_on_time=bool(rr[11]>=0 and rr[10]>=0),FY30_gate_first_met=QN[two[0]] if two else 'After FY30')
def gated(p,FF,m):
    g_=gates(m['rr']); q=[0,DECK[1],DECK[2]*g_['FY29_gate_on_time'],DECK[3]*g_['FY30_gate_on_time']]
    if not g_['FY29_gate_on_time'] and m['rr'][11]>-1500: q[3]+=DECK[2]
    d1,_,i1=cash(p,m['ebq'],m['mx'],'fixed',q,FF=FF); d2,_,i2=cash(p,m['ebq'],m['mx'],'fixed',DECK,FF=FF)
    return {**g_,'cash_released':round(sum(q)),'fy30_debt_gated':round(float(d1[3])),'fy30_debt_all_deck_tranches_paid':round(float(d2[3])),'fy30_interest_gated':round(float(i1[3])),'true_need':round(float(m['eq'])),'equity_need_by_year':[round(float(v)) for v in m['eqy'][1:]],'fy30_ebitda_before_options':round(float(m['ebq'][12:].sum()+ESOP))}
M['Base']=(B,F,b); 
for s in('Downside','Upside'): M[s]=(S[s],F,full(S[s]))
for n,(p,FF,m) in M.items(): TR[n]=gated(p,FF,m)
# stylised loop: a missed gate costs growth (ads and core) and adds to the borrowing rate in the following year
def loop(p,pts,bp):
    p=dict(p); ra=[0,0,0,0]; q=[0,DECK[1],0,0]; note=[]
    m=full(p); 
    if m['rr'][7]>-1500: q[2]=DECK[2]
    else: note.append('FY29 gate missed'); p=shift(p,['ads29','core29','ads30','core30'],-pts/100); ra[2]+=bp/1e4; ra[3]+=bp/1e4
    m=full(p)
    if m['rr'][10]>=0 and m['rr'][11]>=0: q[3]=DECK[3]
    else: note.append('FY30 gate missed'); p=shift(p,['ads30','core30'],-pts/100); ra[3]+=bp/1e4
    m=full(p); d,_,i_=cash(p,m['ebq'],m['mx'],'fixed',q,rate_add=ra); return dict(missed=note,q4fy29=round(float(m['rr'][11])),q4fy30=round(float(m['rr'][15])),breakeven=QN[int(m['be'])],fy30_debt=round(float(d[3])),fy30_interest=round(float(i_[3])))
R['tranches']=TR; R['doom_loop']={n:dict(no_feedback=loop(M[n][0],0,0),feedback_3pts_200bp=loop(M[n][0],3,200)) for n in('Base','Ad growth stalls at 5% from FY28','Ad price war: reinvest 60%','Recession FY28-30','Seller revolt: core growth zero FY28')}
R['doom_loop']['Base minus 1 point of ad growth FY28']=dict(no_feedback=loop(mod(ads28=.17),0,0),feedback_3pts_200bp=loop(mod(ads28=.17),3,200))

# ---------- 8 seller orders
ws=load_workbook(XL,data_only=True)['Seller orders']; ks=['price','cogs','com','fix','col','ship','ads','opt','succ','ret','sret','vol','del','pay','fret','sup','disc','optc']; O={c:{k:float(ws[f'{c}{r}'].value) for k,r in zip(ks,range(5,23))} for c in 'BCDEFG'}
def fk(o):
    k=1-o['ret']; s=k*o['price']; chg=k*(o['price']*(o['com']+o['col'])+o['fix']+o['ship'])+s*(o['ads']+o['opt']+o['succ']*(1-1/o['vol']))
    return chg-o['del']-s*(o['pay']+o['disc']+o['opt']*o['optc'])-o['ret']*o['fret']-o['sup'], s*(1-o['cogs'])-chg-o['ret']*o['sret']
assert max(abs(fk(O[c])[0]-ws[f'{c}29'].value) for c in O)<1e-9 and max(abs(fk(O[c])[1]-ws[f'{c}28'].value) for c in O)<1e-9
def root(c,k,lo,hi,tgt,per100=False):
    x=np.linspace(lo,hi,200001); o={**O[c],k:x}; v=fk(o)[0]*(o['vol'] if per100 else 1)-tgt; i=np.where(np.diff(np.sign(v))!=0)[0]; return round(float(x[i[0]]),4) if len(i) else 'none in range'
RN={'ret':(0,.9),'del':(0,400),'vol':(.5,3),'ship':(0,300),'price':(100,5000),'com':(0,.3),'disc':(0,.2),'ads':(0,.3)}
SO=dict(base={c:[round(float(v),2) for v in fk(O[c])] for c in O})
SO['tier2_zero_contribution_single_change']={k:dict(now=O['G'][k],needed=root('G',k,*r_,0)) for k,r_ in RN.items()}
SO['small_seller_zero_contribution_single_change']={k:dict(now=O['E'][k],needed=root('E',k,*r_,0)) for k,r_ in RN.items()}
now=fk(O['D'])[0]; SO['small_seller_proposed_equals_today_per_100_current_orders']={k:dict(now=O['E'][k],needed=root('E',k,*RN[k],float(now),True)) for k in('ret','del','vol','ship')}
SO['tier2_volume_where_total_loss_equals_today']=root('G','vol',.5,3,float(fk(O['F'])[0]),True)
SO['one_way']={c:{k:{str(v):[round(float(z_),1) for z_ in fk({**O[c],k:v})] for v in vs} for k,vs in dict(ret=rr_,**{'del':dv},vol=[1,1.05,1.12,1.25],ship=sv).items()} for c,rr_,dv,sv in(('G',[.15,.2,.25,.29,.35],[35,45,52,60],[40,50,60,75]),('E',[.08,.12,.14,.2,.25],[60,74,85,100],[60,70,80,90]))}
SO['tier2_combinations']={n:[round(float(v),1) for v in fk({**O['G'],**k})] for n,k in {'returns 15%, delivery 45, shipping fee 55':dict(ret=.15,ship=55,**{'del':45}),'returns 20%, delivery 45, shipping fee 60':dict(ret=.20,ship=60,**{'del':45}),'returns 20%, delivery 47, no Flipkart discount, shipping fee 55':dict(ret=.20,disc=0,ship=55,**{'del':47}),'basket 600':dict(price=600),'5% commission':dict(com=.05)}.items()}
R['seller_orders']=SO
R['seconds']=round(time.time()-T0,1)
def cl(o):
    if isinstance(o,dict): return {str(k):cl(v) for k,v in o.items()}
    if isinstance(o,(list,tuple)): return [cl(v) for v in o]
    if isinstance(o,np.generic): return o.item()
    return o
json.dump(cl(R),open(os.path.join(HERE,'results.json'),'w',encoding='utf-8'),indent=1); print('ok',R['seconds'],'s')
