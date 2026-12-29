"""Hostile-committee tests: do the milestones and standby line work, and does the plan fund itself after FY30? -> committee.json"""
import sys,os,json; sys.dont_write_bytecode=True
HERE=os.path.dirname(os.path.abspath(__file__)); sys.path[:0]=[HERE,os.path.join(HERE,'mc')]
import mc, numpy as np
from engine import *
HERE=os.path.dirname(os.path.abspath(__file__)); F,S,C=load(); B=S['Base']; O={}
def years(p,**k):
    r=run(F,p,C,plan=True,**k); mx=minutes(F,p)[2]; out=[]
    for i in range(4):
        e=float(r['ebitda_q'][4*i:4*i+4].sum()+F['esopc']); fin=float(r['finance'][i]); wc=p[f'wc{27+i}']; one=(C['build']+F['gst']*p['gsth']) if i==1 else 0
        ek=F['ekrev']*p['ekm']*p['eks'] if i==3 else 0; stk=p['stk'] if i==0 else 0
        out.append(dict(ebitda=e,interest=-fin,capex=-p['capex'],minutes=-float(sum(mx[4*i:4*i+4])),wc=-wc,buyback=-p['esop'],one_off=-one,sales=ek+stk,before_sales=e-fin-p['capex']-float(sum(mx[4*i:4*i+4]))-wc-p['esop']-one,equity=float(r['equity'][i]),debt=float(r['debt'][i])))
    return out,r
Y,r=years(B); O['years']=Y
for i,y in enumerate(Y): print('FY',27+i,{k:round(v) for k,v in y.items()})
x=float(r['runrate_before'][15]); ex=x-Y[3]['debt']*B['rate']-B['capex']-B['gate']*4*B['sc']-B['wc30']-B['esop']; O['exit_cash_rate']=ex; O['debt_to_ebitda_exit']=Y[3]['debt']/x
print('cash rate at Q4 FY30 exit',round(ex),'needed run-rate for zero',round(x-ex),'debt/EBITDA',round(Y[3]['debt']/x,1),'base rr',[round(float(v)) for v in r['runrate_before']])
# simulation, headline case
n=100_000; z=mc.draw(n,77,1.); f,p,g=mc.params(z,'pert',True,True); q=run(f,p,C,plan=True); rb=q['runrate_before']; eq=q['equity'].sum(0); D=q['equity']
eqb=11324.4; P80=float(np.percentile(eq,80)); print('P80',P80,'rr q',np.percentile(rb[11],[10,50,90]).round())
# gates: late FY28 money needs loss <3000 (tested on Q2 FY28); FY29 money needs loss <1500 (tested on Q4 FY28)
g1=rb[5]>-3000; g2=rb[7]>-1500; O['gate_late_fy28']=float(g1.mean()); O['gate_fy29']=float(g2.mean()); O['both']=float((g1&g2).mean())
O['need_if_both_pass']=[float(v) for v in np.percentile(eq[g1&g2],[50,80])]; O['need_if_missed']=[float(v) for v in np.percentile(eq[~(g1&g2)],[50,80])]
O['be_q4fy29_if_pass']=float((breakeven(rb)<=11)[g1&g2].mean()); O['be_q4fy29_if_missed']=float((breakeven(rb)<=11)[~(g1&g2)].mean())
# standby line: what part of the need above the base amount do the three named events explain?
def eqs(**k):
    pp={**p,**k}; return run(f,pp,C,plan=True)['equity'].sum(0)
base=dict(gsth=0*p['gsth'],ekm=np.maximum(p['ekm'],B['ekm']),eks=np.maximum(p['eks'],B['eks']),**{f'wc{y}':np.minimum(p[f'wc{y}'],B[f'wc{y}']) for y in (27,28,29,30)})
wo=eqs(**base); m=(eq>eqb); inb=m&(eq<=P80); expl=np.minimum(eq-wo,eq-eqb)
O['share_cases_above_base']=float(m.mean()); O['standby_need_mean']=float((np.minimum(eq,P80)-eqb)[m].mean()); O['share_explained_by_named_events']=float(np.clip(expl[m],0,None).sum()/(eq[m]-eqb).sum()); O['share_cases_fully_explained']=float((wo[m]<=eqb).mean()); O['band_fully_explained']=float((wo[inb]<=eqb).mean())
for k,v in (('Weaker trading',None),): pass
# what drives the rest: correlate
imp={}
for k in ('mov','adf','comm','reinv','rate','infl','capex'):
    imp[k]=float(np.mean((eq-eqs(**{k:np.full(n,B[k])}))[m]))
O['mean_extra_need_by_input']=imp
# exit cash rate distribution
pexit=rb[15]-q['debt'][3]*p['rate']-p['capex']-p['gate']*4*p['sc']-p['wc30']-p['esop']; O['p_self_funding_exit']=float((pexit>=0).mean())
# deterministic: ads weaker AND missed gate, Minutes left in FY28
def det(name,**k): 
    a=run(F,{**B,**k},C,plan=True); print(name,[round(float(v)) for v in a['runrate_before'][[5,7,9,11,15]]],'eq',round(float(a['equity'].sum())))
det('base'); det('ads5',ads28=.05,ads29=.05,ads30=.05); det('mov2000',mov=2000.); det('adf40',adf=.4)
json.dump(O,open(os.path.join(HERE,'committee.json'),'w'),indent=1); print(json.dumps({k:v for k,v in O.items() if k!='years'},indent=0))
# ---- leave Minutes in FY28 in the base case, and how the plan could fund itself
_c=os.getcwd(); os.chdir(HERE); import contextlib,io
with contextlib.redirect_stdout(io.StringIO()): import downside_response as dr
os.chdir(_c)
def leave(name,p0,steps):
    ad,ca=dr.resp(p0,steps) if steps else (np.zeros(16),np.zeros(4)); rr,dd,qq=dr.roll(p0,ad,ca,True); gate=0 if 'exit' in steps else p0['gate']*4*p0['sc']; cx=p0['capex']*(.7 if 'capex' in steps else 1)
    y=next((Q[i] for i in range(16) if all(v>=0 for v in rr[i:])),'After FY30')
    d=dict(breakeven=y,q4fy29=float(rr[11]),q4fy30=float(rr[15]),equity=float(qq),exit_cash=float(rr[15]-dd[3]*p0['rate']-cx-gate-p0['wc30']-p0['esop'])); print(name,{k:(round(v) if isinstance(v,float) else v) for k,v in d.items()}); return d
O['leave']={k:leave(k,q,s) for k,q,s in (('Our plan',B,[]),('Leave Minutes from Q3 FY28',B,['stores','exit']),('Our plan, Minutes grows 2.5% a quarter',{**B,'og':.025},[]),('Our plan, Minutes overhead 2,000',{**B,'mov':2000.},[]))}
# FY31 on, if the run-rate keeps rising at the FY30 pace (simple extension, outside the model)
s_=(x-float(r['runrate_before'][11]))/4; need=x-ex; k=int(np.ceil((need-x)/s_)); O['self_fund_quarters_after_fy30']=k; O['need_rr']=need
O['fy31_gap']=float(sum(min(0,(x+s_*i-need)/4) for i in range(1,k+1))); O['orders_q2fy29']={str(a):900*(1+a)**6 for a in (0,.025,.05)}
print(k,s_,O['fy31_gap'],O['orders_q2fy29']); json.dump(O,open(os.path.join(HERE,'committee.json'),'w'),indent=1)
