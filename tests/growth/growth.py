"""Growth caused by the seller proposal, FY28-FY30, and rival reactions. Rs crore. Reads the workbook and engine only.
Run: python tests/growth/growth.py -> tests/growth/results.json.  Every assumption not in the workbook is in ASSUME.

Layers, always kept apart:
  FEE   = lower mandatory charges only, no extra volume
  CORE  = FEE + extra orders + extra ad spend not already in the ad forecast        (what the fee cut itself does)
  PACK  = CORE + fewer returns + smaller Flipkart discount (with the demand it loses) (whole proposal)
Left out of both because the EBITDA path already counts them: delivery-cost savings (freight lever), optional services (services lever).
"""
import os, sys, json
import numpy as np
HERE=os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0,os.path.join(HERE,'..'))
from openpyxl import load_workbook
from engine import load, run, breakeven, XL, Q
F,S,C=load(); B=S['Base']; SEG=['Large brand','Small seller','Tier 2+ value']; N=40000; rng=np.random.default_rng(2027)
GMV26=F['mktlo']*F['share']
ASSUME={ # (low, mode, high) triangular; all judgement except where noted
 'mix':dict(mode=[.45,.35,.20],conc=30,note='GMV share by segment; not disclosed. Dirichlet, roughly +/-11 points'),
 'passthrough':(0,.35,.75),      # share of fee cut reaching shoppers; App Store 0-10%, competitive goods higher
 'elasticity':(1.2,2.5,3.9),     # Amazon tax 1.3 (3.9 big ticket); eBay item level 2
 'supply':(0,1.0,4.0),           # % extra orders from wider seller choice, at the proposal's fee cut
 'cannibal':(.2,.4,.6),          # share of treated sellers' extra orders taken from other Flipkart sellers
 'margin':(.03,.04,.05),         # contribution on extra GMV: the model's own downside/base/upside values
 'ad_new':(0,.25,.5),            # share of the sheet's extra ad spend not already in the 13-18% ad growth forecast
 'ad_flow':(.4,.5,.7),           # the model's own flow-through values
 'returns':(0,.5,1.0),           # share of the sheet's return reduction achieved
 'expansion':(.2,.35,.5),        # share of net uplift that is new market demand, so survives matching
 'undercut':(1.25,1.75,2.5)}     # depth of rival undercut relative to our cut
ADOPT=np.array([0]*4+[.05]*4+[.15,.30,.45,.60]+[.75,.90,1,1]); LAG=2   # volume follows terms by two quarters
tri=lambda t:rng.triangular(*t,N)

# ---- per-order parts from the sheet, as a share of selling price
w=load_workbook(XL,data_only=True)['Seller orders']
R=dict(price=5,comm=7,fixed=8,coll=9,ship=10,ads=11,serv=12,succ=13,ret=14,idx=16,deliv=17,pay=18,retc=19,supp=20,disc=21,servc=22)
col=lambda c:{k:float(w[f'{c}{r}'].value) for k,r in R.items()}
def contrib(o):   # no success fee: that belongs to extra sales
    d=1-o['ret']; P=o['price']
    return d*(P*(o['comm']+o['coll'])+o['fixed']+o['ship'])+d*P*(o['ads']+o['serv'])-o['deliv']-d*P*(o['pay']+o['disc']+o['serv']*o['servc'])-o['ret']*o['retc']-o['supp']
STEPS=[('fee',['comm','fixed','coll','ship']),('ads',['ads']),('services',['serv']),('returns',['ret']),('delivery',['deliv']),('discount',['disc'])]
D=[]
for a,b in (('B','C'),('D','E'),('F','G')):
    now,new=col(a),col(b); cur=dict(now); base=last=contrib(now); r={}
    for name,keys in STEPS:
        cur.update({k:new[k] for k in keys}); v=contrib(cur); r[name]=v-last; last=v
    P=now['price']; r.update(price=P,now=base,proposed=last,succ=new['succ'],dl=1-new['ret'],sheet_uplift=new['idx']-1,
      mand=(1-now['ret'])*(P*(now['comm']+now['coll'])+now['fixed']+now['ship'])/P, dcut=(now['disc']-new['disc'])); D.append(r)
assert abs(D[0]['now']-w['B40'].value)<1e-9 and abs(D[1]['proposed']-w['E40'].value)<1e-9 and abs(D[2]['proposed']-w['G40'].value)<1e-9
A=lambda k:np.array([d[k]/d['price'] for d in D])[:,None]; raw=lambda k:np.array([d[k] for d in D])[:,None]
dl0=np.array([1-col(c)['ret'] for c in 'BDF'])[:,None]

# ---- draws
def draws(kfix=None,point=False):
    a=ASSUME; m=np.array(a['mix']['mode'])
    if point: p={k:np.array([a[k][1]]) for k in a if k!='mix'}; mix=m[:,None]
    else: p={k:tri(a[k]) for k in a if k!='mix'}; mix=rng.dirichlet(m*a['mix']['conc'],N).T
    implied=(mix*raw('mand')).sum(0)*GMV26; k=F['core']/implied           # sheet charges scaled to reported FY26 fee + logistics revenue
    if not point: k=k*rng.normal(1,.1,N)
    p.update(mix=mix,k=np.minimum(k,1) if kfix is None else np.full(mix.shape[1],kfix),implied=implied); return p
def growth(y): return np.prod([1+B[f'core{t}'] for t in range(27,y+1)])   # GMV grows with the model's own core growth
def unit(p,surv=1.,loss=0.,emul=1.):
    """per rupee of segment GMV at full adoption. surv: share of net uplift left after rivals; loss: base volume lost to an undercut"""
    k=p['k']; cut=-A('fee')*k                                # points of shipped GMV
    now=A('now')+(p['margin']-(p['mix']*A('now')).sum(0))    # shift so average equals the model's contribution on extra GMV
    price=cut/dl0*p['passthrough']*p['elasticity']*emul; sup=p['supply']/100*emul*cut/cut.mean(0)
    g=price+sup; gp=g-raw('dcut')*p['elasticity']            # package loses demand from the smaller discount
    net=g*(1-p['cannibal'])*surv-loss; netp=gp*(1-p['cannibal'])*surv-loss
    ad=A('ads')*p['ad_new']*p['ad_flow']; ops=A('returns')*p['returns']+A('discount')
    ef=now-cut; ep=ef+ops; sf=raw('succ')*raw('dl')
    return dict(cut=cut,now=now,gross=g,grossp=gp,net=net,netp=netp,ad=ad,ops=ops,ef=ef,ep=ep,fee=-cut,
      core_exist=-cut+ad, core_vol=net*ef+sf*np.maximum(0,g*np.maximum(surv,0)), pack_exist=-cut+ad+ops, pack_vol=netp*ep+sf*np.maximum(0,gp*np.maximum(surv,0)))
def rs(p,x,y=30): return x*p['mix']*GMV26*growth(y)
pc=lambda x,d=0:[round(float(v),d) for v in np.percentile(x,[10,50,90])]
p=draws(); u=unit(p); OUT={'assumptions':ASSUME,'adoption_by_quarter':dict(zip(Q,ADOPT.tolist()))}

# ---- 1 decomposition and calibration
OUT['per_order_change_rs']={s:{k:round(d[k],1) for k in ('now','fee','ads','services','returns','delivery','discount','proposed')} for s,d in zip(SEG,D)}
OUT['calibration']=dict(gmv_fy26=GMV26,sheet_charges_if_applied_to_all_gmv=round(float((np.array(ASSUME['mix']['mode'])[:,None]*raw('mand')).sum()*GMV26)),reported_core_fy26=F['core'],k=pc(p['k'],2),sheet_avg_contribution=round(float((np.array(ASSUME['mix']['mode'])[:,None]*A('now')).sum()),4))

# ---- 2 segments at full rollout, FY30 volumes, no rival reaction
def seg_table(p,u):
    T={}
    for i,s in enumerate(SEG):
        need=lambda exist,m:np.where(m>0,np.maximum(0,-exist)/np.where(m>0,m,1),np.inf)
        nc,npk=need(u['core_exist'][i],u['ef'][i]),need(u['pack_exist'][i],u['ep'][i]); core=rs(p,u['core_exist']+u['core_vol'])[i]; pack=rs(p,u['pack_exist']+u['pack_vol'])[i]
        T[s]=dict(fee_cut_pts_of_delivered_sales_sheet=round(float(-A('fee')[i,0]/dl0[i,0]*100),2),fee_cost=pc(rs(p,u['fee'])[i]),sheet_uplift_pct=round(D[i]['sheet_uplift']*100),
          treated_seller_uplift_pct=pc(u['gross'][i]*100,1),platform_net_uplift_pct=pc(u['net'][i]*100,1),platform_net_uplift_package_pct=pc(u['netp'][i]*100,1),
          prob_treated_uplift_reaches_sheet=round(float((u['gross'][i]>=D[i]['sheet_uplift']).mean()),4),
          contribution_on_extra_order_pct=pc(u['ef'][i]*100,1),prob_extra_order_loses_money=round(float((u['ef'][i]<=0).mean()),3),
          net_uplift_needed_core_pct=pc(np.minimum(nc,9.99)*100,0),net_uplift_needed_package_pct=pc(np.minimum(npk,9.99)*100,0),
          core_net=pc(core),core_prob_positive=round(float((core>0).mean()),3),returns_gain=pc(rs(p,A('returns')*p['returns'])[i]),discount_gain=pc(rs(p,A('discount')*np.ones(N))[i]),package_net=pc(pack),package_prob_positive=round(float((pack>0).mean()),3))
    f=lambda x:rs(p,x).sum(0); full=dict(fee_only=f(u['fee']),no_extra_volume_core=f(u['core_exist']),no_extra_volume_package=f(u['pack_exist']),core=f(u['core_exist']+u['core_vol']),package=f(u['pack_exist']+u['pack_vol']))
    T['All segments']={k:dict(p10_50_90=pc(v),prob_positive=round(float((v>0).mean()),3)) for k,v in full.items()}; return T
OUT['segments_full_rollout_fy30_volumes']=seg_table(p,u)
q=draws(kfix=1.); OUT['stress_sheet_fees_at_full_scale']=seg_table(q,unit(q))
# deck claim: full sheet uplift, no cannibalisation, full operational gains, sheet contributions
OUT['deck_sheet_scaled_naively']=round(sum(m*GMV26*growth(30)*((1+d['sheet_uplift'])*(w[c+'29'].value)/d['price']-d['now']/d['price']) for m,d,c in zip(ASSUME['mix']['mode'],D,'CEG')))
OUT['generous_max_treated_uplift_pct']={s:round(float((-A('fee')[i,0]/dl0[i,0]*1*3.9+ASSUME['supply'][2]/100*(A('fee')[i,0]/A('fee').mean()))*100),1) for i,s in enumerate(SEG)}

# ---- 3 selective design: small and large sellers who earn it; cost only if measured returns savings arrive
def selective(p,u):   # on-time sellers qualify (assume 50%); Tier 2+ gets no fee cut
    on=np.array([1,1,0])[:,None]; return .5*on
SC={'No reaction':lambda p:(1.,0.),'Matching':lambda p:(p['expansion'],0.),'Undercutting':lambda p:(1-(1-p['expansion'])*p['undercut'],0.)}
def path(p,name,scope=None,layer='core',adopt=ADOPT):
    """quarterly Rs crore effect (16, draws). Before rivals move (first 2 rollout quarters = Q1-Q2 FY29) the full uplift holds."""
    sv,_=SC[name](p); out=[]; one,rx=unit(p),unit(p,sv); sc=1. if scope is None else scope
    for i in range(16):
        y=27+i//4; a=ADOPT[i] if adopt is ADOPT else adopt[i]; av=adopt[i-LAG] if i>=LAG else 0
        z=rx if i>=10 else one; g=p['mix']*GMV26*growth(y)/4*sc
        out.append((g*(a*z[layer+'_exist']+av*z[layer+'_vol'])).sum(0))
    return np.array(out)
def engine(adj,pot=False):
    """wrapper: adds a quarterly EBITDA change; cash through engine's own extra_cash"""
    r=run(F,B,C); ads=r['levers'][:,0]/(1-B['reinv'])*B['reinv']       # reinvestment already charged in the path, per quarter
    if pot: adj=adj+np.minimum(np.maximum(-adj,0),ads.reshape(16,-1))
    pl=run(F,B,C,plan=True,extra_cash=tuple(adj[4*n:4*n+4].sum(0) for n in range(4))); rr=r['runrate_before'].reshape(16,-1)+4*adj
    return dict(q4fy29_change=pc(4*adj[11]),q4fy29=pc(rr[11]),breakeven_p50_path=(Q+['After FY30'])[int(breakeven(np.median(rr,1)))],prob_q4fy29_positive=round(float((rr[11]>0).mean()),3),q4fy30=pc(rr[15]),equity=pc(pl['equity'].sum(0)))
r0=run(F,B,C,plan=True); OUT['base_plan']=dict(q4fy29=round(float(r0['runrate_before'][11])),breakeven=Q[int(breakeven(r0['runrate_before']))],equity=round(float(r0['equity'].sum())),reinvested_ads_q4fy29=round(float(4*run(F,B,C)['levers'][11,0]/.7*.3)))
fast=np.array([0]*4+[.05]*4+[.4,.8,1,1]+[1]*4)
E={}
for nm in SC:
    E[nm]={'core':engine(path(p,nm)),'core_funded_by_ad_pot':engine(path(p,nm),True),'package':engine(path(p,nm,layer='pack')),'selective_core':engine(path(p,nm,selective(p,u))),'full_rollout_by_Q3FY29_core':engine(path(p,nm,adopt=fast))}
E['pilot_only_5pct_core']=engine(path(p,'No reaction',adopt=np.array([0]*4+[.05]*12)))
OUT['engine']=E
OUT['annual_core_no_reaction']={f'FY{27+n}':pc(path(p,'No reaction')[4*n:4*n+4].sum(0)) for n in range(1,4)}

# ---- 4 payoff matrix, annual steady state at FY29 volumes; vs world where nobody moves
RIV={'Amazon':.275,'Meesho':.10}
def payoffs(p,emul=1.,layer='core',scope_sel=.5):
    u=unit(p,emul=emul); g=p['mix']*GMV26*growth(29); GF=GMV26*growth(29); mg=p['margin']; ex,un=p['expansion'],p['undercut']; M={}
    full_net=(u['net']*g).sum(0)                                         # extra GMV if our full cut is unanswered
    for me,sc in (('Hold',np.zeros((3,1))),('Selective',np.array([[1],[1],[0]])*scope_sel),('Across the board',np.ones((3,1)))):
        ownnet=(u['net']*g*sc).sum(0)
        for ri in ('Hold','Match','Undercut'):
            dv=(1-ex)
            if ri=='Hold' or (ri=='Match' and me=='Hold'): s,loss,rel=1.,0.,0.
            elif ri=='Match': s,loss,rel=ex,0.,1.
            else: rel=un; s,loss=1-dv*un,0.                               # net uplift turns negative when dv*un>1
            v=unit(p,s,emul=emul); ours=(g*sc*(v[layer+'_exist']+v[layer+'_vol'])).sum(0)
            if me=='Hold' and ri=='Undercut': ours=-(g*np.array([[1],[1],[0]])*scope_sel*u['net']*dv*un*u['now']).sum(0)   # rival moves first on the same orders
            M[me,ri]=[ours]
            ownG=ownnet if me!='Hold' else full_net*scope_sel; cutrate=((u['cut']*g*(sc if me!='Hold' else np.array([[1],[1],[0]])*scope_sel)).sum(0))/GF
            for sh in RIV.values():
                G=GF/.55*sh; wt=sh/.375                                  # rivals split diverted demand by size
                lost=ownnet*dv*wt if (me!='Hold') else 0
                gain=rel*(ownG*dv*wt+ownG*ex*sh/.55)
                M[me,ri].append(-lost*mg+gain*mg-rel*cutrate*G)
    return M
pm=payoffs(p); fmt=lambda M:{f'{a} / {b}':dict(Flipkart=pc(v[0]),Amazon=pc(v[1]),Meesho=pc(v[2])) for (a,b),v in M.items()}
OUT['payoff_matrix_fy29_core']=fmt(pm); OUT['payoff_matrix_fy29_package']={k:v['Flipkart'] for k,v in fmt(payoffs(p,layer='pack')).items()}
OUT['share_of_uplift_surviving']=dict(match=pc(p['expansion'],2),undercut=pc(1-(1-p['expansion'])*p['undercut'],2))
def best(M,ri): return max(('Hold','Selective','Across the board'),key=lambda a:float(np.median(M[a,ri][0])))
sens={}
for em in (1,2,3,4,5,6,8,10):
    for mgx in (.04,.06,.08):
        z=dict(p); z['margin']=np.full(N,mgx); M=payoffs(z,emul=em); sens[f'demand response x{em}, contribution {mgx:.0%}']={ri:best(M,ri) for ri in ('Hold','Match','Undercut')}
OUT['best_response_sensitivity']=sens
OUT['best_response_prob_hold_beats_across']={ri:round(float((pm['Hold',ri][0]>pm['Across the board',ri][0]).mean()),3) for ri in ('Hold','Match','Undercut')}
OUT['rival_best_reply_to_across']={n:max(('Hold','Match','Undercut'),key=lambda r:float(np.median(pm['Across the board',r][j]))) for j,n in ((1,'Amazon'),(2,'Meesho'))}

# ---- 5 trigger, point values per segment: net uplift needed = (fee cost - new ads - measured returns saving)/contribution on an extra order
c=draws(point=True); uc=unit(c); OUT['point_case']={s:dict(fee_cost_pct_gmv=round(float(uc['cut'][i,0])*100,2),ads_pct=round(float(uc['ad'][i,0])*100,3),returns_pct=round(float(A('returns')[i,0]*.5)*100,3),discount_pct=round(float(A('discount')[i,0])*100,2),contribution_extra_pct=round(float(uc['ef'][i,0])*100,2),core_net=round(float(rs(c,uc['core_exist']+uc['core_vol'])[i,0])),package_net=round(float(rs(c,uc['pack_exist']+uc['pack_vol'])[i,0]))) for i,s in enumerate(SEG)}
tot=rs(p,u['core_exist']+u['core_vol']).sum(0); OUT['drivers_rank_corr_core']={k:round(float(np.corrcoef(np.argsort(np.argsort(p[k])),np.argsort(np.argsort(tot)))[0,1]),2) for k in ('k','passthrough','elasticity','supply','cannibal','margin','ad_new')}
# coverage test: can a segment pay for its own fee cut? Uses savings measured against a control group, including delivery, which the plan already counts
real=tri(ASSUME['returns']); cov={}
for i,sg in enumerate(SEG):
    sav=(A('returns')+A('delivery'))[i]*real+u['ad'][i]; vol=u['core_vol'][i]; cost=u['cut'][i]; full_s=(A('returns')+A('delivery'))[i]+u['ad'][i]
    need=lambda sv:pc(np.where(u['ef'][i]>0,np.maximum(0,cost-sv)/np.where(u['ef'][i]>0,u['ef'][i],1)/(1-p['cannibal']),9.99)*100)
    cov[sg]=dict(coverage=pc((sav+vol)/cost,2),prob_covers=round(float((sav+vol>=cost).mean()),3),coverage_full_savings=pc((full_s+vol)/cost,2),
      treated_uplift_needed_no_savings=need(u['ad'][i]),treated_uplift_needed_at_realised_savings=need(sav),treated_uplift_needed_full_savings=need(full_s),
      rs_per_order=dict(fee_cost=pc(cost*D[i]['price'],1),savings=pc(sav*D[i]['price'],1),extra_volume=pc(vol*D[i]['price'],1)))
OUT['coverage_test']=cov
pot=[float(4*run(F,B,C)['levers'][i,0]/.7*.3) for i in (7,11,15)]
OUT['max_adoption_the_ad_pot_can_fund_pct']={y:pc(np.minimum(1,b/-rs(p,u['core_exist']+u['core_vol'],t).sum(0))*100) for y,t,b in zip(('Q4 FY28','Q4 FY29','Q4 FY30'),(28,29,30),pot)}; OUT['ad_pot']=[round(x) for x in pot]
# mix sensitivity
OUT['mix_sensitivity_core_and_package']={}
for m in ([.55,.30,.15],[.35,.40,.25],[.40,.30,.30]):
    ASSUME['mix']['mode']=m; z=draws(); v=unit(z); OUT['mix_sensitivity_core_and_package'][str(m)]=[pc(rs(z,v[a+'_exist']+v[a+'_vol']).sum(0)) for a in ('core','pack')]
ASSUME['mix']['mode']=[.45,.35,.20]
# checks
assert abs(engine(np.zeros((16,1)))['q4fy29'][1]-1105)<1 and all(abs(sum(d[k] for k,_ in STEPS)+d['now']-d['proposed'])<1e-9 for d in D)
json.dump(OUT,open(os.path.join(HERE,'results.json'),'w'),indent=1,default=float); print(json.dumps({k:v for k,v in OUT.items() if k!='assumptions'},indent=0,default=float))
