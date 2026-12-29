"""Monte Carlo, copula, Sobol and convergence tests on tests/engine.py. Rerun: python tests/mc/mc.py  -> results.json
Case A  PERT, Downside/Upside = absolute min/max, independent          (A_tri: triangular)
Case B  PERT, Downside/Upside = P10/P90, independent                   (B_tri: triangular)
Case C  B + uncertainty on 'fixed' estimates (stock option cost, FY26 Minutes base, broker breakevens, GST amount), independent
Case D  C + Gaussian copula  = HEADLINE CASE
"""
import os,sys,json,time; sys.dont_write_bytecode=True; os.environ.setdefault('OMP_NUM_THREADS','1')
HERE=os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0,os.path.join(HERE,'..'))
import numpy as np
from concurrent.futures import ProcessPoolExecutor
from scipy.stats import beta,qmc,rankdata
from scipy.special import ndtr,ndtri
from scipy.optimize import brentq,fsolve
from engine import *
HERE=os.path.dirname(os.path.abspath(__file__))  # engine's star import overwrites HERE
SEED=20270101; N=200_000; CH=20_000; WORK=5; GSTP=.25
F0,S,C=load(); B=S['Base']; EQ0=float(run(F0,B,C,plan=True)['equity'].sum()); D27=float(run(F0,B,C)['debt'][0]); CLAIM=round(EQ0,-2)
VAR=[k for k in KEYS if k!='gsth' and S['Downside'][k]!=S['Upside'][k]]
# ranges set by this analysis (not in the workbook) for figures the workbook holds fixed; read as P10/mode/P90
EXTRA={'esopg':(-.10,0,.12),'s26':(350,400,450),'se26':(680,750,820),'o26':(520,600,680),'esop':(235,300,400),
       'bem':(1200,1300,1400),'bet':(740,800,860),'fixt':(.55,.6,.65),'mdem':(.60,.625,.65),'share':(.50,.55,.60)}
FK=('bem','bet','fixt','mdem','share'); NAMES=VAR+list(EXTRA)+['gsth','gstamt']; IX={k:i for i,k in enumerate(NAMES)}; D=len(NAMES)
CLIP01=['adf','reinv','comm','serv','servm','frt','clr','mynf','sup','mshare','close','gm','eks','corem','fixt','mdem','share']
CLIP0=['infl','gstabs','ovh','cpo','ord','gate','mov','sc','ov26','cust','rate','capex','stk','ekm','s26','se26','o26','esop','bem','bet']
Z=np.linspace(-6,6,6001)
def pts(k):
    if k in EXTRA: return EXTRA[k]
    a=[S[s][k] for s in ('Downside','Base','Upside')]; return min(a),a[1],max(a)
def good(k):
    """+1 if a higher value is the Upside direction"""
    if k in ('gsth','gstamt','esopg','esop','bem','bet','s26','se26','fixt','mdem','share'): return -1
    if k=='o26': return 1
    return 1 if S['Upside'][k]>S['Downside'][k] else -1
def ppf(kind,a,m,b,u):
    if kind=='pert': return a+(b-a)*beta.ppf(u,1+4*(m-a)/(b-a),1+4*(b-m)/(b-a))
    c=(m-a)/(b-a); return np.where(u<c,a+np.sqrt(u*(b-a)*(m-a)),b-np.sqrt((1-u)*(b-a)*(b-m)))
def bounds(kind,l,m,h):
    """end points so that P10=l, P90=h, mode=m"""
    w=h-l; c=(m-l)/w
    g=lambda x:[float(ppf(kind,-abs(x[0]),c,1+abs(x[1]),.1)),float(ppf(kind,-abs(x[0]),c,1+abs(x[1]),.9))-1]
    x,_,ok,_=fsolve(g,[.4,.4],full_output=True); assert ok==1 and max(map(abs,g(x)))<1e-6,(l,m,h); return l-abs(x[0])*w,h+abs(x[1])*w
TAB={}
def table(kind,p1090):
    if (kind,p1090) in TAB: return TAB[kind,p1090]
    T,E={},{}
    for k in NAMES[:-2]:
        l,m,h=pts(k); a,b=bounds(kind,l,m,h) if (p1090 or k in EXTRA) else (l,h)
        v=ppf(kind,a,m,b,ndtr(Z)); lo,hi=(0,1) if k in CLIP01 else (0,np.inf) if k in CLIP0 else (-np.inf,np.inf)
        T[k]=np.clip(v,lo,hi); E[k]=(a,b,float(np.interp(0,Z,((v<lo)|(v>hi)).astype(float))),float(ndtr(Z[v<lo].max()) if (v<lo).any() else 0)+float(1-ndtr(Z[v>hi].min()) if (v>hi).any() else 0))
    TAB[kind,p1090]=(T,E); return T,E
def params(z,kind,p1090,extra,gstp=GSTP):
    T,_=table(kind,p1090); p=dict(B); f=dict(F0); g=0.
    for k in VAR: p[k]=np.interp(z[:,IX[k]],Z,T[k])
    paid=z[:,IX['gsth']]>ndtri(1-gstp) if gstp>0 else np.zeros(len(z),bool)
    p['gsth']=paid*((1500+500*ndtr(z[:,IX['gstamt']]))/F0['gst'] if extra else 1.)
    if extra:
        for k in EXTRA:
            v=np.interp(z[:,IX[k]],Z,T[k])
            if k=='esopg': g=v
            elif k in FK: f[k]=v
            else: p[k]=v
    return f,p,g
def cash(f,p,eb,mode):
    """annual cash flow before finance cost and equity, then debt paths. mode: 'none', 'own' (hold at the draw's own FY27 debt), 'fix' (hold at the deck's 23,528)"""
    mx=minutes(f,p)[2]; debt,c=F0['debt'],F0['cash']; DD,EQ=[],[]
    for n in range(4):
        cf=eb[4*n:4*n+4].sum(0)+f['esopc']-p[f'wc{27+n}']-p['capex']-sum(mx[4*n:4*n+4])-p['esop']-debt*p['rate']
        cf=cf+(p['stk'] if n==0 else -C['build']-f['gst']*p['gsth'] if n==1 else f['ekrev']*p['ekm']*p['eks'] if n==3 else 0)
        raw=debt-cf-c+p['mincash']; cap=np.inf if (n==0 or mode=='none') else DD[0] if mode=='own' else D27
        q=np.maximum(0,raw-cap); raw=raw-q; new=np.maximum(0,raw); c=p['mincash']+new-raw; debt=new; DD.append(new); EQ.append(q)
    z=lambda l:np.array(np.broadcast_arrays(*l),float)
    return z(DD),z(EQ)
def model(z,kind='pert',p1090=True,extra=True,gstp=GSTP,full=True):
    f,p,g=params(z,kind,p1090,extra,gstp); r=run(f,p,C,plan=True); rb=r['runrate_before']; eq=r['equity'].sum(0)
    if not full: return dict(rb=rb,rr=rb[11],eq=eq)
    yr=np.array([1+i//4 for i in range(16)])[:,None]; ra=rb-F0['esopc']*(1+g)**yr
    dn,_=cash(f,p,r['ebitda_q'],'none'); _,eo=cash(f,p,r['ebitda_q'],'own'); _,ef=cash(f,p,r['ebitda_q'],'fix')
    return dict(rb=rb,ra=ra,rr=rb[11],eq=eq,eq_own=eo.sum(0),eq_fix=ef.sum(0),debt27=dn[0],peak=dn.max(0),debt30=dn[3])
# ---------- correlation, written in 'good direction' (+ = both turn out well together) ----------
ADL=.4   # ad growth, ad margin and ad reinvestment turn out well or badly together (a price war hurts all three)
def corr(scale=1.):
    scale,adl=scale if isinstance(scale,tuple) else (scale,ADL); R=np.eye(D); 
    def s(a,b,r):
        i,j=IX[a],IX[b]; R[i,j]=R[j,i]=max(R[i,j],r) if r>0 else r
    A=[f'ads{y}' for y in (27,28,29,30)]; K=[f'core{y}' for y in (27,28,29,30)]; W=[f'wc{y}' for y in (27,28,29,30)]
    for i in range(4):
        for j in range(4):
            d=abs(i-j)
            if d: s(A[i],A[j],.7**d); s(K[i],K[j],.7**d); s(W[i],W[j],.5**d)
            s(A[i],K[j],.5*.7**d)
    if adl:
        for a in A: s(a,'adf',adl); s(a,'reinv',adl)
        s('adf','reinv',adl)
    EX=['serv','frt','ovh','clr','sup','mynf','cust','cpo','og','infl']          # common execution factor
    for i,a in enumerate(EX):
        for b in EX[i+1:]: s(a,b,.25)
    s('ord','cpo',.3); s('ord','og',.3); s('cpo','og',.3); s('mov','ord',.2)      # Minutes
    for k in A+K+EX+['ord']: s('rate',k,.25)                                      # weak results -> dearer debt
    for k in W: s(k,'ovh',.15); s(k,'infl',.15)
    s('ov26','mov',-.7); s('o26','ord',.6)                                         # same unit, consecutive years
    i,j=IX['s26'],IX['se26']; R[i,j]=R[j,i]=.6
    R=np.eye(D)+scale*(R-np.eye(D)); w,v=np.linalg.eigh(R); lo=w.min(); raw=R.copy()
    if lo<1e-8: R=(v*np.maximum(w,1e-6))@v.T; d=np.sqrt(np.diag(R)); R=R/d/d[:,None]
    return R,raw,float(lo)
SG=np.array([good(k) for k in NAMES])
def draw(n,seed,scale=0.):
    z=np.random.default_rng(seed).standard_normal((n,D))
    if scale: z=z@np.linalg.cholesky(corr(scale)[0]).T
    return z*SG
def chunk(a):
    seed,n,scale,kw=a; return {k:v.astype(np.float64) for k,v in model(draw(n,seed,scale),**kw).items()}
def sim(ex,n,seed,scale=0.,**kw):
    ss=np.random.SeedSequence(seed).spawn(-(-n//CH)); sz=[min(CH,n-i*CH) for i in range(len(ss))]
    o=list(ex.map(chunk,[(s,m,scale,kw) for s,m in zip(ss,sz)])); return {k:np.concatenate([x[k] for x in o],-1) for k in o[0]}
CK={'Q4 FY28':7,'Q2 FY29':9,'Q4 FY29':11,'Q4 FY30':15}
q3=lambda x:[float(v) for v in np.percentile(x,[10,50,90])]
def held(rr):
    h=rr>=0; b=breakeven(rr); later=np.arange(16)[:,None]>=b; return float((h|~later).all(0)[b<16].mean()) if (b<16).any() else None
def report(o):
    n=o['rr'].size; bb,ba=breakeven(o['rb']),breakeven(o['ra']); e=o['eq']
    d=dict(n=n,p_before={k:float((bb<=i).mean()) for k,i in CK.items()},p_after={k:float((ba<=i).mean()) for k,i in CK.items()},
     rr=q3(o['rr']),rr_mean=float(o['rr'].mean()),rr_sd=float(o['rr'].std()),rr_p5_p95=[float(v) for v in np.percentile(o['rr'],[5,95])],
     rr_worst5_mean=float(np.sort(o['rr'])[:n//20].mean()),rr_after=q3(o['ra'][11]),p_rr_at_least_base=float((o['rr']>=BASE_RR).mean()),
     equity=q3(e),equity_mean=float(e.mean()),equity_sd=float(e.std()),equity_worst5_mean=float(np.sort(e)[-n//20:].mean()),
     p_11100_enough=float((e<=CLAIM).mean()),p_11132_enough=float((e<=EQ0).mean()),equity_p80=float(np.percentile(e,80)),equity_p95=float(np.percentile(e,95)),
     equity_hold_ceiling_only=dict(p10_50_90=q3(o['eq_own']),p80=float(np.percentile(o['eq_own'],80)),p_11100=float((o['eq_own']<=CLAIM).mean())),
     equity_hold_at_23528=dict(p10_50_90=q3(o['eq_fix']),p80=float(np.percentile(o['eq_fix'],80)),p_11100=float((o['eq_fix']<=CLAIM).mean())),
     peak_debt=q3(o['peak']),debt27=q3(o['debt27']),p_debt27_le_23528=float((o['debt27']<=D27).mean()),
     held_before=held(o['rb']),held_after=held(o['ra']),cum_before=[float((bb<=i).mean()) for i in range(16)],cum_after=[float((ba<=i).mean()) for i in range(16)],
     fan_before=[q3(x) for x in o['rb']],fan_after=[q3(x) for x in o['ra']])
    return d
BASE_RR=float(run(F0,B,C)['runrate_before'][11])
def brief(o): e=o['eq']; return [float((breakeven(o['rb'])<=9).mean()),float((breakeven(o['rb'])<=11).mean()),*q3(o['rr']),float((e<=CLAIM).mean()),float(np.percentile(e,50)),float(np.percentile(e,80))]
BN=['P before Q2 FY29','P before Q4 FY29','rr P10','rr P50','rr P90','P 11100 enough','equity P50','equity P80']
# ---------- Sobol ----------
def est(fA,fB,fAB):
    """rows' contributions -> first order (Saltelli 2010), total (Jansen 1999), first order (Jansen) as cross-check"""
    m=.5*(fA.mean()+fB.mean()); fA,fB,fAB=fA-m,fB-m,fAB-m
    return fB*(fAB-fA),.5*(fA-fAB)**2,.5*(fB-fAB)**2,.5*(fA**2+fB**2)
def sobol(fA,fB,fABs,boot=300,seed=1):
    n=len(fA); W=np.random.default_rng(seed).multinomial(n,np.ones(n)/n,size=boot)/n; R=[]
    for g in fABs:
        a,t,j,v=est(fA,fB,g); V=v.mean(); bv=W@v; bs=(W@a)/bv; bt=(W@t)/bv
        R.append(dict(S1=float(a.mean()/V),S1_ci=[float(x) for x in np.percentile(bs,[2.5,97.5])],ST=float(t.mean()/V),ST_ci=[float(x) for x in np.percentile(bt,[2.5,97.5])],S1_jansen=float(1-j.mean()/V)))
    return R
def ishigami(n=2**14):
    u=qmc.Sobol(6,seed=3).random(n)*2*np.pi-np.pi; f=lambda x:np.sin(x[:,0])+7*np.sin(x[:,1])**2+.1*x[:,2]**4*np.sin(x[:,0]); a,b=u[:,:3],u[:,3:]; L=[]
    for i in range(3): x=a.copy(); x[:,i]=b[:,i]; L.append(f(x))
    r=sobol(f(a),f(b),L,50); return dict(S1=[x['S1'] for x in r],ST=[x['ST'] for x in r],exact_S1=[.3139,.4424,0],exact_ST=[.5576,.4424,.2437])
GR={'Ad growth, 4 years':[f'ads{y}' for y in (27,28,29,30)],'Core growth, 4 years':[f'core{y}' for y in (27,28,29,30)],'Working capital, 4 years':[f'wc{y}' for y in (27,28,29,30)],
 'Minutes, all inputs':['cpo','mshare','ord','og','close','gate','mov','sc','s26','se26','o26','ov26','bem','bet','fixt','mdem'],'Ads, all inputs':['ads27','ads28','ads29','ads30','adf','reinv'],
 'Portfolio, freight, overhead, services':['clr','sup','mynf','frt','ovh','serv','servm'],'GST exposure':['gsth','gstamt']}
def sob_eval(a):
    m,idx=a; u=qmc.Sobol(2*D,seed=SEED+5).random_base2(m); u=np.clip(u,1e-9,1-1e-9); zA,zB=ndtri(u[:,:D]),ndtri(u[:,D:]); out=[]
    for ii in idx:
        if ii=='B': x=zB
        else: x=zA.copy(); x[:,ii]=zB[:,ii]
        o=model(x,full=False); out.append((o['rr'],o['eq']))
    return out
def main():
    global CLAIM
    t0=time.time(); R=dict(seed=SEED,draws=N,gst_probability=GSTP,base=dict(rr_q4fy29=BASE_RR,equity=EQ0,debt27=D27,peak_debt=float(run(F0,B,C)['debt'].max())))
    # reproducibility checks
    zz=np.zeros((3,D)); mp={k:np.full(3,pts(k)[1]) for k in VAR}; r=run(F0,{**B,**mp},C,plan=True); r2=run(F0,B,C,plan=True)
    T,E=table('pert',True); chk=[]
    for kind in ('pert','tri'):
        for pp in (False,True):
            for k in VAR:
                a,b=table(kind,pp)[1][k][:2]; l,m,h=pts(k); lh=ppf(kind,a,m,b,np.array([.1,.9])) if pp else np.array([a,b]); chk.append(abs(lh-[l,h]).max()/(h-l))
    z=draw(5000,9,1.); f,p,g=params(z,'pert',True,True); e1=run(f,p,C); e2=run(f,p,C,plan=True); d1,_=cash(f,p,e1['ebitda_q'],'none')
    R['checks']=dict(all_mode_vs_base_max_diff=float(max(abs(r[k]-np.asarray(r2[k]).reshape(-1,1)).max() for k in ('runrate_before','debt','equity'))),
      quantile_fit_max_rel_error=float(max(chk)),debt_rebuild_vs_engine_max_diff=float(abs(d1-e1['debt']).max()),ishigami=ishigami())
    R['inputs']={k:dict(down_base_up=[S[s][k] for s in S] if k in VAR else None,low_mode_high=list(pts(k)),bounds_p1090=list(E[k][:2]),clipped_probability=E[k][3],set_by_analyst=k in EXTRA) for k in NAMES[:-2]}
    with ProcessPoolExecutor(WORK) as ex:
        cs={'A minmax PERT':dict(p1090=False,extra=False),'A_tri minmax triangular':dict(kind='tri',p1090=False,extra=False),'B P10/P90 PERT':dict(extra=False),'B_tri P10/P90 triangular':dict(kind='tri',extra=False),'C B+uncertain facts':{}}
        O={}; R['cases']={}
        for k,kw in cs.items(): O[k]=sim(ex,N,SEED,**kw); R['cases'][k]=report(O[k])
        O['D C+correlation']=sim(ex,N,SEED,1.); R['cases']['D C+correlation']=report(O['D C+correlation'])
        H=O['D C+correlation']; I=O['C B+uncertain facts']
        # correlation
        Rm,raw,lo=corr(); nz=[(NAMES[i],NAMES[j],round(float(raw[i,j]),3)) for i in range(D) for j in range(i) if raw[i,j]]
        R['correlation']=dict(convention='positive = both turn out well (or badly) together, after flipping inputs where higher is worse; s26/se26 raw',higher_is_worse=[k for k in NAMES if good(k)<0],pairs=nz,min_eigenvalue=lo,max_change_after_psd_repair=float(abs(Rm-raw).max()),
          names=NAMES,matrix_used=Rm.round(4).tolist(),widening={k:float(np.ptp(np.percentile(H[v],[10,90]))/np.ptp(np.percentile(I[v],[10,90]))-1) for k,v in (('rr P10-P90','rr'),('equity P10-P90','eq'),('peak debt P10-P90','peak'))},
          sd_ratio_rr=float(H['rr'].std()/I['rr'].std()),sd_ratio_equity=float(H['eq'].std()/I['eq'].std()),strength={str(s):dict(zip(BN,brief(sim(ex,60000,SEED+3,s)))) for s in (0.,.5,1.,1.25)})
        R['ad_link_test']={str(x):dict(zip(BN,brief(sim(ex,100000,SEED+6,(1.,x))))) for x in (0.,.2,.4,.7)}
        R['stamp']={k:dict(rr=float(q['runrate_before'][11]),debt=float(q['debt'][3])) for k in S for q in [run(F0,S[k],C)]}
        R['gst_probability_test']={str(g):dict(zip(BN,brief(sim(ex,60000,SEED+4,1.,gstp=g)))) for g in (0.,.1,.25,.5,1.)}
        # base vs centre
        dec={}
        xm,xe={},{}
        for k in NAMES[:-2]:
            dz=ndtri((np.arange(4000)+.5)/4000); v=np.interp(dz,Z,T[k]); xm[k],xe[k]=float(np.median(v)),float(v.mean())
        def one(ch):
            f=dict(F0); p=dict(B)
            for k,v in ch.items():
                if k in FK: f[k]=v
                elif k!='esopg': p[k]=v
            r=run(f,p,C,plan=True); return float(r['runrate_before'][11]),float(r['equity'].sum())
        for k in xe: a=one({k:xe[k]}); dec[k]=(a[0]-BASE_RR,a[1]-EQ0)
        am=one({**xe,'gsth':GSTP}); R['base_vs_mc']=dict(all_inputs_at_mean=dict(rr=am[0],equity=am[1]),all_inputs_at_median=dict(zip(('rr','equity'),one(xm))),
          shift_from_input_skew_rr={k:v[0] for k,v in sorted(dec.items(),key=lambda x:-abs(x[1][0]))[:12]},shift_from_input_skew_equity={k:v[1] for k,v in sorted(dec.items(),key=lambda x:-abs(x[1][1]))[:12]},
          gaps={k:dict(rr_median=v['rr'][1]-BASE_RR,rr_mean=v['rr_mean']-BASE_RR,equity_median=v['equity'][1]-EQ0,equity_mean=v['equity_mean']-EQ0) for k,v in R['cases'].items()})
        # Sobol on case C
        m=14; act=[[i] for i in range(D) if NAMES[i] not in ('esopg',)]; lab=[NAMES[i[0]] for i in act]; grp=[[IX[k] for k in g] for g in GR.values()]
        jobs=[[], 'B']+act+grp; pa=[jobs[i::WORK*2] for i in range(WORK*2)]; res=list(ex.map(sob_eval,[(m,x) for x in pa])); ev=[None]*len(jobs)
        for i,x in enumerate(res): ev[i::WORK*2]=x
        L=lab+list(GR); R['sobol']=dict(base_n=2**m,model_runs=2**m*len(jobs),case='C (independent)')
        zI=np.concatenate([draw(CH,s) for s in np.random.SeedSequence(SEED).spawn(N//CH)[:3]])
        for t,nm,key in ((0,'Q4 FY29 run-rate','rr'),(1,'Total equity','eq')):
            s=sobol(ev[0][t],ev[1][t],[e[t] for e in ev[2:]]); yy=rankdata(I[key][:len(zI)]); rho={k:float(np.corrcoef(rankdata(zI[:,IX[k]]),yy)[0,1]) for k in lab}
            tb=[dict(input=l,**x,spearman=rho.get(l)) for l,x in zip(L,s)]; ind=sorted(tb[:len(lab)],key=lambda x:-x['ST'])
            R['sobol'][nm]=dict(top=ind,groups=sorted(tb[len(lab):],key=lambda x:-x['ST']),sum_S1=float(sum(x['S1'] for x in ind)),sum_rho2=float(sum(v*v for v in rho.values())),
              rank_agreement_top10=len({x['input'] for x in ind[:10]}&set(sorted(rho,key=lambda k:-abs(rho[k]))[:10])))
        # one-at-a-time sign test: does each input move the result in the direction its Upside label implies?
        R['sign_test']={k:[one({k:S[s][k]})[i]-(BASE_RR,EQ0)[i] for s in ('Downside','Upside') for i in (0,1)] for k in VAR}
        R['cpo_sign_by_orders']={str(o):one({'ord':o,'og':.03,'cpo':35.})[0]-one({'ord':o,'og':.03,'cpo':15.})[0] for o in (800,900,1000)}
        # convergence on headline case
        sd=[brief(sim(ex,100000,s,1.)) for s in range(1,9)]; a=np.array(sd); sizes={}
        for n in (2000,10000,50000,100000,200000): sizes[str(n)]=dict(zip(BN,brief({k:v[...,:n] for k,v in H.items()})))
        R['convergence']=dict(seeds_100k=dict(names=BN,runs=sd,mean=a.mean(0).tolist(),sd=a.std(0,ddof=1).tolist(),range=np.ptp(a,0).tolist()),by_size=sizes,se_at_200k=dict(zip(BN,(a.std(0,ddof=1)/np.sqrt(2)).tolist())))
    # breakeven held under illustrative quarterly noise the engine does not contain
    rng=np.random.default_rng(SEED); R['held_with_noise']={}
    for s in (250,500,1000):
        e=np.zeros((16,N)); e[0]=rng.standard_normal(N)*s
        for i in range(1,16): e[i]=.5*e[i-1]+rng.standard_normal(N)*s*np.sqrt(.75)
        R['held_with_noise'][str(s)]=held(H['rb']+e)
    w=500; ed=np.arange(-10000,16001,w); R['histogram_q4fy29']=dict(bin_edges=ed.tolist(),note='run-rate before stock option cost; end bins hold everything beyond them',**{k:(np.histogram(np.clip(O[k]['rr'],ed[0],ed[-1]-1),ed)[0]/N).tolist() for k in O})
    R['quarters']=Q; R['seconds']=round(time.time()-t0,1)
    json.dump(R,open(os.path.join(HERE,'results.json'),'w',encoding='utf-8'),indent=1)
    show(R)
def show(R):
    n0=lambda l:' / '.join(f'{x:,.0f}' for x in (l if isinstance(l,list) else [l])); pc=lambda d:' '.join(f'{100*x:5.1f}' for x in d.values())
    print('checks',R['checks']); print('base',R['base'])
    for k,c in R['cases'].items():
        print(f"\n== {k}\n P% breakeven Q4FY28 Q2FY29 Q4FY29 Q4FY30: before {pc(c['p_before'])} | after {pc(c['p_after'])}\n run-rate Q4FY29 {n0(c['rr'])} mean {n0(c['rr_mean'])} sd {n0(c['rr_sd'])} p5/95 {n0(c['rr_p5_p95'])} worst5% {n0(c['rr_worst5_mean'])} P>=base {c['p_rr_at_least_base']:.3f}"
         f"\n equity {n0(c['equity'])} mean {n0(c['equity_mean'])} P80 {n0(c['equity_p80'])} P95 {n0(c['equity_p95'])} P(11100 ok) {c['p_11100_enough']:.3f} P(11132 ok) {c['p_11132_enough']:.3f}\n ceiling-only {c['equity_hold_ceiling_only']}\n hold at 23528 {c['equity_hold_at_23528']}"
         f"\n peak debt {n0(c['peak_debt'])} FY27 debt {n0(c['debt27'])} P<=23528 {c['p_debt27_le_23528']:.3f} held {c['held_before']:.4f} {c['held_after']:.4f}")
    K=R['correlation']; print('\ncorr min eig',K['min_eigenvalue'],'repair',K['max_change_after_psd_repair'],'widening',K['widening'],K['sd_ratio_rr'],K['sd_ratio_equity'])
    for t in ('strength',): [print(' strength',k,{a:round(b,3) for a,b in v.items()}) for k,v in K[t].items()]
    [print(' GST p',k,{a:round(b,3) for a,b in v.items()}) for k,v in R['gst_probability_test'].items()]
    print('\nbase vs mc',json.dumps(R['base_vs_mc'],indent=0))
    for nm in ('Q4 FY29 run-rate','Total equity'):
        s=R['sobol'][nm]; print('\nSobol',nm,'sum S1',round(s['sum_S1'],3),'sum rho2',round(s['sum_rho2'],3),'top10 overlap',s['rank_agreement_top10'])
        for x in s['top'][:12]+s['groups']: print(f"  {x['input']:38s} S1 {x['S1']:.3f} [{x['S1_ci'][0]:.3f},{x['S1_ci'][1]:.3f}] J {x['S1_jansen']:.3f} ST {x['ST']:.3f} [{x['ST_ci'][0]:.3f},{x['ST_ci'][1]:.3f}] rho {x['spearman'] if x['spearman'] is None else round(x['spearman'],3)}")
    print('\nsign anomalies (downside rr, eq, upside rr, eq)',{k:[round(x) for x in v] for k,v in R['sign_test'].items() if v[0]>1 or v[2]<-1 or v[1]<-1 or v[3]>1},'cpo +20 at low growth by orders',R['cpo_sign_by_orders'])
    c=R['convergence']; print('convergence sd over 8 seeds',dict(zip(BN,np.round(c['seeds_100k']['sd'],4)))); [print(' n',k,{a:round(b,3) for a,b in v.items()}) for k,v in c['by_size'].items()]
    print('held with noise',R['held_with_noise']); print('clipped',{k:round(v['clipped_probability'],4) for k,v in R['inputs'].items() if v['clipped_probability']>0}); print('seconds',R['seconds'])
if __name__=='__main__': main()
