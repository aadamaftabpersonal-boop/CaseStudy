"""Second, separately written Monte Carlo: triangular P10/P90 ranges, independent draws, no GST demand. Compare with mc.py's 'triangular' case."""
import numpy as np
from scipy.optimize import fsolve
from engine import *
F,S,C=load(); r=np.random.default_rng(99); N=100000; P={}
def tri(l,m,h):
    def f(x):
        a,b=l-abs(x[0]),h+abs(x[1]); w=b-a; return [(l-a)**2/(w*(m-a))-.1,(b-h)**2/(w*(b-m))-.1]
    x=fsolve(f,[(h-l)*.4]*2); return l-abs(x[0]),m,h+abs(x[1])
for k in KEYS:
    v=sorted(S[s][k] for s in S); m=S['Base'][k]
    P[k]=np.full(N,m) if v[0]==v[2] or k=='gsth' else np.maximum(0,r.triangular(*tri(v[0],m,v[2]),N))
x=run(F,P,C,plan=True); b=breakeven(x['runrate_before']); e=x['equity'].sum(0); q=x['runrate_before'][11]
print('CROSS  P(Q2FY29) %.3f P(Q4FY29) %.3f | run-rate P10/50/90'%((b<=9).mean(),(b<=11).mean()),np.percentile(q,[10,50,90]).round(),'| equity P50/P80',np.percentile(e,[50,80]).round())
