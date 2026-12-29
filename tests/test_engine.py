import numpy as np
from openpyxl import load_workbook
from engine import *
F,S,C=load(); w=load_workbook(XL,data_only=True); E=w['EBITDA']; D=w['Cash and debt']; M=0; n=0
for k,s in enumerate(('Downside','Base','Upside')):
    r=run(F,S[s],C); h=4+22*k
    assert E[f'A{h}'].value==s,E[f'A{h}'].value
    X=np.array([[E.cell(h+4+j,3+i).value for i in range(16)] for j in range(13)]).T; T=np.array([E.cell(h+17,3+i).value for i in range(16)])
    dh=4+18*k; dd=np.array([D.cell(dh+14,3+i).value for i in range(4)])
    M=max(M,abs(X-r['levers']).max(),abs(T-r['ebitda_q']).max(),abs(dd-r['debt']).max()); n+=X.size+T.size+4
pl=run(F,S['Base'],C,plan=True); e=np.array([D.cell(4+54+12,3+i).value for i in range(4)]); M=max(M,abs(e-pl['equity']).max())
print('cells compared',n+4,'max abs difference',M); assert M<1e-6
P={k:np.random.default_rng(1).uniform(min(S[s][k] for s in S),max(S[s][k] for s in S),100000) for k in KEYS}
import time; t=time.time(); run(F,P,C,plan=True); print('100k draws',round(time.time()-t,1),'s')
