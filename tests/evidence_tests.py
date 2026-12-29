"""Tests prompted by competitor evidence: Minutes overhead, order growth, ad reinvestment, selective openings."""
import json
from engine import *
F,S,C=load(); B=S['Base']; Q=[f'Q{i%4+1} FY{27+i//4}' for i in range(16)]; O={}
def show(n,**k):
    p={**B,**k}; r=run(F,p,C); e=run(F,p,C,plan=True)['equity'].sum(); rr=r['runrate_before']; b=next((Q[i] for i in range(16) if all(x>0 for x in rr[i:])),'After FY30')
    O[n]=dict(breakeven=b,q4fy29=float(rr[11]),q4fy30=float(rr[15]),equity=float(e),debt30=float(r['debt'][3])); print(f'{n:44}{b:11}{rr[11]:8.0f}{rr[15]:8.0f}{e:9.0f}')
show('Base')
for o in (1600,2000,2600,3200): show(f'Minutes overhead {o}',mov=o)
for g in (0,.025,.035,.08): show(f'Orders per store +{g:.1%} a quarter',og=g)
show('Ad reinvestment 45%',reinv=.45); show('Ads 30% FY27',ads27=.30)
show('Evidence-weighted: overhead 2,000, orders +3.5%',mov=2000,og=.035)
show('Harsh: overhead 3,200, orders +2.5%',mov=3200,og=.025)
be=B['mshare']*F['bem']+(1-B['mshare'])*F['bet']
print('store breakeven',be,'keys',{k:B[k] for k in ('cpo','ord','og','ogc','mov','mshare')},{k:F[k] for k in ('bem','bet','fixt','mdem')})
for o in (900,1093,1330,1552): print('orders',o,'contribution after store fixed cost Rs/order',round(B['cpo']*(1-be/o),1))
G=dict(margin=[.3,.4,.5,.6],reinvest=[.3,.45,.6],cells=[])
for m in G['margin']:
    row=[]
    for x in G['reinvest']:
        p={**B,'adf':m,'reinv':x}; r=run(F,p,C); rr=r['runrate_before']; row.append(dict(breakeven=next((Q[i] for i in range(16) if all(y>0 for y in rr[i:])),'After FY30'),q4fy29=float(rr[11]),equity=float(run(F,p,C,plan=True)['equity'].sum())))
    G['cells'].append(row); print(m,[(c['breakeven'],round(c['q4fy29']),round(c['equity'])) for c in row])
json.dump(G,open('ad_grid.json','w'),indent=1)
json.dump(O,open('evidence.json','w'),indent=1)
