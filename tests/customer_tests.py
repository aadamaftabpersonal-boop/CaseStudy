"""Customer programme on its own: what each part earns, and what happens if its gains are double-counted. -> customer.json"""
import sys,json,os; sys.dont_write_bytecode=True
HERE=os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0,HERE)
from engine import *
HERE=os.path.dirname(os.path.abspath(__file__)); F,S,C=load(); B=S['Base']; O={}
def go(name,c=C,p=B,on=None):
    r=run(F,p,c,on=on); rr=r['runrate_before']; O[name]=dict(breakeven=next((Q[i] for i in range(16) if all(x>0 for x in rr[i:])),'After FY30'),q2fy29=float(rr[9]),q4fy29=float(rr[11]),q4fy30=float(rr[15]),equity=float(run(F,p,c,on=on,plan=True)['equity'].sum())); print(name,O[name])
go('Base'); go('No customer programme',dict(build=0,run=0,uplift=0))
go('Launches only, no pilots',dict(build=220,run=100,uplift=.011))
go('Extra sales already in core growth',{**C,'uplift':0})
on=[1]*13; on[4]=.5; go('Half the freight saving',on=on)
on[4]=0; go('No freight saving',on=on)
go('No freight saving and extra sales already in core growth',{**C,'uplift':0},on=on)
fr=float(run(F,B,C)['levers'][11][4]*4); O['freight_q4fy29']=fr; O['freight_share_to_cover_all']=(C['run'])/fr
g=F['mktlo']*F['share']; O['features']=[dict(build=b,run=r,contribution=g*u*B['gm']) for b,r,u in ((100,60,.006),(120,40,.005),(20,20,.0005),(20,15,.0004))]
print(fr,O['features']); json.dump(O,open(os.path.join(HERE,'customer.json'),'w'),indent=1)
