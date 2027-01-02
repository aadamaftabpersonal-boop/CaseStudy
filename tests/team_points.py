"""Tests behind the team's own points: no help from Walmart, portfolio choices, paying down debt, one-order rule. -> team.json"""
import json,os,sys; sys.dont_write_bytecode=True
HERE=os.path.dirname(os.path.abspath(__file__)); sys.path.insert(0,HERE); os.chdir(HERE)
import contextlib,io
with contextlib.redirect_stdout(io.StringIO()): import downside_response as dr
from engine import *
F,S,C=load(); B=S['Base']; O={}
by=lambda rr:next((Q[i] for i in range(16) if all(v>=0 for v in rr[i:])),'After FY30')
base=run(F,B,C,plan=True); T=[float(x) for x in base['equity']]; O['tranches']=T; O['quarters']={k:[float(x) for x in base[k]] for k in ('runrate_before','runrate_after')}
# 1. Walmart pays all, only the first payment, or nothing
O['walmart']={}
for k,e in (('Pays every step',T),('Pays the first step only',[0,T[1]/2,0,0]),('Pays nothing',[0,0,0,0])):
    r=run(F,B,C,equity=e); O['walmart'][k]=dict(paid=float(sum(e)),debt30=float(r['debt'][3]),interest30=float(r['finance'][3]),peak=float(r['debt'].max()),ebitda30=float(r['ebitda_q'][12:].sum()+F['esopc']))
# 2. What Flipkart can do alone (base case, from Q3 FY28): each step added to the last
O['selfhelp']={}; p=dict(B); st=[]
def go(name):
    ad,ca=dr.resp(p,st) if st else (np.zeros(16),np.zeros(4)); rr,dd,q=dr.roll(p,ad,ca,True); O['selfhelp'][name]=dict(breakeven=by(rr),q4fy29=float(rr[11]),equity=float(q))
go('Our plan'); st+=['stores','exit']; go('Leave Minutes'); st+=['buyback','capex']; go('Halve buybacks; cut other investment 15-30%'); p['eks']=.2; go('Sell 20% of Ekart in FY30')
# 3. Portfolio choices
O['choices']={}
def ch(name,add=None,cash=(0,0,0,0),**k):
    a=run(F,{**B,**k},C,plan=True,extra_cash=cash); O['choices'][name]=dict(breakeven=by(a['runrate_before']),q4fy29=float(a['runrate_before'][11]),equity=float(a['equity'].sum()))
ch('Our plan'); ch('Cleartrip: no sale and no improvement',clr=0.); ch('Cleartrip: sold, whole loss gone',clr=1.); ch('Cleartrip: Flipkart pays 300 to close the sale',cash=(0,-300,0,0)); ch('super.money: marketing not cut',sup=0.); ch('Myntra: no improvement',mynf=0.); ch('Ekart: 20% sold in FY30',eks=.2)
# 4. Using 1,000 of extra cash to repay debt in FY28
a=run(F,B,C,equity=(0,1000,0,0)); b=run(F,B,C); O['repay_1000']=dict(interest_fy29=float(b['finance'][2]-a['finance'][2]),ebitda=float(a['ebitda_q'].sum()-b['ebitda_q'].sum()))
# 5. 'If we miss it, we pay': pilot with 5% of sellers. Orders and miss rate are assumptions
orders=200.; miss=.05; pay=30; O['rule']=dict(orders_crore=orders,miss=miss,pay=pay,all_sellers=orders*miss*pay,pilot=orders*.05*miss*pay,per_100=100*miss*pay)
# 6. Return tracker and size help: fewer returns needed to pay for themselves
w=load_workbook(XL,data_only=True); gap=-w['Customer']['B25'].value; fr=float(np.mean([w['Seller orders'][f'{c}19'].value for c in 'DF'])); O['returns_needed']=dict(gap=gap,cost_per_return=fr,lakh=gap/fr*100)
# 7. Seller earnings mix, FY26 and Q4 FY29
ads=O_a=F['ads']; br=json.load(open('downside.json'))['bridge']; O['mix']=dict(ads26=F['ads']/(F['ads']+F['core']),ads29=br['ads_rr']/(br['ads_rr']+br['core_rr']))
# 8. Ideas from the second team plan. The pickup and delivery rule is run through the overhead line, which starts in Q1 FY28 and takes four quarters
def t(name,**k):
    a=run(F,{**B,**k},C,plan=True); O.setdefault('proof',{})[name]=dict(breakeven=by(a['runrate_before']),q4fy29=float(a['runrate_before'][11]),equity=float(a['equity'].sum()))
o=B['ovh']
t('Our plan: rule not counted'); t('Middle: saves 600, pays 300, half the freight saving',ovh=o+300,frt=B['frt']/2); t('Low: saves 240, pays 300, half the freight saving',ovh=o-60,frt=B['frt']/2); t('Pays 300, saves nothing, half the freight saving',ovh=o-300,frt=B['frt']/2); t('Pays 600, saves nothing, half the freight saving',ovh=o-600,frt=B['frt']/2)
t('Loans at 8.5% with a Walmart guarantee',rate=.085); t('Ad margin 40% and flat Minutes orders',adf=.4,og=0.)
cpo=B['cpo']; be=1025; pay=2e7*.12/(1-1.12**-5)/365; O['new_store_orders']=be+pay/cpo
json.dump(O,open('team.json','w'),indent=1); print(json.dumps({k:v for k,v in O.items() if k!='quarters'},indent=0))
