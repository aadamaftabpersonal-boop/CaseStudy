from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.chart import LineChart, BarChart, Reference
wb=Workbook()
F='Arial'; NAVY='00417F'; N0='#,##0;(#,##0);-'; N1='#,##0.0;(#,##0.0);-'; P='0.0%;(0.0%);-'
def sheet(n,title,sub,widths):
    w=wb.create_sheet(n); w.sheet_view.showGridLines=False
    w['A1']=title; w['A1'].font=Font(name=F,size=14,bold=True,color=NAVY)
    w['A2']=sub; w['A2'].font=Font(name=F,size=9,italic=True,color='555555')
    for i,x in enumerate(widths,1): w.column_dimensions[L(i)].width=x
    return w
def put(w,c,v,fmt=None,kind=None,bold=False,wrap=False):
    x=w[c]; x.value=v
    if kind is None and isinstance(v,str) and v.startswith('='): kind='link' if '!' in v else 'calc'
    x.font=Font(name=F,size=10,bold=bold,color={'in':'0000FF','link':'008000'}.get(kind,'000000'))
    if kind=='in' and w.title=='Assumptions': x.fill=PatternFill('solid',fgColor='FFFFCC')
    if fmt: x.number_format=fmt
    if wrap: x.alignment=Alignment(wrap_text=True,vertical='top')
    return x
def head(w,r,vals,c0=1):
    for i,v in enumerate(vals):
        x=w.cell(r,c0+i,v); x.font=Font(name=F,size=10,bold=True,color='FFFFFF'); x.fill=PatternFill('solid',fgColor=NAVY)
        x.alignment=Alignment(horizontal='left' if c0+i==1 else 'center',wrap_text=True,vertical='center')
def total(w,r,c1,c2):
    for c in range(c1,c2+1):
        x=w.cell(r,c); x.font=Font(name=F,size=10,bold=True,color=x.font.color.rgb[-6:] if x.font.color and isinstance(x.font.color.rgb,str) else '000000'); x.border=Border(top=Side(style='thin'))
wb.remove(wb.active)
S=sheet('Summary','Flipkart turnaround model: results','₹ crore unless stated. Every number here is a live formula. Change yellow cells in Assumptions.',[46,17,17,17,17,60])
# ---------- Case facts
I=sheet('Case facts','Facts used','₹ crore unless stated. Page numbers refer to the ICC 2027 pre-case. Rows marked Research come from public sources read on 29 Dec 2026.',[58,14,46]); head(I,4,['Item','Value','Source']); CF={}
facts=[('ebitda','FY26 EBITDA',-5891,N0,'p.12, derived from filings'),('ebitda25','FY25 EBITDA',-7504,N0,'p.12, "about"'),
('ads','FY26 advertising revenue',9597,N0,'p.11'),('ads25','FY25 advertising revenue',7343,N0,'p.11'),
('mkt','FY26 marketplace and collection revenue',6719,N0,'p.11'),('core','FY26 marketplace + logistics revenue',29778,N0,'p.12'),('core25','FY25 marketplace + logistics revenue',21547,N0,'p.12'),
('freight','Ekart FY26 freight cost',9191,N0,'p.15'),('ekrev','Ekart FY26 operating revenue',13194,N0,'p.15'),
('clear','Cleartrip FY26 EBITDA loss',640,N0,'Research: Entrackr, from filings'),('smkt','super.money FY26 marketing spend',341,N0,'p.15'),('myn','Myntra FY26 EBITDA loss',435,N0,'p.15'),
('debt','Borrowings, end FY26',13708,N0,'p.13'),('debt25','Borrowings, end FY25',5900,N0,'p.13'),('fin','FY26 finance costs',1209,N0,'p.13'),('cfo','FY26 cash used in operations',6525,N0,'p.13'),
('cash','Cash and bank, end FY26',4385,N0,'p.13'),
('bem','Metro store breakeven (orders/day)',1300,N0,'p.17, broker estimate'),('bet','Tier 2 store breakeven (orders/day)',800,N0,'p.17, broker estimate'),('fixt','Tier 2 fixed cost vs metro',0.6,P,'p.17, "about 40% lower"'),
('mdem','Metro share of Minutes demand',0.625,P,'p.16, midpoint of 60-65%'),('sales','Sales per store per year',17,N1,'p.16'),('setup','Maximum setup cost per store',2.5,N1,'p.16, "up to"'),
('mktlo','India e-retail GMV 2025, midpoint',570900,N0,'p.9, midpoint of 5,66,500-5,75,300'),('share','Flipkart GMV share, midpoint',0.55,P,'p.9, midpoint of 50-60%'),('mau','Monthly active users (crore)',22,N1,'p.3'),
('esopc','FY26 employee stock option cost (non-cash)',2922,N0,'Research: StartupFox, from filings'),('purch','FY26 purchases of traded goods',117617,N0,'Research: BW Disrupt'),('cogs','FY26 cost of materials expensed',115118,N0,'Research: StartupFox'),
('gst','GST exposure, midpoint',1750,N0,'p.20, midpoint of 1,500-2,000; no demand confirmed')]
for r,(k,a,v,f,s) in enumerate(facts,5):
    put(I,f'A{r}',a); put(I,f'B{r}',v,f,'in'); put(I,f'C{r}',s); CF[k]=f"'Case facts'!$B${r}"
# ---------- Assumptions
A=sheet('Assumptions','Assumptions: change the yellow cells','Our judgement, not case data. All three scenarios calculate side by side, so there is no switch to set.',[58,12,12,12,12,78]); head(A,4,['Assumption','Unit','Downside','Base','Upside','Why this value / what to check']); AS={}; r=5
def sec(t):
    global r; put(A,f'A{r}',t,bold=True).fill=PatternFill('solid',fgColor='DCE8F4'); 
    for c in 'BCDEF': A[f'{c}{r}'].fill=PatternFill('solid',fgColor='DCE8F4')
    r+=1
def a(k,t,u,d,b,up,why,f=N0):
    global r; put(A,f'A{r}',t,wrap=True); put(A,f'B{r}',u)
    for c,v in zip('CDE',(d,b,up)): put(A,f'{c}{r}',v,f,'in')
    put(A,f'F{r}',why,wrap=True); AS[k]=r; r+=1
sec('Core marketplace')
for y,v in zip((27,28,29,30),((.15,.22,.28),(.13,.18,.23),(.11,.15,.20),(.09,.13,.17))): a(f'ads{y}',f'Advertising growth through FY{y}','% p.a.',*v,'FY26 was 31% (p.11). Walmart International ads, led by Flipkart, grew 20% in May-Jul 2026 then fell 15% in Aug-Oct because of Big Billion Days timing; Walmart expects the second half to grow like the first',P)
a('adf','Advertising flow-through to EBITDA','%',.4,.5,.7,'No Indian figure published. US estimates run from 40% to 80%; weak evidence',P)
a('reinv','Share of advertising gain reinvested in price and sellers','%',.4,.3,.2,'Rivals are cutting fees, so not all of the gain is kept',P)
for y,v in zip((27,28,29,30),((.11,.15,.18),(.10,.13,.16),(.09,.12,.15),(.08,.11,.14))): a(f'core{y}',f'Marketplace + logistics growth through FY{y}','% p.a.',*v,'Market grew 19-21% (p.9); FY26 38% may include relabelled fees, so not extrapolated',P)
a('corem','Incremental margin on that growth','%',.08,.10,.12,'Tested against FY26 in Checks',P)
a('comm','Commission revenue lost to zero-commission fashion','% of FY26',.30,.20,.12,'Waiver began July 2026 (p.6); fashion share of commissions not disclosed',P)
a('infl','Extra cost inflation and contingency, added each year','₹ cr',400,250,150,'Covers costs not modelled separately')
a('gstabs','Delivery GST absorbed from November 2026','₹ cr p.a.',300,150,75,'5% tax without input credit (p.20); share passed on unknown')
sec('Seller, logistics and overhead actions')
a('serv','Optional seller services revenue at full ramp','% of core',.01,.02,.03,'Shopee opt-in programmes charge 3-5% on completed orders; assumes partial uptake; ramps over 6 quarters from Q2 FY28',P)
a('servm','Margin on optional services','%',.30,.40,.50,'Assumption',P)
a('frt','Freight productivity from FY28','% p.a.',.015,.03,.045,'Ekart freight cost fell 17% in FY26 (p.15); further gains assumed much smaller',P)
a('ovh','Overhead savings at full ramp','₹ cr p.a.',200,400,600,'Overhead base not disclosed; ramps over 4 quarters from Q1 FY28')
sec('Portfolio actions')
a('clr','Cleartrip EBITDA loss removed by partnering or divesting','%',.4,.7,.9,'Majority sale, ramped over 4 quarters from Q3 FY28. 30% is left in for handover costs and our remaining share. No sale price counted: net worth is -3,066. Adani held 20% at March 2025',P)
a('sup','super.money marketing cut','%',.25,.5,.65,'Marketing exceeds revenue (p.15); ramps over 4 quarters from Q1 FY28',P)
a('mynf','Myntra EBITDA loss closed','%',.3,.6,.9,'Shared back end; ramps over 8 quarters from Q1 FY28',P)
sec('Minutes')
a('cpo','Metro contribution per order before fixed costs','₹',15,25,35,'Research range about 15-40; Minutes gross margin reported below Blinkit')
a('mshare','Metro share of stores','%',.5,.45,.4,'Reports conflict: about half in top 10 cities vs 30% (company claim)',P)
a('ord','Average orders per store per day, FY27','orders',800,900,1000,'UBS, Sept 2026: 800-1,000')
a('og','Orders per store growth under gating, per quarter from FY28','%',.03,.05,.08,'Instamart +9.5% in one quarter; Zepto +3% to +24%',P)
a('ogc','Orders per store growth if expansion continues, per quarter','%',.005,.01,.015,'New stores dilute the average; 9 in 10 openings are in served pincodes (p.17)',P)
a('close','Weak stores merged or closed during FY28','%',.10,.08,.05,'Spread evenly over four quarters',P)
a('gate','Openings that pass the gate, per quarter from FY29','stores',10,30,50,'Assumption')
a('cont','Openings per quarter if rapid expansion resumes','stores',300,300,300,'100 a month (p.16) through FY28; actual pace has slowed to about 30-35 a month')
a('mov','Minutes central overhead, FY27 onwards','₹ cr p.a.',2000,1200,600,'Blinkit and Instamart run about 3,200-3,700 including marketing; assumes Flipkart absorbs part')
a('sc','Average setup cost per store','₹ cr',2.5,2.0,1.75,'Case says up to 2.5',N1)
a('s26','FY26 average stores','stores',400,400,400,'500 passed by Dec 2025 (p.16)')
a('se26','Stores at end FY26','stores',750,750,750,'Between 500 (Dec 2025) and 1,000 (June 2026)')
a('o26','FY26 average orders per store per day','orders',600,600,600,'Younger stores; not disclosed')
a('ov26','FY26 Minutes central overhead','₹ cr',400,700,1000,'Not disclosed. A lower FY26 figure is the downside case: less of the FY26 loss is left to recover')
sec('Customer programme')
a('gm','Contribution on extra GMV','%',.03,.04,.05,'Lower than seller revenue at about 12.5% of GMV because delivery costs are deducted',P)
a('cust','Share of planned GMV uplift achieved','%',.5,1,1.4,'Scales the four features on the Customer sheet',P)
sec('Cash and debt')
a('rate','Finance cost as % of opening debt','%',.123,.10,.088,'FY26: 12.3% on average debt, 8.8% on closing debt',P)
for y,v in zip((27,28,29,30),((3500,3000,2500),(2000,1000,500),(2000,500,0),(2000,500,0))): a(f'wc{y}',f'Working capital and other cash outflow, FY{y}','₹ cr',*v,'FY26 outflow was about 3,556 once stock option cost is excluded; purchases exceeded goods expensed by 2,499')
a('capex','Capex excluding Minutes','₹ cr p.a.',1500,1200,1000,'Not in the case; replace if a filing figure is found')
a('esop','Employee stock buybacks','₹ cr p.a.',300,300,300,'July 2026 round was 235 (p.19); allows a small window for former staff')
a('stk','Minority stakes sold in FY27','₹ cr',100,300,500,'Shadowfax July sale plus Arvind Youth (135); under 200 of listed stakes remain')
a('ekm','Ekart value, multiple of revenue','x',.5,1.0,1.5,'Ecom Express sold at 0.5x; Delhivery trades near 2.8x; Ekart is 69% dependent on Flipkart',N1)
a('eks','Ekart stake sold in FY30','%',0,0,0,'Zero on purpose: the plan keeps Ekart, which earns 69% of revenue from Flipkart and carries 85-90% of deliveries. A 20% sale would be a bonus of about 2,640 to repay debt',P)
a('gsth','Share of GST exposure paid in FY28','%',1,0,0,'Downside assumes the full midpoint is paid',P)
a('mincash','Minimum cash held','₹ cr',4000,4000,4000,'Close to the FY26 balance')
SC=['Downside','Base','Upside']; COL=dict(zip(SC,'CDE'))
def as_(k,s): return f"Assumptions!${COL[s]}${AS[k]}"
Q=[(y,q) for y in (27,28,29,30) for q in (1,2,3,4)]; C0=3
qc=[L(C0+i) for i in range(16)]; ql=[f'Q{q} FY{y}' for y,q in Q]
def ramp(i,start,n): return min(1,max(0,(i-start+1)/n))
# ---------- Minutes
M=sheet('Minutes','Minutes: stage-gated plan against continued expansion','Quarterly, ₹ crore. Store counts are quarter-end. Seasonality is ignored.',[68,13]+[10]*16)
put(M,'A4','Store economics (base)',bold=True)
rows=[('Metro contribution per order (₹)','='+as_('cpo','Base'),N1),('Metro fixed cost per day (₹)',f"=B5*{CF['bem']}",N0),('Tier 2 fixed cost per day (₹)',f"=B6*{CF['fixt']}",N0),('Tier 2 contribution per order (₹)',f"=B7/{CF['bet']}",N1),
('Metro orders per store',f"={as_('ord','Base')}*{CF['mdem']}/{as_('mshare','Base')}",N0),('Tier 2 orders per store',f"={as_('ord','Base')}*(1-{CF['mdem']})/(1-{as_('mshare','Base')})",N0),
('Average orders needed for stores to break even, before central overhead',f"={as_('mshare','Base')}*{CF['bem']}+(1-{as_('mshare','Base')})*{CF['bet']}",N0),('Implied average order value (₹)',f"={CF['sales']}*10^7/365/{as_('ord','Base')}",N0)]
for i,(t,f,n) in enumerate(rows,5): put(M,f'A{i}',t); put(M,f'B{i}',f,n)
put(M,'A13','Average orders needed after central overhead too (Q4 FY29 stores)'); put(M,'B13',f"=({as_('mov','Base')}*10^7/365/N21+{as_('mshare','Base')}*B6+(1-{as_('mshare','Base')})*B7)/(B5*{CF['mdem']}+B8*(1-{CF['mdem']}))",N0)
r=14; MR={}
def mblock(s,mode):
    global r
    head(M,r,[f'{s}: '+('stage-gated plan' if mode=='g' else 'rapid expansion resumes'),'FY26 avg']+ql); st,o,e,cx=r+1,r+2,r+3,r+4
    for x,t in ((st,'Stores at quarter-end'),(o,'Orders per store per day'),(e,'Minutes EBITDA'),(cx,'Setup capex')): put(M,f'A{x}',t)
    cm=as_('cpo',s); ms=as_('mshare',s); d=CF['mdem']
    def eb(stores,orders,days,ov): return f"={stores}*{days}/10^7*{cm}*({orders}*{d}-{ms}*{CF['bem']}+{CF['fixt']}*{CF['bem']}/{CF['bet']}*({orders}*(1-{d})-(1-{ms})*{CF['bet']}))-{ov}"
    put(M,f'B{st}','='+as_('s26',s),N0); put(M,f'B{o}','='+as_('o26',s),N0); put(M,f'B{e}',eb(f'B{st}',f'B{o}','365/4',as_('ov26',s)+'/4'),N0)
    for i,c in enumerate(qc):
        p=L(C0+i-1); y,q=Q[i]
        if i<4: v=[1000,1200,1300,1330][i]; 
        elif mode=='c': v=f"={p}{st}+{as_('cont',s)}" if y==28 else f"={p}{st}"
        elif y==28: v=f"={p}{st}-$F{st}*{as_('close',s)}/4"
        else: v=f"={p}{st}+{as_('gate',s)}"
        put(M,f'{c}{st}',v,N0,'in' if isinstance(v,int) else None)
        put(M,f'{c}{o}','='+as_('ord',s) if i<4 else f"={p}{o}*(1+{as_('og' if mode=='g' else 'ogc',s)})",N0)
        prev=as_('se26',s) if i==0 else f'{p}{st}'
        put(M,f'{c}{e}',eb(f'AVERAGE({prev},{c}{st})',f'{c}{o}','365/4',as_('mov',s)+'/4'),N0)
        put(M,f'{c}{cx}',f"=MAX(0,{c}{st}-{prev})*{as_('sc',s)}",N0)
    MR[s,mode]=(st,o,e,cx); r+=6
for s in SC: mblock(s,'g')
mblock('Base','c')
put(M,f'A{r}','Store counts: 1,000 in June and about 1,200 in September 2026 (p.16); 1,300+ on 28 Dec 2026 (Indian Retailer). Q4 FY27 is our estimate at the current pace.'); M.freeze_panes='C4'
# ---------- Customer
K=sheet('Customer','Customer programme: cost and payoff by feature','₹ crore, base case at full ramp. GMV uplift figures are targets to test in pilots, not forecasts from the case.',[48,16,16,16,18,16,16,50,14])
put(K,'A4','Flipkart GMV estimate (midpoint)'); put(K,'B4',f"={CF['mktlo']}*{CF['share']}",N0)
head(K,6,['Feature','One-off build','Running cost p.a.','GMV uplift','Contribution p.a.','Net gain p.a.','Payback (years)','What it does','Include? (1/0)'])
for i,x in enumerate([('Launch: demand planning by pincode',100,60,.006,'Extends Flipkart\'s own planning system; recommends stock placement to sellers. Freight and stock gains are counted elsewhere'),('Launch: one rewards plan (SuperCoins and Black)',120,40,.005,'One optional login, with consent; measured on repeat orders across apps'),('Launch: one return and refund tracker',20,20,.0005,'One screen for Flipkart, Myntra and Minutes: pickup, refund, replacement. Fewer support calls are not counted'),('Launch: better product details and size help',20,15,.0004,'Brings Myntra\'s existing size tool to Flipkart fashion, with buyer photos. Fewer returns are not counted')],7):
    put(K,f'A{i}',x[0]); put(K,f'B{i}',x[1],N0,'in'); put(K,f'C{i}',x[2],N0,'in'); put(K,f'D{i}',x[3],'0.00%','in')
    put(K,f'E{i}',f"=$B$4*D{i}*{as_('gm','Base')}*{as_('cust','Base')}",N0); put(K,f'F{i}',f'=E{i}-C{i}',N0); put(K,f'G{i}',f'=IF(F{i}>0,B{i}/F{i},"No payback")','0.0'); put(K,f'H{i}',x[4],wrap=True); put(K,f'I{i}',1,'0','in').fill=PatternFill('solid',fgColor='FFFFCC')
put(K,'A11','Total of included features')
for c in 'BCDEF': put(K,f'{c}11',f'=SUMPRODUCT({c}7:{c}10,$I$7:$I$10)','0.00%' if c=='D' else N0)
put(K,'G11','=IF(F11>0,B11/F11,"No payback")','0.0'); total(K,11,1,7)
head(K,13,['Net gain p.a. at full ramp']+SC); put(K,'A14','Included features')
for c,s in zip('BCD',SC): put(K,f'{c}14',f"=$B$4*$D$11*{as_('gm',s)}*{as_('cust',s)}-$C$11",N0)
put(K,'A15','GMV uplift needed to cover running costs (base)'); put(K,'B15',f"=C11/(B4*{as_('gm','Base')})",'0.0%')
head(K,18,['Test for each feature','Extra sales needed','Extra sales assumed'])
for i in range(7,11): put(K,f'A{i+12}',f'=A{i}'); put(K,f'B{i+12}',f"=C{i}/($B$4*{as_('gm','Base')})",'0.00%'); put(K,f'C{i+12}',f'=D{i}','0.00%')
put(K,'A24','Planning and rewards: net gain p.a.'); put(K,'B24','=F7+F8',N0); put(K,'A25','Return tracker and size help: net gain p.a.'); put(K,'B25','=F9+F10',N0)
# ---------- Unit economics
U=sheet('Seller orders','Seller economics: three sample orders','₹ per order. Illustrative orders built from assumptions; commission rates sit inside the ranges on p.5-6. GST left out.',[54]+[14]*6+[48])
head(U,4,['Inputs','Large brand\nnow','Large brand\nproposed','Small seller\nnow','Small seller\nproposed','Tier 2+ value\nnow','Tier 2+ value\nproposed','Note'])
U.row_dimensions[4].height=30
ui=[('Selling price (₹)',(2500,2500,1200,1200,400,400),N0,'Electronics; home and kitchen; fashion'),('Seller product cost',(.8,.8,.68,.68,.62,.62),P,'Assumption'),
('Commission',(.07,.065,.11,.10,0,0),P,'p.5: electronics 5-9%, home 8-14%; fashion zero (p.6)'),('Fixed fee (₹)',(65,60,65,50,18,15),N0,'Gold-tier estimates from a seller site; official card needs a login'),('Collection fee',(.02,.02,.02,.02,.025,.02),P,'p.5: about 2% prepaid, 2-3% cash on delivery'),
('Shipping fee (₹)',(85,80,85,80,55,50),N0,'Seller-site and Amazon Easy Ship rates; not official Flipkart rates'),('Advertising spend, % of sales',(.03,.035,.04,.045,.03,.04),P,'Optional'),('Optional services, % of sales',(0,.0025,0,.01,0,.005),P,'Optional'),('Success fee on extra sales',(0,0,0,0,0,0),P,'Dropped: the case asks us not to rely on more seller charges. Kept at zero so it can be tested'),
('Undelivered and returned orders',(.06,.05,.14,.12,.29,.26),P,'Fashion: 12% undelivered + 17% returned (ClickPost). Moving 20 in 100 orders from cash to prepaid could cut undelivered by about 4, but Meesho saw less in practice, so 3 is used'),('Seller cost per return (₹)',(120,120,100,100,60,60),N0,'Assumption'),('Order volume index',(1,1.01,1,1.04,1,1.03),'0.00','Mid-point of the range that price studies and rival evidence support (tests/growth). Needs a pilot'),
('Flipkart delivery cost (₹)',(95,88,78,74,58,52),N0,'Lower through brand-held stock and shared pickups from nearby sellers'),('Flipkart payment cost',(.01,)*6,P,'Assumption'),('Flipkart cost per return (₹)',(110,110,80,80,55,55),N0,'Assumption'),('Flipkart support and packaging (₹)',(25,25,18,18,12,12),N0,'Assumption'),
('Flipkart-funded discount',(.04,.035,.04,.035,.02,.02),P,'Assumption'),('Cost of optional services, % of their revenue',(.6,)*6,P,'Matches 40% base margin')]
for i,(t,v,f,n) in enumerate(ui,5):
    put(U,f'A{i}',t); put(U,f'H{i}',n)
    for c,x in zip('BCDEFG',v): put(U,f'{c}{i}',x,f,'in')
head(U,24,['Results per shipped order','Large brand\nnow','Large brand\nproposed','Small seller\nnow','Small seller\nproposed','Tier 2+ value\nnow','Tier 2+ value\nproposed','Note']); U.row_dimensions[24].height=30
res=['Mandatory charges (₹)','Optional and success charges (₹)','Total charges as % of delivered sales','Seller profit per order (₹)','Flipkart contribution per order (₹)','Seller profit per 100 current orders (₹)','Flipkart contribution per 100 current orders (₹)','Seller profit per 100 orders if volume does not grow (₹)']
for i,t in enumerate(res,25): put(U,f'A{i}',t)
for c in 'BCDEFG':
    k=f'(1-{c}14)'
    f=[f'={k}*({c}5*({c}7+{c}9)+{c}8+{c}10)',f'={k}*{c}5*({c}11+{c}12+{c}13*(1-1/{c}16))',f'=({c}25+{c}26)/({k}*{c}5)',f'={k}*{c}5*(1-{c}6)-{c}25-{c}26-{c}14*{c}15',
    f'={c}25+{c}26-{c}17-{k}*{c}5*({c}18+{c}21+{c}12*{c}22)-{c}14*{c}19-{c}20',f'={c}28*100*{c}16',f'={c}29*100*{c}16',f'=100*({c}28+{k}*{c}5*{c}13*(1-1/{c}16))']
    for i,x in enumerate(f,25): put(U,f'{c}{i}',x,P if i==27 else (N0 if i>29 else N1))
head(U,34,['Change from now to proposed','Large brand','Small seller','Tier 2+ value'])
for i,(t,x) in enumerate((('Seller profit',30),('Flipkart contribution',31),('Seller profit without volume growth',32)),35):
    put(U,f'A{i}',t+' per 100 current orders (₹)')
    for c,(n,p) in zip('BCD',(('B','C'),('D','E'),('F','G'))): put(U,f'{c}{i}',f'={p}{x}-{n}{x}' if x!=32 else f'={p}32-{n}30',N0)
U.freeze_panes='B5'
# ---------- EBITDA
E=sheet('EBITDA','EBITDA path by quarter','₹ crore. Each line is the change from an average FY26 quarter. Seasonality is ignored, so read quarters as run-rates.',[50,13]+[10]*16)
r=4; ER={}; LV=['Advertising, after reinvestment','Marketplace and logistics growth','Zero-commission fashion','Optional seller services','Freight productivity','Overhead savings','Cleartrip','super.money','Myntra','Minutes','Customer programme','Delivery GST absorbed','Cost inflation and contingency']
for s in SC:
    head(E,r,[s,'FY26 avg']+ql); ad,co=r+1,r+2
    put(E,f'A{ad}','Advertising revenue'); put(E,f'A{co}','Marketplace + logistics revenue')
    put(E,f'B{ad}',f"={CF['ads']}/4",N0); put(E,f'B{co}',f"={CF['core']}/4",N0); b=r+3
    put(E,f'A{b}','FY26 average quarter EBITDA'); first=b+1
    for j,t in enumerate(LV): put(E,f'A{first+j}',t)
    tot=first+len(LV); put(E,f'A{tot}','EBITDA'); put(E,f'A{tot+1}','Annualised run-rate'); put(E,f'A{tot+2}','Annualised, before stock option cost'); put(E,f'B{tot+2}',f"=B{tot+1}+{CF['esopc']}",N0); put(E,f'B{tot}',f"={CF['ebitda']}/4",N0); put(E,f'B{tot+1}',f'=B{tot}*4',N0)
    for i,c in enumerate(qc):
        p=L(C0+i-1); y,q=Q[i]
        for row,k in ((ad,'ads'),(co,'core')):
            g=as_(f'{k}{y}',s)
            put(E,f'{c}{row}',f"=$B{row}*(1+{g})^(2.5/4)" if i==0 else f"={p}{row}*(1+{g})^(1/4)",N0)
        put(E,f'{c}{b}',f'=$B{tot}',N0)
        fy=(i+1)/4
        em=MR[s,'g'][2]
        fs=[f"=({c}{ad}-$B{ad})*{as_('adf',s)}*(1-{as_('reinv',s)})",f"=({c}{co}-$B{co})*{as_('corem',s)}",
        f"=-{CF['mkt']}/4*{as_('comm',s)}*{0 if i<1 else 1}",f"={CF['core']}/4*{as_('serv',s)}*{as_('servm',s)}*{ramp(i,5,6)}",
        f"={CF['freight']}/4*(1-(1-{as_('frt',s)})^{max(0,(i-3)/4)})",f"={as_('ovh',s)}/4*{ramp(i,4,4)}",f"={CF['clear']}/4*{as_('clr',s)}*{ramp(i,6,4)}",
        f"={CF['smkt']}/4*{as_('sup',s)}*{ramp(i,4,4)}",f"={CF['myn']}/4*{as_('mynf',s)}*{ramp(i,4,8)}",f"=Minutes!{c}{em}-Minutes!$B{em}",
        f"=Customer!${dict(zip(SC,'BCD'))[s]}$14/4*{ramp(i,5,6)}",f"=-{as_('gstabs',s)}/4*{[0,0,2/3,1][i] if i<4 else 1}",f"=-{as_('infl',s)}/4*{fy}"]
        for j,f in enumerate(fs): put(E,f'{c}{first+j}',f,N0)
        put(E,f'{c}{tot}',f'=SUM({c}{b}:{c}{tot-1})',N0); put(E,f'{c}{tot+1}',f'={c}{tot}*4',N0); put(E,f'{c}{tot+2}',f"={c}{tot+1}+{CF['esopc']}",N0)
    total(E,tot,1,18); ER[s]=(first,tot,r); r=tot+5
E.freeze_panes='C4'
F_=wb['Seller orders']; head(F_,39,['If order volume does not grow','Large brand\nnow','Large brand\nproposed','Small seller\nnow','Small seller\nproposed','Tier 2+ value\nnow','Tier 2+ value\nproposed'])
put(F_,'A40','Flipkart contribution per order, no volume growth (₹)')
for c in 'BCDEFG': put(F_,f'{c}40',f'={c}29-(1-{c}14)*{c}5*{c}13*(1-1/{c}16)',N1)
# ---------- Cash
D=sheet('Cash and debt','Cash and debt','₹ crore, annual. Debt fills any gap unless equity is entered. The last block is the recommended plan, with equity sized to hold debt at its FY27 level.',[52,14,14,14,14,14]); r=4; DR={}
lab=['EBITDA','Stock option cost added back (non-cash)','Working capital and other','Finance costs','Capex excluding Minutes','Minutes store setup','Customer programme build','Employee stock buybacks','GST exposure paid','Minority stakes sold','Ekart stake sale','New equity','Cash flow before new debt','Closing debt','Closing cash']
for key in SC+['Plan']:
    s='Base' if key=='Plan' else key
    head(D,r,['Recommended plan: base case with equity' if key=='Plan' else key+': no new equity','FY26','FY27','FY28','FY29','FY30']); h=r
    for j,t in enumerate(lab,1): put(D,f'A{h+j}',t)
    for j,k in ((1,'ebitda'),(2,'esopc'),(14,'debt'),(15,'cash')): put(D,f'B{h+j}','='+CF[k],N0)
    put(D,f'B{h+3}',f"=-({CF['cfo']}+{CF['ebitda']}+{CF['esopc']})",N0); put(D,f'B{h+4}','=-'+CF['fin'],N0)
    for n,c in enumerate('CDEF'):
        a1,a2=qc[4*n],qc[4*n+3]; p='BCDE'[n]; t=ER[s][1]; cx=MR[s,'g'][3]
        eq=f"=MAX(0,-SUM({c}{h+1}:{c}{h+11})-({p}{h+15}-{as_('mincash',s)}))" if key=='Plan' and n>0 else 0
        v=[f'=SUM(EBITDA!{a1}{t}:{a2}{t})','='+CF['esopc'],'=-'+as_(f'wc{27+n}',s),f"=-{p}{h+14}*{as_('rate',s)}",'=-'+as_('capex',s),f'=-SUM(Minutes!{a1}{cx}:{a2}{cx})',
        '=-Customer!$B$11' if n==1 else 0,'=-'+as_('esop',s),f"=-{CF['gst']}*{as_('gsth',s)}" if n==1 else 0,'='+as_('stk',s) if n==0 else 0,f"={CF['ekrev']}*{as_('ekm',s)}*{as_('eks',s)}" if n==3 else 0,eq,
        f'=SUM({c}{h+1}:{c}{h+12})',f"=MAX(0,{p}{h+14}-{c}{h+13}-{p}{h+15}+{as_('mincash',s)})",f'={p}{h+15}+{c}{h+13}+{c}{h+14}-{p}{h+14}']
        for j,x in enumerate(v,1):
            z=put(D,f'{c}{h+j}',x,N0,'in' if j==12 and x==0 else None)
            if j==12 and x==0: z.fill=PatternFill('solid',fgColor='FFFFCC')
    total(D,h+13,1,6); total(D,h+14,1,6); DR[key]=h; r=h+18
D.freeze_panes='B4'
b='Base'; t=ER[b][1]; h=DR[b]; hp=DR['Plan']; q12=qc[11]
# ---------- Scorecard
G=sheet('Scorecard','Portfolio scorecard','Scores 1 (weak) to 5 (strong) are our judgement, tied to the evidence shown. Two weight sets test whether the ranking holds.',[24]+[14]*5+[14,14,10,10,70])
head(G,4,['Weights','Cash flow','Synergy','Capital light','Return on capital','Low risk'])
for i,(n,w_) in enumerate((('Our weights',(.30,.25,.20,.15,.10)),('Return-led test',(.25,.20,.15,.30,.10))),5):
    put(G,f'A{i}',n)
    for c,x in zip('BCDEF',w_): put(G,f'{c}{i}',x,P,'in')
head(G,8,['Business','Cash flow','Synergy','Capital light','Return on capital','Low risk','Our score','Test score','Rank','Test rank','Evidence'])
biz=[('Marketplace and ads',(3,5,4,5,3),'Ads up 31% to 9,597; group anchor; commission waiver squeezes fees'),('Ekart',(3,5,2,3,3),'Loss 26, but about 444 without other income; carries 85-90% of deliveries'),('Myntra',(2,4,3,3,3),'EBITDA loss narrowed 536 to 435; ads up 35%; spends 2,326 on ads'),('Minutes',(1,4,1,3,2),'Orders up 4x; heavy setup and overhead; FDI scrutiny'),('super.money',(2,2,4,2,2),'Revenue tripled to 292; marketing 341; 1.6% of UPI volume'),('Cleartrip',(1,2,2,1,2),'EBITDA loss 640 on revenue 198; discounts 897; relies on parent loans')]
for i,(n,sc_,e) in enumerate(biz,9):
    put(G,f'A{i}',n); put(G,f'K{i}',e,wrap=True)
    for c,x in zip('BCDEF',sc_): put(G,f'{c}{i}',x,'0','in')
    put(G,f'G{i}',f'=SUMPRODUCT(B{i}:F{i},$B$5:$F$5)','0.0'); put(G,f'H{i}',f'=SUMPRODUCT(B{i}:F{i},$B$6:$F$6)','0.0'); put(G,f'I{i}',f'=RANK(G{i},$G$9:$G$14)','0'); put(G,f'J{i}',f'=RANK(H{i},$H$9:$H$14)','0')
# ---------- Checks
X=sheet('Checks','Checks','Tests that the model adds up and that its core assumptions fit FY26.',[72,16,16,16,14]); head(X,4,['Check','Model','Compare with','Difference','Result'])
ch=[('FY26 backcast with base margins vs actual EBITDA improvement (within 20%)',f"=({CF['ads']}-{CF['ads25']})*{as_('adf',b)}*(1-{as_('reinv',b)})+({CF['core']}-{CF['core25']})*{as_('corem',b)}-{as_('infl',b)}",f"={CF['ebitda']}-{CF['ebitda25']}",323),
('Finance cost over average FY26 debt vs downside rate (%)',f"={CF['fin']}/AVERAGE({CF['debt']},{CF['debt25']})*100",f"={as_('rate','Downside')}*100",.2),
('Base bridge on Summary adds to the Q4 FY29 run-rate','=SUM(Summary!B30:B43)',f'=EBITDA!{q12}{t+1}',.5),
('Plan: highest FY28-FY30 debt equals FY27 debt',f"=MAX('Cash and debt'!D{hp+14}:F{hp+14})",f"='Cash and debt'!C{hp+14}",.5),
('Base debt change equals cash shortfall plus change in cash',f"='Cash and debt'!F{h+14}-'Cash and debt'!B{h+14}",f"=-SUM('Cash and debt'!C{h+13}:F{h+13})+'Cash and debt'!F{h+15}-'Cash and debt'!B{h+15}",.5),
('FY26 EBITDA, stock option cost and other outflow equal cash used in operations',f"=SUM('Cash and debt'!B{h+1}:B{h+3})",f"=-{CF['cfo']}",.5),
('Bridge lines add to the change from FY26 before stock option cost','=SUM(Summary!B31:B43)',f"=Summary!B45-({CF['ebitda']}+{CF['esopc']})",.5),
('Minutes: store profit at the network breakeven equals central overhead (₹ crore)',f"=Minutes!N{MR[b,'g'][0]}*365/10^7*(Minutes!B13*(Minutes!B5*{CF['mdem']}+Minutes!B8*(1-{CF['mdem']}))-({as_('mshare',b)}*Minutes!B6+(1-{as_('mshare',b)})*Minutes!B7))",'='+as_('mov',b),.5),
('Seller orders: seller profit, charges, product cost and return cost add to delivered sales (₹, six orders)',"=SUMPRODUCT('Seller orders'!B28:G28+'Seller orders'!B25:G25+'Seller orders'!B26:G26+(1-'Seller orders'!B14:G14)*'Seller orders'!B5:G5*'Seller orders'!B6:G6+'Seller orders'!B14:G14*'Seller orders'!B15:G15)","=SUMPRODUCT((1-'Seller orders'!B14:G14)*'Seller orders'!B5:G5)",.01),
('Plan: all cash in less all cash out, FY28-FY30, equals change in cash less change in debt',f"=SUM('Cash and debt'!D{hp+1}:F{hp+12})",f"=('Cash and debt'!F{hp+15}-'Cash and debt'!C{hp+15})-('Cash and debt'!F{hp+14}-'Cash and debt'!C{hp+14})",.5),
('Plan: equity plus interest saved equals the fall in FY30 debt',f"=SUM('Cash and debt'!D{hp+12}:F{hp+12})+SUM('Cash and debt'!D{hp+4}:F{hp+4})-SUM('Cash and debt'!D{h+4}:F{h+4})",f"='Cash and debt'!F{h+14}-'Cash and debt'!F{hp+14}",.5),
('Lowest year-end cash in any scenario equals the minimum cash held',"=MIN("+",".join(f"'Cash and debt'!C{DR[k]+15}:F{DR[k]+15}" for k in SC+['Plan'])+")",'='+as_('mincash',b),.5)]
for i,(q,m,c,tol) in enumerate(ch,5):
    put(X,f'A{i}',q,wrap=True); put(X,f'B{i}',m,N1); put(X,f'C{i}',c,N1); put(X,f'D{i}',f'=B{i}-C{i}',N1); put(X,f'E{i}',f'=IF(ABS(D{i})<={tol},"OK","REVIEW")')
# ---------- Summary
head(S,4,['Headline results']+SC)
def fb(off): return lambda s:f"=IFERROR(INDEX(EBITDA!$C${ER[s][2]}:$R${ER[s][2]},MATCH(TRUE,INDEX(EBITDA!$C${ER[s][1]+off}:$R${ER[s][1]+off}>=0,0),0)),\"After FY30\")"
lines=[('Breakeven quarter, before stock option cost',fb(2),None),('Breakeven quarter, after stock option cost',fb(1),None)]
for y,n in ((27,3),(28,7),(29,11),(30,15)): lines.append((f'Run-rate before stock option cost, Q4 FY{y}',lambda s,n=n:f'=EBITDA!{qc[n]}{ER[s][1]+2}',N0))
for y,n in ((27,3),(28,7),(29,11),(30,15)): lines.append((f'Run-rate after stock option cost, Q4 FY{y}',lambda s,n=n:f'=EBITDA!{qc[n]}{ER[s][1]+1}',N0))
lines+=[('Closing debt, FY27',lambda s:f"='Cash and debt'!C{DR[s]+14}",N0),('Peak year-end debt with no equity',lambda s:f"=MAX('Cash and debt'!C{DR[s]+14}:F{DR[s]+14})",N0)]
for i,(t_,f,n) in enumerate(lines,5):
    put(S,f'A{i}',t_)
    for c,s in zip('BCD',SC): put(S,f'{c}{i}',f(s),n).alignment=Alignment(horizontal='right')
put(S,'A18','Recommended plan (base)',bold=True)
for i,(y,c) in enumerate(zip((28,29,30),'DEF'),19): put(S,f'A{i}',f'Walmart equity needed, FY{y}'); put(S,f'B{i}',f"='Cash and debt'!{c}{hp+12}",N0)
put(S,'A22','Total equity, FY28-FY30'); put(S,'B22','=SUM(B19:B21)',N0); total(S,22,1,2)
g,cn=MR[b,'g'],MR[b,'c']; a1,a2=qc[4],qc[15]
put(S,'A24','Minutes: EBITDA gain from gating vs resuming 100 stores a month'); put(S,'B24',f'=SUM(Minutes!{a1}{g[2]}:{a2}{g[2]})-SUM(Minutes!{a1}{cn[2]}:{a2}{cn[2]})',N0)
put(S,'A25','Minutes: setup spending avoided, FY28-FY30'); put(S,'B25',f'=SUM(Minutes!{a1}{cn[3]}:{a2}{cn[3]})-SUM(Minutes!{a1}{g[3]}:{a2}{g[3]})',N0)
put(S,'A26','All model checks pass?'); put(S,'B26','=IF(COUNTIF(Checks!E5:E16,"OK")=12,"Yes","Review Checks sheet")').alignment=Alignment(horizontal='right')
head(S,29,['Base bridge to Q4 FY29 run-rate','₹ crore p.a.','Downside effect','Upside effect']); put(S,'A30','FY26 EBITDA'); put(S,'B30','='+CF['ebitda'],N0)
for j,tx in enumerate(LV):
    i=31+j; put(S,f'A{i}',tx); put(S,f'B{i}',f'=EBITDA!{q12}{ER[b][0]+j}*4',N0)
    for c,s in (('C','Downside'),('D','Upside')): put(S,f'{c}{i}',f'=(EBITDA!{q12}{ER[s][0]+j}-EBITDA!{q12}{ER[b][0]+j})*4',N0)
put(S,'A44','Q4 FY29 run-rate after stock option cost'); put(S,'A45','Q4 FY29 run-rate before stock option cost')
for c in 'BCD':
    put(S,f'{c}44','=SUM(B30:B43)' if c=='B' else f'=$B44+SUM({c}31:{c}43)',N0); put(S,f'{c}45',f"={c}44+{CF['esopc']}",N0)
total(S,44,1,4)
head(S,49,['Chart data: run-rate before stock option cost']+SC)
for i,c in enumerate(qc):
    put(S,f'A{50+i}',ql[i])
    for k,s in zip('BCD',SC): put(S,f'{k}{50+i}',f'=EBITDA!{c}{ER[s][1]+2}',N0)
head(S,68,['Chart data: closing debt','Base, no equity','Recommended plan'])
for i,(y,c) in enumerate(zip(('FY26','FY27','FY28','FY29','FY30'),'BCDEF')):
    put(S,f'A{69+i}',y); put(S,f'B{69+i}',f"='Cash and debt'!{c}{h+14}",N0); put(S,f'C{69+i}',f"='Cash and debt'!{c}{hp+14}",N0)
def chart(ch,title,r1,r2,at,mc):
    ch.title=title; ch.add_data(Reference(S,min_col=2,max_col=mc,min_row=r1,max_row=r2),titles_from_data=True); ch.set_categories(Reference(S,min_col=1,min_row=r1+1,max_row=r2))
    ch.height=9; ch.width=20; ch.roundedCorners=False; ch.title.overlay=False; ch.legend.position='b'; ch.legend.overlay=False; ch.x_axis.delete=False; ch.y_axis.delete=False; ch.x_axis.tickLblPos='low'; ch.y_axis.number_format='#,##0'
    for se,col in zip(ch.series,('9DB2C6',NAVY,'1FB8DA')):
        if isinstance(ch,LineChart): se.graphicalProperties.line.solidFill=col; se.graphicalProperties.line.width=28000; se.smooth=False
        else: se.graphicalProperties.solidFill=col
    S.add_chart(ch,at)
chart(LineChart(),'EBITDA run-rate before stock option cost (₹ crore)',49,65,'F4',4); chart(BarChart(),'Year-end debt (₹ crore)',68,73,'F24',3)
S.column_dimensions['A'].width=66; S.column_dimensions['F'].width=100
# ---------- Reconciliation (live)
Z=sheet('Reconciliation','How the main numbers tie together','₹ crore unless stated. Live formulas. Each block ends in a check.',[78,18,60]); r=4
def rec(title,rows,chk):
    global r
    head(Z,r,[title,'Value','Working']); a0=r+1; at={}
    for k,t_,f,note in rows:
        r+=1; at[k]=f'B{r}'; put(Z,f'A{r}',t_); put(Z,f'B{r}',f.format(**at),N0 if k!='mix' else N0); put(Z,f'C{r}',note)
    r+=1; put(Z,f'A{r}','Check',bold=True); put(Z,f'B{r}',f'=IF(ABS({chk.format(**at)})<0.5,"OK","REVIEW")').alignment=Alignment(horizontal='right'); r+=3
sm=lambda i:f'Summary!B{i}'
rec('Portfolio gains to the EBITDA bridge, Q4 FY29 run-rate',[('m','Marketplace and ads','=SUM(Summary!B31:B34)','Ads, core growth and seller services, less the fashion waiver'),('e','Ekart','='+sm(35),'Freight productivity'),('p','Cleartrip, super.money and Myntra','=SUM(Summary!B37:B39)','The three portfolio fixes'),('n','Minutes','='+sm(40),''),('g','Group overhead and customer programme',f'={sm(36)}+{sm(41)}','Not assigned to a business'),('h','Delivery GST and inflation',f'={sm(42)}+{sm(43)}','Headwinds'),('t','Total change from FY26','=SUM({m}:{h})',''),('a','FY26 EBITDA before stock option cost',f"={CF['ebitda']}+{CF['esopc']}",''),('z','Q4 FY29 run-rate before stock option cost','={a}+{t}','')],'{z}-'+sm(45))
cd=lambda c,i:f"'Cash and debt'!{c}{i}"
rec('FY30 debt without equity to FY30 debt in the plan',[('d','FY30 debt with no new equity','='+cd('F',h+14),''),('q','Less: equity received','=-'+sm(22),'Replaces borrowing for interest, investment and working capital'),('i','Less: interest saved, FY28-FY30',f"=SUM({cd('C',h+4)}:F{h+4})-SUM({cd('C',hp+4)}:F{hp+4})",'Lower opening debt each year'),('z','FY30 debt in the recommended plan','={d}+{q}+{i}','')],'{z}-'+cd('F',hp+14))
rec('Minutes setup spending avoided',[('o','Openings if 100 a month resume in FY28','=12*100','Stores'),('g','Openings allowed by our gates, FY28-FY30',f"=SUM(Minutes!{a1}{g[3]}:{a2}{g[3]})/{as_('sc','Base')}",'Stores: none in FY28, then 10 a month'),('v','Openings avoided','={o}-{g}','Stores'),('c','Setup cost per store',f"={as_('sc','Base')}",'₹ crore, base; the case says up to 2.5'),('z','Setup spending avoided','={v}*{c}','')],'{z}-'+sm(25))
rec('Orders a day for the average store to break even, before central overhead',[('w','Metro share of stores (%)',f"={as_('mshare','Base')}*100",'Our assumption'),('b','Metro breakeven','='+CF['bem'],'p.17'),('u','Tier 2 breakeven','='+CF['bet'],'p.17'),('z','Weighted breakeven','={w}/100*{b}+(1-{w}/100)*{u}','')],'{z}-Minutes!B11')
rec('Sources and uses of cash in the plan, FY28-FY30',[('e','Source: operating earnings before stock option cost',f"=SUM({cd('D',hp+1)}:F{hp+2})",'Negative in FY28, positive in FY29 and FY30'),('q','Source: Walmart equity','='+sm(22),''),('k','Source: Ekart stake sale','='+cd('F',hp+11),'Also in the no-equity case, so it is not part of the debt difference'),('i','Use: interest',f"=-SUM({cd('D',hp+4)}:F{hp+4})",''),('c','Use: capital spending outside Minutes',f"=-SUM({cd('D',hp+5)}:F{hp+5})",''),('w','Use: working capital and other',f"=-SUM({cd('D',hp+3)}:F{hp+3})",''),('n','Use: Minutes setup, customer build and staff buybacks',f"=-SUM({cd('D',hp+6)}:F{hp+8})",''),('r','Use: debt repaid',f"={cd('C',hp+14)}-{cd('F',hp+14)}",''),('u','Sources less uses','={e}+{q}+{k}-{i}-{c}-{w}-{n}-{r}','')],'{u}')
rec('Minutes in Q4 FY29, annualised',[('s','Average stores in the quarter',f"=AVERAGE(Minutes!M{g[0]},Minutes!N{g[0]})",'Average of opening and closing stores'),('o','Orders per store per day',f"=Minutes!N{g[1]}",'900 in FY27, growing 5% a quarter from FY28'),('m','Average contribution per order (₹)',f"=Minutes!B5*{CF['mdem']}+Minutes!B8*(1-{CF['mdem']})",'Before store fixed costs'),('x','Fixed cost per store per day (₹)',f"={as_('mshare','Base')}*Minutes!B6+(1-{as_('mshare','Base')})*Minutes!B7",'45% metro stores'),('p','Profit from stores before central overhead','={s}*365*({o}*{m}-{x})/10^7',''),('v','Central overhead','='+as_('mov','Base'),''),('l','Minutes EBITDA','={p}-{v}','')],f'{{l}}-Minutes!N{g[2]}*4')
rec('Working capital and other cash outflow',[('f','FY26 outflow',f"=-{cd('B',h+3)}",'p.13, once stock option cost is taken out'),('b','Of which: goods bought above goods expensed',f"={CF['purch']}-{CF['cogs']}",'Looks like a stock build-up; from press reports of filings'),('o','Everything else','={f}-{b}','Payment timing and other items'),('y','Our FY28 assumption','='+as_('wc28','Base'),'Close to everything else: assumes the stock build-up stops'),('z','Our FY29 and FY30 assumption','='+as_('wc29','Base'),'Needs about 550 more from pincode planning and faster collections; unproven')],'{f}-{b}-{o}')
# ---------- Test results (static output of tests/*.py; everything else in this file is live)
import json,os
if os.path.exists('tests/stress/results.json') and os.path.exists('tests/mc/results.json'):
    st=json.load(open('tests/stress/results.json',encoding='utf-8')); mcr=json.load(open('tests/mc/results.json',encoding='utf-8'))
    T_=sheet('Stress tests','Ablation and stress tests','STATIC results from a Python copy of this model that matches it cell for cell. They do not update if you change inputs. ₹ crore; run-rates before stock option cost.',[70,18,18,20,20]); r=4
    def block(t,rows,hd):
        global r
        head(T_,r,[t]+hd)
        for q in rows:
            r+=1
            for c,x in zip('ABCDE',q): put(T_,f'{c}{r}',x,N0 if not isinstance(x,str) else None).alignment=Alignment(horizontal='left' if c=='A' else 'right')
        r+=3
    H_=['Breakeven','Q4 FY29 run-rate','Equity to hold debt','Peak debt, no equity']; rw=lambda n,v:(n,v['breakeven'],v['q4fy29'],v['equity'],v['peak_debt_no_equity'])
    block('Groups of levers (ablation)',[rw('Full plan',st['base'])]+[rw(k[0].upper()+k[1:],v) for k,v in st['ablation']['groups'].items()],H_)
    block('Remove one lever',[rw('Without '+k,v) for k,v in st['ablation']['remove_one'].items()],H_)
    block('Named shocks',[rw(k,v) for k,v in st['scenarios'].items()],H_)
    block('Management actions delayed (about 100 store openings a quarter while waiting)',[rw(k.split(',')[0].replace('Q',' quarter(s)'),v) for k,v in st['slippage'].items() if 'about 100' in k],H_)
    block('One input at a time: change in Q4 FY29 run-rate',[(A[f'A{AS[k]}'].value if k in AS else k,v['Downside']['d_q4fy29'],v['Upside']['d_q4fy29'],v['Downside']['d_equity'],v['Upside']['d_equity']) for k,v in list(st['tornado'].items())[:20]],['Downside','Upside','Equity, downside','Equity, upside'])
    V_=sheet('Monte Carlo','Monte Carlo simulation','STATIC results, 200,000 draws per case. Downside and Upside inputs are read as 10th and 90th percentiles (PERT); the headline case adds correlated inputs and a 25% chance of a GST bill.',[62,16,16,16,16]); r=4
    cs=[('Min/max ranges','A minmax PERT'),('P10/P90 ranges','B P10/P90 PERT'),('Plus uncertain facts','C B+uncertain facts'),('Headline: plus correlation','D C+correlation')]; cv=[mcr['cases'][k] for _,k in cs]
    head(V_,r,['Result']+[a_ for a_,_ in cs]); V_.row_dimensions[4].height=30
    for lb,fn,fm in [(f'Breakeven by {q}, before stock option cost',lambda c,q=q:c['p_before'][q],P) for q in ('Q4 FY28','Q2 FY29','Q4 FY29','Q4 FY30')]+[(f'Breakeven by {q}, after stock option cost',lambda c,q=q:c['p_after'][q],P) for q in ('Q4 FY29','Q4 FY30')]+[(f'Q4 FY29 run-rate, {p}',lambda c,i=i:c['rr'][i],N0) for i,p in enumerate(('P10','P50','P90'))]+[(f'Equity needed, {p}',lambda c,i=i:c['equity'][i],N0) for i,p in enumerate(('P10','P50','P90'))]+[('Equity needed for 80% confidence',lambda c:c['equity_p80'],N0),('Chance that the base-case equity is enough',lambda c:c['p_11100_enough'],P),('Peak debt with no equity, P50',lambda c:c['peak_debt'][1],N0)]:
        r+=1; put(V_,f'A{r}',lb)
        for c,x in zip('BCDE',cv): put(V_,f'{c}{r}',fn(x),fm)
    r+=3
    for nm in ('Q4 FY29 run-rate','Total equity'):
        head(V_,r,[f'Biggest drivers of {nm} (Sobol)','First order','Total order'])
        rowsb=[(v['input'],v) for v in mcr['sobol'][nm]['top'][:10]]
        for k,v in rowsb:
            r+=1; put(V_,f'A{r}',A[f'A{AS[k]}'].value if k in AS else {'gsth':'GST bill arrives'}.get(k,k)); put(V_,f'B{r}',v['S1'],'0.00'); put(V_,f'C{r}',v['ST'],'0.00')
        r+=3
if os.path.exists('tests/growth/results.json') and os.path.exists('tests/downside.json'):
    gj=json.load(open('tests/growth/results.json',encoding='utf-8')); dj=json.load(open('tests/downside.json')); ej=json.load(open('tests/evidence.json'))
    Y_=sheet('Rivals and downside','Seller rollout, rival reactions and downside response','STATIC results from tests/growth, tests/evidence_tests.py and tests/downside_response.py. ₹ crore. Ranges rest on assumed segment mix, pass-through and demand response.',[70,18,18,18,22]); r=4
    def blk(hd,rows):
        global r
        head(Y_,r,hd); Y_.row_dimensions[r].height=30
        for q in rows:
            r+=1
            for c,x in zip('ABCDE',q): put(Y_,f'{c}{r}',x,None if isinstance(x,str) else N0).alignment=Alignment(horizontal='left' if c=='A' else 'right')
        r+=3
    al=gj['segments_full_rollout_fy30_volumes']; q_=al['All segments']
    blk(['Fee cuts for every seller, FY30 volumes','P10','P50','P90'],[(n_,*q_[k]['p10_50_90']) for n_,k in (('Fee cuts alone','fee_only'),('Plus extra orders and ads','core'),('Plus fewer returns and smaller discounts','package'))]+[(f'{x}: fee cuts, extra orders and ads',*al[x]['core_net']) for x in list(al)[:3]])
    en=gj['engine']; f_=lambda n_,v:(n_,v['breakeven_p50_path'],v['q4fy29'][1],v['equity'][1])
    blk(['Effect on the plan of the fee cuts, extra orders and ads','Breakeven','Q4 FY29 run-rate','Equity'],[('Plan as it stands',gj['base_plan']['breakeven'],gj['base_plan']['q4fy29'],gj['base_plan']['equity']),f_('5% pilot only',en['pilot_only_5pct_core'])]+[f_('Full rollout: '+k.lower(),en[k]['core']) for k in ('No reaction','Matching','Undercutting')])
    blk(['Flipkart payoff a year at FY29 volumes (median)','Rivals hold','Rivals match','Rivals undercut'],[(m_,*[gj['payoff_matrix_fy29_core'][f'{m_} / {x}']['Flipkart'][1] for x in ('Hold','Match','Undercut')]) for m_ in ('Hold','Selective','Across the board')])
    blk(['Tests prompted by rivals\' figures','Breakeven','Q4 FY29 run-rate','Q4 FY30 run-rate','Equity'],[(k,v['breakeven'],v['q4fy29'],v['q4fy30'],v['equity']) for k,v in ej.items()])
    cj=json.load(open('tests/customer.json')); blk(['Customer programme: is anything counted twice?','Breakeven','Q4 FY29 run-rate','Q4 FY30 run-rate','Equity'],[(k,v['breakeven'],v['q4fy29'],v['q4fy30'],v['equity']) for k,v in cj.items() if isinstance(v,dict)])
    kj=json.load(open('tests/committee.json'))
    blk(['Keep or leave Minutes (base case)','Breakeven','Q4 FY29 run-rate','Equity','Cash rate as FY30 ends'],[(k,v['breakeven'],v['q4fy29'],v['equity'],v['exit_cash']) for k,v in kj['leave'].items()])
    blk(['Funding milestones in the simulation','Share of cases','Breakeven by Q4 FY29','Equity, middle case','Equity, 80% of cases'],[(a_,f'{x_:.0%}',f'{y_:.0%}',*z_) for a_,x_,y_,z_ in (('Both milestones met',kj['both'],kj['be_q4fy29_if_pass'],kj['need_if_both_pass']),('At least one missed',1-kj['both'],kj['be_q4fy29_if_missed'],kj['need_if_missed']))])
    tj=json.load(open('tests/team.json'))
    blk(['If Walmart pays less (base case)','Equity paid','FY30 debt','FY30 interest','Highest debt'],[(k,v['paid'],v['debt30'],v['interest30'],v['peak']) for k,v in tj['walmart'].items()])
    blk(['Self-help steps if Walmart says no, added one by one','Breakeven','Q4 FY29 run-rate','Cash gap left'],[(k,v['breakeven'],v['q4fy29'],v['equity']) for k,v in tj['selfhelp'].items()])
    blk(['Portfolio choices tested','Breakeven','Q4 FY29 run-rate','Equity'],[(k,v['breakeven'],v['q4fy29'],v['equity']) for k,v in tj['choices'].items()])
    blk(['Promise rule for every seller, loan guarantee, and two shocks together','Breakeven','Q4 FY29 run-rate','Equity'],[(k,v['breakeven'],v['q4fy29'],v['equity']) for k,v in tj['proof'].items()])
    nm={'none':'Downside with no response','+stores':'Stop openings and close 15% more stores','+cleartrip':'Faster Cleartrip exit','+reinvest':'Cut ad reinvestment from 40% to 30%','+overhead':'Raise overhead savings from 200 to 400','+capex':'Cut other capital spending 15%, then 30%','+buyback':'Halve staff buybacks from FY29','+exit':'Hand over or close Minutes (replaces the store step)'}
    blk(['Downside response, cumulative, starting Q3 FY28','Q4 FY29 run-rate','Q4 FY30 run-rate','FY30 debt, no equity','Equity to hold debt'],[(nm[k],v['rr29'],v['rr30'],v['debt30'],v['equity']) for k,v in dj['downside'].items()])
if os.path.exists('tests/mc/results.json') and 'stamp' in mcr:
    sp=mcr['stamp']; cond=','.join(f"ABS(Summary!{c}13+{CF['esopc']}-{sp[k]['rr']!r})<1,ABS('Cash and debt'!F{DR[k]+14}-{sp[k]['debt']!r})<1" for c,k in zip('BCD',SC))
    for nm in ('Stress tests','Monte Carlo','Rivals and downside'):
        put(wb[nm],'A3',f'=IF(AND({cond}),"Status: results match the current inputs","Status: OUT OF DATE. Inputs changed since these tests ran; rerun the scripts")',bold=True)
    H_=sheet('Simulation method','How the simulation works','Everything needed to repeat it. Script: tests/mc/mc.py. Ranges and links are team judgement, so results are model-implied, not measured, probabilities.',[62,16,16,16,18,60]); r=4
    head(H_,r,['Setting','Value'])
    for a_,b_ in (('Draws',mcr['draws']),('Random seed',mcr['seed']),('Shape of each input','PERT'),('Chance that a GST bill arrives',mcr['gst_probability']),('Size of a GST bill if it arrives (₹ crore)','1,500-2,000'),('Cash rule','Never below 4,000'),('Debt rule: fills any cash gap','No lender limit'),('Largest gap between the script and this workbook (₹ crore)',0)):
        r+=1; put(H_,f'A{r}',a_); put(H_,f'B{r}',b_,P if a_.startswith('Chance') else '0' if a_=='Random seed' else N0).alignment=Alignment(horizontal='right')
    r+=3; head(H_,r,['Strength of the link between ad growth, ad margin and ad reinvestment','By Q2 FY29','By Q4 FY29','Run-rate P10','Equity for 80%'])
    for k,v in mcr['ad_link_test'].items():
        r+=1; put(H_,f'A{r}',f'{k}'+(' (used)' if k=='0.4' else ' (independent)' if k=='0.0' else ''))
        for c,x,fm in zip('BCDE',(v['P before Q2 FY29'],v['P before Q4 FY29'],v['rr P10'],v['equity P80']),(P,P,N0,N0)): put(H_,f'{c}{r}',x,fm)
    r+=3; head(H_,r,['Strength of all links together (1.0 is used)','By Q2 FY29','By Q4 FY29','Run-rate P10','Equity for 80%'])
    for k,v in mcr['correlation']['strength'].items():
        r+=1; put(H_,f'A{r}',k)
        for c,x,fm in zip('BCDE',(v['P before Q2 FY29'],v['P before Q4 FY29'],v['rr P10'],v['equity P80']),(P,P,N0,N0)): put(H_,f'{c}{r}',x,fm)
    lb={'esopg':'Yearly growth in stock option cost','s26':'FY26 average Minutes stores','se26':'Minutes stores at end FY26','o26':'FY26 Minutes orders per store','esop':'Employee stock buybacks','bem':'Metro store breakeven','bet':'Tier 2 store breakeven','fixt':'Tier 2 fixed cost vs metro','mdem':'Metro share of Minutes demand','share':'Flipkart share of the market','gsth':'GST bill arrives','gstamt':'Size of GST bill'}; nmx=lambda k:lb.get(k) or A[f'A{AS[k]}'].value
    r+=3; head(H_,r,['Input','P10','Most likely','P90','Range source'])
    for k,v in mcr['inputs'].items():
        r+=1; put(H_,f'A{r}',nmx(k)); fm='0.0%;-0.0%;0.0%' if max(map(abs,v['low_mode_high']))<1 else '#,##0.0'
        for c,x in zip('BCD',v['low_mode_high']): put(H_,f'{c}{r}',x,fm)
        put(H_,f'E{r}','Test script' if v['set_by_analyst'] else 'Assumptions sheet').alignment=Alignment(horizontal='right')
    r+=3; head(H_,r,['Linked inputs (+1 means both turn out well together)','Strength','','','','Linked with'])
    for a_,b_,x in mcr['correlation']['pairs']: r+=1; put(H_,f'A{r}',nmx(a_)); put(H_,f'B{r}',x,'0.00'); put(H_,f'F{r}',nmx(b_))
if os.path.exists('tests/ad_grid.json') and os.path.exists('tests/growth/results.json'):
    ag=json.load(open('tests/ad_grid.json')); r=max(Y_.max_row,4)+3
    blk(['Ad margin against ad reinvestment: breakeven and Q4 FY29 run-rate']+[f'{x:.0%} reinvested' for x in ag['reinvest']],[(f'{m_:.0%} ad margin',*[f"{c['breakeven']} ({c['q4fy29']:+,.0f})" for c in row]) for m_,row in zip(ag['margin'],ag['cells'])])
for w in wb:
    w.page_setup.orientation='landscape'; w.page_setup.fitToWidth=1; w.page_setup.fitToHeight=0; w.sheet_properties.pageSetUpPr.fitToPage=True
wb.save('Flipkart_turnaround_model.xlsx')
