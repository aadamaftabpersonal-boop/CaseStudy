from pptx import Presentation
from pptx.util import Inches as I, Pt
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR as T
from pptx.enum.text import PP_ALIGN as AL, MSO_ANCHOR as AN
from pptx.enum.shapes import MSO_SHAPE as SH
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE as CT, XL_LEGEND_POSITION as LP, XL_LABEL_POSITION as DL, XL_TICK_LABEL_POSITION as TL
from pptx.oxml.ns import qn
from openpyxl import load_workbook
from lxml import etree
W=load_workbook('Flipkart_turnaround_model.xlsx',data_only=True); S=W['Summary']
def lab_row(t): return next(c.row for c in W['Summary']['A'] if c.value==t)
def lab(ws,t,col='B',start=1):
    for r in range(start,ws.max_row+1):
        if ws[f'A{r}'].value==t: return ws[f'{col}{r}'].value
    raise KeyError(t)
def n(x):  # Indian digit grouping
    s=str(abs(int(round(x)))); 
    if len(s)>3:
        h,t=s[:-3],s[-3:]; p=[]
        while h: p.insert(0,h[-2:]); h=h[:-2]
        s=','.join(p)+','+t
    return ('−' if round(x)<0 else '')+s
prs=Presentation(); prs.slide_width=I(13.333); prs.slide_height=I(7.5)
# theme colours
master=prs.slide_master; th=[r.target_part for r in master.part.rels.values() if r.reltype.endswith('/theme')][0]
x=etree.fromstring(th.blob); a='{http://schemas.openxmlformats.org/drawingml/2006/main}'
pal=dict(dk1='1B2430',lt1='FFFFFF',dk2='0B2A5B',lt2='EEF3FA',accent1='0B2A5B',accent2='F9B800',accent3='2874F0',accent4='8FA3BF',accent5='C2452D',accent6='1E7F5C')
for k,v in pal.items():
    e=x.find(f'.//{a}{k}'); 
    for c in list(e): e.remove(c)
    etree.SubElement(e,a+'srgbClr').set('val',v)
th._blob=etree.tostring(x,xml_declaration=True,encoding='UTF-8',standalone=True)
NAVY,YEL,BLUE,GREY,RED,GRN,INK,WHT,PALE=T.ACCENT_1,T.ACCENT_2,T.ACCENT_3,T.ACCENT_4,T.ACCENT_5,T.ACCENT_6,T.TEXT_1,T.BACKGROUND_1,T.BACKGROUND_2
lay=prs.slide_layouts[5]
for ph in list(lay.placeholders):
    if ph.placeholder_format.type==1 or ph.placeholder_format.idx==0:
        ph.left,ph.top,ph.width,ph.height=I(.5),I(.32),I(12.33),I(.95)
        bp=ph.text_frame._txBody.find(qn('a:bodyPr')); bp.set('anchor','ctr'); bp.set('lIns','0')
        for c in list(bp): bp.remove(c)
        ls=ph.text_frame._txBody.find(qn('a:lstStyle')); 
        for c in list(ls): ls.remove(c)
        l=etree.SubElement(ls,qn('a:lvl1pPr')); l.set('algn','l'); d=etree.SubElement(l,qn('a:defRPr')); d.set('sz','2600'); d.set('b','1'); f=etree.SubElement(etree.SubElement(d,qn('a:solidFill')),qn('a:schemeClr')); f.set('val','accent1')
    else: ph._element.getparent().remove(ph._element)
def runs(p,t,size,color,bold):
    for k,part in enumerate(str(t).split('**')):
        if part:
            r=p.add_run(); r.text=part; r.font.size=Pt(size); r.font.bold=bold or k%2==1; r.font.color.theme_color=color
def tb(s,x,y,w,h,t,size=13,color=INK,bold=False,al=AL.LEFT,an=AN.TOP,gap=5,bullet=False):
    b=s.shapes.add_textbox(I(x),I(y),I(w),I(h)); f=b.text_frame; f.word_wrap=True; f.vertical_anchor=an
    f.margin_left=f.margin_right=f.margin_top=f.margin_bottom=0
    for i,q in enumerate(t if isinstance(t,list) else [t]):
        p=f.paragraphs[0] if i==0 else f.add_paragraph(); p.alignment=al; p.space_after=Pt(gap); runs(p,q,size,color,bold)
        if bullet:
            pp=p._p.get_or_add_pPr(); pp.set('marL','171450'); pp.set('indent','-171450'); c=etree.SubElement(pp,qn('a:buChar')); c.set('char','•')
    return b
def box(s,x,y,w,h,fill=PALE,shape=SH.ROUNDED_RECTANGLE):
    b=s.shapes.add_shape(shape,I(x),I(y),I(w),I(h)); b.fill.solid(); b.fill.fore_color.theme_color=fill; b.line.fill.background(); b.shadow.inherit=False
    if shape==SH.ROUNDED_RECTANGLE: b.adjustments[0]=min(.08,.09/min(w,h))
    return b
def card(s,x,y,w,h,title,body,fill=PALE,size=14,tc=NAVY,bc=INK,bullet=True,ts=14.5,gap=5):
    box(s,x,y,w,h,fill); tb(s,x+.18,y+.12,w-.36,.32,title,ts,tc,True); tb(s,x+.18,y+.5,w-.36,h-.6,body,size,bc,bullet=bullet,gap=gap)
def table(s,x,y,w,cols,rows,rh,size=11.5,hs=12,hh=.36,bold0=True,shade=None):
    t=s.shapes.add_table(len(rows),len(cols),I(x),I(y),I(w),I(hh+rh*(len(rows)-1))); g=t.table; k=w/sum(cols)
    tp=g._tbl.tblPr; tp.set('bandRow','0'); st=tp.find(qn('a:tableStyleId')); st.text='{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
    for i,c in enumerate(cols): g.columns[i].width=I(c*k)
    for r,row in enumerate(rows):
        g.rows[r].height=I(hh if r==0 else rh)
        for c,v in enumerate(row):
            z=g.cell(r,c); z.margin_left=z.margin_right=I(.08); z.margin_top=z.margin_bottom=I(.025); z.vertical_anchor=AN.MIDDLE
            z.fill.solid(); z.fill.fore_color.theme_color=NAVY if r==0 else (PALE if r%2==0 else WHT)
            p=z.text_frame.paragraphs[0]; z.text_frame.word_wrap=True; runs(p,v,hs if r==0 else size,WHT if r==0 else INK,r==0 or (c==0 and bold0))
    return g
num=[0]
def slide(title,src,notes,page=None):
    s=prs.slides.add_slide(lay); s.shapes.title.text=title; num[0]+=1
    q=[tb(s,.5,7.04,11.7,.3,src,10,INK),tb(s,12.33,7.04,.5,.3,page or str(num[0]),10,INK,al=AL.RIGHT)]
    for z in q:
        for r in z.text_frame.paragraphs[0].runs: r.font.color.brightness=.35; s.notes_slide.notes_text_frame.text=notes; return s
def style(ch,size=11,legend=False,val=False):
    ch.font.size=Pt(size); ch.font.color.theme_color=INK; ch.has_title=False; ch.has_legend=legend
    if legend: ch.legend.position=LP.BOTTOM; ch.legend.include_in_layout=False
    ch.category_axis.has_major_gridlines=False; ch.category_axis.format.line.color.theme_color=GREY; ch.category_axis.tick_label_position=TL.LOW
    v=ch.value_axis; v.visible=val; v.has_major_gridlines=val
    if val: v.major_gridlines.format.line.color.theme_color=PALE; v.format.line.fill.background(); v.tick_labels.number_format='#,##0'; v.tick_labels.number_format_is_linked=False
def colour(se,c): se.format.fill.solid(); se.format.fill.fore_color.theme_color=c
def bars(s,x,y,w,h,cats,series,cols,legend=False,size=11,gap=60,labels=True,horiz=False):
    d=CategoryChartData(); d.categories=cats
    for k,v in series: d.add_series(k,v)
    ch=s.shapes.add_chart(CT.BAR_CLUSTERED if horiz else CT.COLUMN_CLUSTERED,I(x),I(y),I(w),I(h),d).chart; style(ch,size,legend); ch.plots[0].gap_width=gap; ch.plots[0].overlap=-5
    for (k,v),se,c in zip(series,ch.series,cols):
        colour(se,c); se.invert_if_negative=False
        for i,q in enumerate(v):
            f=se.points[i].data_label; f.has_text_frame=True; f.text_frame.text=n(q); f.position=DL.OUTSIDE_END; f.text_frame.paragraphs[0].runs[0].font.size=Pt(size); f.text_frame.paragraphs[0].runs[0].font.bold=True
    if horiz: ch.category_axis.reverse_order=True
    return ch
def waterfall(s,x,y,w,h,steps,size=11,gap=35):
    """steps: (label, value, is_total). Four stacked series handle bars crossing zero."""
    cats=[a for a,_,_ in steps]; run=0; rows=[]
    for _,v,t in steps:
        a0,b0=(0,v) if t else (run,run+v); run=v if t else run+v; rows.append((min(a0,b0),max(a0,b0),v,t))
    pb=[lo if lo>0 else 0 for lo,hi,_,_ in rows]; nb=[hi if hi<0 else 0 for lo,hi,_,_ in rows]
    pv=[hi-max(lo,0) if hi>0 else 0 for lo,hi,_,_ in rows]; nv=[lo-min(hi,0) if lo<0 else 0 for lo,hi,_,_ in rows]
    d=CategoryChartData(); d.categories=cats
    for k,v in (('Base above zero',pb),('Base below zero',nb),('Above zero',pv),('Below zero',nv)): d.add_series(k,v)
    ch=s.shapes.add_chart(CT.COLUMN_STACKED,I(x),I(y),I(w),I(h),d).chart; style(ch,size); ch.plots[0].gap_width=gap; ch.plots[0].overlap=100
    for se in list(ch.series)[:2]: se.format.fill.background()
    for j,(lo,hi,v,t) in enumerate(rows):
        for se,vals in ((ch.series[2],pv),(ch.series[3],nv)):
            q=se.points[j].format.fill; q.solid(); q.fore_color.theme_color=NAVY if t else (GRN if v>0 else RED)
            dp=[z for z in se._element.findall(qn('c:dPt')) if z.find(qn('c:idx')).get('val')==str(j)][0]
            for z in dp.findall(qn('c:invertIfNegative')): dp.remove(z)
            iv=etree.Element(qn('c:invertIfNegative')); iv.set('val','0'); dp.insert(1,iv)
    for se in list(ch.series)[2:]: se.invert_if_negative=False
    top=max(hi for _,hi,_,_ in rows); bot=min(lo for lo,_,_,_ in rows); pad=(max(top,0)-min(bot,0))*.13
    mx,mn=max(top,0)+pad,min(bot,0)-pad*.2; ch.value_axis.maximum_scale=mx; ch.value_axis.minimum_scale=mn
    # labels carried by an invisible line of points at each bar's top
    return ch,rows,(mx,mn)
def wf(s,x,y,w,h,steps,size=11,gap=35):
    ch,rows,(mx,mn)=waterfall(s,x,y,w,h,steps,size,gap)
    pl=ch._chartSpace.find('.//'+qn('c:plotArea')); lo=pl.find(qn('c:layout'))
    if lo is None: lo=etree.Element(qn('c:layout')); pl.insert(0,lo)
    for c in list(lo): lo.remove(c)
    m=etree.SubElement(lo,qn('c:manualLayout')); px,py,pw,ph=.01,.02,.98,.80
    for k,v in (('layoutTarget','inner'),('xMode','edge'),('yMode','edge'),('x',px),('y',py),('w',pw),('h',ph)): etree.SubElement(m,qn('c:'+k)).set('val',str(v))
    cw=w*pw/len(rows)
    for j,(lo_,hi,v,t) in enumerate(rows):
        top=y+h*(py+ph*(mx-max(hi,0 if t and v<0 else hi))/(mx-mn)); tb(s,x+w*px+cw*j,top-.25,cw,.24,('+' if v>0 and not t else '')+n(v),size+.5,INK,True,AL.CENTER,AN.BOTTOM,0)
    return ch
# ---- numbers
g=lambda t,c='B':lab(S,t,c)
be,be_u,be_d=[g('Breakeven quarter, before stock option cost',c) for c in 'CDB']
eq=[g(f'Walmart equity needed, FY{y}') for y in (28,29,30)]; eqt=g('Total equity, FY28-FY30'); R=lambda v,k=100:int(round(v/k)*k)
br={k:g(k) for k in ('Advertising, after reinvestment','Marketplace and logistics growth','Zero-commission fashion','Optional seller services','Freight productivity','Overhead savings','Cleartrip','super.money','Myntra','Minutes','Customer programme','Delivery GST absorbed','Cost inflation and contingency')}
port=br['Cleartrip']+br['super.money']+br['Myntra']; pre29=g('Q4 FY29 run-rate before stock option cost'); post29=g('Q4 FY29 run-rate after stock option cost')
mg,mc=g('Minutes: EBITDA gain from gating vs resuming 100 stores a month'),g('Minutes: setup spending avoided, FY28-FY30')
U=W['Seller orders']; urow={U[f'A{r}'].value:r for r in range(25,33)}
def u(t,c): return U[f'{c}{urow[t]}'].value
K=W['Customer']; KT=[K[f'{c}11'].value for c in 'BCEF']; G=W['Scorecard']; sc={G[f'A{r}'].value:(G[f'G{r}'].value,G[f'I{r}'].value) for r in range(9,15)}
debt=[[S[f'{c}{r}'].value for r in range(69,74)] for c in 'BC']
import json
MCR=json.load(open('tests/mc/results.json',encoding='utf-8')); STR=json.load(open('tests/stress/results.json',encoding='utf-8')); MCH=MCR['cases']['D C+correlation']; P80=R(MCH['equity_p80'])
pp=lambda v:f'{v*100:.0f}%'; gap=round(port/2969*100); reinv=br['Advertising, after reinvestment']/.7*.3; DS=W['Cash and debt']; intr=-DS['F62'].value; cov=g('Run-rate before stock option cost, Q4 FY30','C')/intr; assert 1<cov<1.5
assert DS['A62'].value=='Finance costs' and DS['A58'].value.startswith('Recommended'); over=W['Minutes']['B13'].value; mloss=-W['Minutes']['N23'].value*4; assert W['Minutes']['A23'].value=='Minutes EBITDA'
SPL=STR['ablation']['split']
GR=json.load(open('tests/growth/results.json',encoding='utf-8')); DN=json.load(open('tests/downside.json')); EV=json.load(open('tests/evidence.json')); SG=GR['segments_full_rollout_fy30_volumes']; CV=GR['coverage_test']; EN=GR['engine']
KJ=json.load(open('tests/committee.json')); CJ=json.load(open('tests/customer.json')); RC=W['Reconciliation']; rc=lambda t:lab(RC,t); AG=json.load(open('tests/ad_grid.json')); AL_=MCR['ad_link_test']
SN=['Large brand','Small seller','Tier 2+ value']; ERQ=DN['equity']; MN=DN['minutes']; BRW=DN['bridge']
fo,co,pk=[SG['All segments'][k]['p10_50_90'][1] for k in ('fee_only','core','package')]
# ---- title
def dark(title,sub,foot,notes):
    s=prs.slides.add_slide(lay); num[0]+=1; s.background.fill.solid(); s.background.fill.fore_color.theme_color=NAVY
    t=s.shapes.title; t.left,t.top,t.width,t.height=I(.9),I(2.2),I(11),I(1.5); t.text=title
    for r in t.text_frame.paragraphs[0].runs: r.font.size=Pt(42); r.font.color.theme_color=WHT
    tb(s,.9,3.85,10.5,1,sub,20,YEL); tb(s,.9,6.3,11,.5,foot,14,WHT); s.notes_slide.notes_text_frame.text=notes; return s
dark('Fix the core, gate the bets, earn the listing','A turnaround plan for Flipkart\'s board and incoming CEO','Indian Case Challenge 2027, Pre-Case','Our answer in one line: fix the core business, put tests on the risky bets, and list only after breakeven.')
# ---- exec summary
s=slide('Executive summary: Fund proof, not promises, to break even in FY29','₹ crore. Breakeven is a quarterly adjusted EBITDA run-rate, annualised, before non-cash stock option cost. Source: pre-case; press reports of filings; team model.','The whole answer on one page. Earn: better marketplace and seller economics. Prove: every investment shows a measured return. Scale: expand only where that return holds. The five boxes at the bottom are the approvals we ask for.')
tb(s,.5,1.28,12.33,.4,'Flipkart should earn the right to grow: fix the economics, prove each investment, then scale what works.',15,INK)
for i,(a_,b_) in enumerate(((be,f'run-rate turns positive in the base case; model-implied odds {pp(MCH["p_before"]["Q2 FY29"])}'),('After FY30','breakeven after stock option cost; cash self-funding about Q1 FY32'),(f'~{gap}%','of the FY26 gap closed by fixing Cleartrip, Myntra and super.money'),(f'₹{n(R(mc,10))} cr','Minutes setup saved versus 100 openings a month in FY28'))):
    box(s,.5+i*3.11,1.75,3.0,1.17,NAVY); tb(s,.65+i*3.11,1.81,2.7,.5,a_,24,YEL,True); tb(s,.65+i*3.11,2.32,2.7,.55,b_,12.5,WHT)
card(s,.5,3.07,4.0,1.9,'1  Capital and portfolio',['Put marketplace and ads first','Prove Ekart, then sell up to 20%','Open Minutes stores through gates','Partner super.money and Cleartrip'])
card(s,4.67,3.07,4.0,1.9,'2  Sellers',['Hold zero commission; avoid a fee war','Reward reliability over fines','Reward prepaid orders','Pilot fee cuts; expand if they pay'])
card(s,8.83,3.07,4.0,1.9,'3  Customers',['Extend demand planning by pincode','Offer one optional login','Pilot faster refunds and local voice','Scale only what lifts repeat orders'])
tb(s,.5,5.07,12,.35,'What we ask the board to approve',15,NAVY,True)
for i,(t,b_) in enumerate((('Funding',f'Commit ₹{n(R(eqt))} crore in milestones, plus a ₹{n(P80-R(eqt))} crore standby line'),('Minutes','Store-by-store tests, and a keep-or-leave decision in Q2 FY29'),('Sellers',f'A random pilot with a control group, capped at ₹{n(R(reinv,10))} crore a year'),('Portfolio','Three tests before an Ekart sale; partner or exit Cleartrip'),('Listing','Breakeven target moved to FY29, one definition, new controls, staff share window'))):
    box(s,.5+i*2.4925,5.43,2.36,1.47,PALE); tb(s,.62+i*2.4925,5.5,2.15,.32,t,14,NAVY,True); tb(s,.62+i*2.4925,5.83,2.15,1.05,b_,12.5)
# ---- 1
s=slide('Flipkart has scale, but debt is covering what its operations don\'t earn','₹ crore, FY26. The first and last bars are case figures; the split between them is ours. Source: pre-case p.11-13; stock option cost and purchases from StartupFox and BW Disrupt.','The EBITDA loss includes 2,922 crore of stock option cost that is not paid in cash. After adding it back, working capital and other items used about 3,556 crore, more than the cash trading loss. Purchases exceeded goods expensed by about 2,499 crore, which suggests a stock build-up; the filing itself was not opened. The 6,525 crore total is the cash used in operations printed in Figure 8 of the pre-case, not our estimate. Stock, payment timing and other is the balancing item.')
tb(s,.5,1.4,7.4,.35,'What used ₹6,525 crore of operating cash in FY26',15,NAVY,True)
wf(s,.5,1.75,7.4,3.55,[('EBITDA loss',-5891,True),('Stock option cost\n(not paid in cash)',2922,False),('Stock, payment timing\nand other',-3556,False),('Cash used in\noperations (p.13)',-6525,True)],12)
tb(s,8.2,1.4,4.6,.35,'Year-end borrowings',15,NAVY,True); bars(s,8.2,1.75,4.6,3.55,['FY25','FY26'],[('Borrowings',[5900,13708])],[NAVY],size=12,gap=80)
for i,(t,b_) in enumerate((('Trading loss','Before stock options, the EBITDA loss is about ₹2,969 crore. Fees, freight and weak units must fix this.'),('Cash tied up','Goods bought ran about ₹2,499 crore ahead of goods sold. Ending that stock build-up is most of our cash fix (Appendix 9).'),('Unclear target','Walmart\'s breakeven measure isn\'t public. Counting stock options moves the date by more than a year.'))): card(s,.5+i*4.165,5.45,4.0,1.45,t,[b_],bullet=False)
# ---- 2
s=slide(f'Portfolio fixes close only about {gap}% of the gap, so capital must go to the core first',f'₹ crore. {gap}% = Cleartrip, Myntra and super.money (+{n(port)}) over the 2,969 gap. Ekart is counted under freight; with Ekart and Minutes it is {round((port+br["Freight productivity"]+br["Minutes"])/2969*100)}%. Source: pre-case p.14-17; Entrackr; Inc42; team model.','Scores out of 5 use cash flow 30%, synergy 25%, capital light 20%, return 15% and low risk 10%. When return on capital is weighted 30%, Minutes and super.money tie; the other ranks do not change. The gap is the 2,969 crore FY26 EBITDA loss before stock option cost. Scores are team judgement, documented in the workbook. Portfolio gains are Cleartrip, super.money and Myntra at the Q4 FY29 run-rate against that gap.')
tb(s,.5,1.08,12.33,.3,'Score out of 5: cash flow 30%, synergy with the group 25%, low capital need 20%, return on capital 15%, low risk 10%.',12.5)
f1=lambda k:f'{int(sc[k][0]*10+.5+1e-6)/10:.1f}'
table(s,.5,1.42,12.33,[1.75,.65,1.55,3.7,3.6,1.35],[['Business','Score','Verdict','Why','What must happen','Gain by Q4 FY29'],
['Marketplace and ads',f1('Marketplace and ads'),'Scale','Anchors the group; ads up 31% to ₹9,597 cr','Reinvest 30% of ad gains in sellers and price','+'+n(br['Advertising, after reinvestment']+br['Marketplace and logistics growth']+br['Zero-commission fashion']+br['Optional seller services'])],
['Ekart',f1('Ekart'),'Restructure, then part-sell','Loss of ₹26 cr is about ₹444 cr without other income','Arm\'s-length pricing and more outside clients','+'+n(br['Freight productivity'])],
['Myntra',f1('Myntra'),'Integrate back end','EBITDA loss fell to ₹435 cr; ad spend is ₹2,326 cr','Share supply chain; cut costly marketing','+'+n(br['Myntra'])],
['super.money',f1('super.money'),'Partner','Revenue tripled, but marketing exceeds revenue','Halve marketing; stay a lender marketplace','+'+n(br['super.money'])],
['Minutes',f1('Minutes'),'Gate','Strategic, but costly: orders up 4x, returns unproven','Fund store by store, only after proof','+'+n(br['Minutes'])],
['Cleartrip',f1('Cleartrip'),'Partner or exit','₹640 cr EBITDA loss on ₹198 cr revenue','Breakeven by Sept 2027 or start a sale','+'+n(br['Cleartrip'])],['All six','','','**Then add** group savings of +'+n(DN['portfolio']['other'])+' and GST and inflation of '+n(DN['portfolio']['headwinds']),'**Total +'+n(DN['portfolio']['total'])+':** from −2,969 in FY26 to +'+n(pre29)+' in Q4 FY29','**+'+n(DN['portfolio']['six'])+'**']],.5,12.5,12.5,.4)
card(s,.5,5.5,6.08,1.42,'Shopsy: fold into the main app',['Reported orders fell to about 50,000 a day from 3-4 lakh. Zero commission alone didn\'t save it. Keep value shoppers in a low-price section; we count no savings.'],bullet=False)
card(s,6.75,5.5,6.08,1.42,'Trade-off we accept',['Exiting Cleartrip gives up a claimed No. 2 position in air travel. Adani held 20% in March 2025 and Flipkart has lent it money, so a partner deal may be easier than a clean sale.'],bullet=False)
# ---- 3
s=slide('Minutes must fill its stores first, and Ekart must prove its turnaround','Breakeven is before central costs: 45% × 1,300 + 55% × 800 = 1,025. Rapid case has no openings after FY28. Source: pre-case p.15-17; UBS via Storyboard18; Mint; Swiggy; Inc42; team model.','Leaving Minutes from Q3 FY28 would bring breakeven forward one quarter and cut the equity need by about 725 crore (Appendix 11), so keeping it is a priced option with a deadline. The 1,025 test: our base path reaches 1,206 orders by Q2 FY29; at 2.5% growth a quarter it would just pass at 1,044; with no growth it fails at 900. The rapid case is one specific comparison: 1,200 openings in FY28, then none, leaving 2,530 stores. It is not a forecast of what fast expansion would look like; if openings carried on, the setup saving would be larger. Openings have already slowed to roughly 30-35 a month (our inference from store counts). The plan pauses them in FY28, then allows about 10 a month. In the base case gating also adds 1,229 crore of EBITDA over FY28-FY30, but only because gated stores are assumed to grow orders 5% a quarter against 1%. At equal growth the EBITDA gain turns negative (-741) while the total cash gain stays positive (+1,179). Mixed network breakeven assumes 45% metro stores. Instamart evidence: orders per store fell from 1,260 (Q2 FY25) to 985 (Q1 FY26) while it added stores quickly, then rose to 1,192 by Q2 FY27 after it slowed; discounts and seasons also moved. That recovery is about 4% a quarter, a little below our 5%. At 2.5% growth base breakeven moves one quarter to Q3 FY29. If overhead is 2,000 crore and growth 3.5%, it moves to Q4 FY29. At the end of FY30 our plan has about 1,464 stores at 1,616 orders against 2,530 stores at 1,014, so total orders are about 8% lower than under rapid expansion.')
box(s,.5,1.4,7.4,5.5,PALE); tb(s,.7,1.5,7,.35,'Minutes: the average store is still below what the network needs',15,NAVY,True)
M=W['Minutes']; need=lab(M,'Average orders needed for stores to break even, before central overhead')
ch=bars(s,.65,1.85,7.1,2.1,['Tier 2 breakeven','Average store today (estimate)','Breakeven at 45% metro stores','Metro breakeven'],[('Orders',[800,900,need,1300])],[NAVY],size=12,gap=35,horiz=True)
q=ch.series[0].points[1].format.fill; q.solid(); q.fore_color.theme_color=YEL
table(s,.7,4.05,7.0,[1.1,2.75,3.6],[['Store passport','Test (share of its breakeven orders)','Decision'],['Invest','Above 100% for two quarters','Release money for the next store nearby'],['Optimise','70-100%','Fix range, staffing and stock; no new money'],['Exit','Below 70% after four quarters','Merge with a nearby store or close']],.38,12,12,.36)
tb(s,.7,5.72,7.0,1.15,[f'100 openings a month in FY28 alone adds {n(MN["opened_c"])} stores. Our gates allow none in FY28 and {n(MN["opened_g"])} over FY29-FY30: 960 fewer at ₹2 crore each, or **₹{n(mc)} crore** saved.',f'By Q4 FY29 stores earn ₹{n(rc("Profit from stores before central overhead"))} crore a year, but central costs are ₹1,200 crore, so Minutes still loses ₹{n(R(mloss,10))} crore. The network would need ~{n(R(over,10))} orders a day. **If the average store is not above {n(need)} by Q2 FY29, hand Minutes over.**'],12.5,gap=3)
box(s,8.1,1.4,4.73,5.5,PALE); tb(s,8.3,1.5,4.4,.35,'Ekart: three proofs before a stake sale',15,NAVY,True)
bars(s,8.2,1.85,4.5,1.85,['FY25 loss','FY26 loss','FY26 without other income'],[('Loss (₹ crore)',[1508,26,444])],[NAVY],size=11,gap=60)
for i,(t,b_) in enumerate((('Fair pricing','Audited arm\'s-length contracts with Flipkart'),('Outside demand','Non-Flipkart revenue from 31% to 40%'),('Real profit','Four profitable quarters without other income'))):
    c=box(s,8.3,3.85+i*.68,.42,.42,NAVY,SH.OVAL); tb(s,8.3,3.85+i*.68,.42,.42,str(i+1),14,WHT,True,AL.CENTER,AN.MIDDLE,0); tb(s,8.87,3.8+i*.68,3.8,.6,[f'**{t}**',b_],12.5,gap=0)
tb(s,8.3,5.92,4.35,.95,'Then sell up to 20% in FY30, raising about **₹2,640 crore** at 1.0x revenue. Peers range from 0.5x (Ecom Express sale) to 2.8x (Delhivery).',12.5)
# ---- 4
s=slide(f'Commit ₹{n(R(eqt))} crore in milestones, with a ₹{n(P80-R(eqt))} crore standby line',f'₹ crore, year-end borrowings. ₹{n(R(eqt))} crore holds debt at its FY27 level in our base case; with the standby line it covers {n(P80)}, enough in 80% of simulated cases. Source: pre-case p.13-14; team model.',f'Keep three numbers apart: the base need (11,324), the amount that covers 80% of simulated cases ({n(P80)}), and the standby line, which is the difference and stays undrawn unless a named event happens. The paused pre-IPO round was 18,800-23,500 crore (pre-case p.21). The base request keeps debt at its projected FY27 level; debt still rises by about 9,800 crore during FY27, before any equity arrives. In 200,000 simulated outcomes the base amount is enough only {pp(MCH["p_11100_enough"])} of the time, because the likely surprises (working capital, interest, GST) mostly cost money. 80% confidence needs about {n(P80)} crore, which is why we ask for a contingent line. If working capital stays at its FY26 level the need is about 20,000 crore. Run-rates are before stock option cost. Asset sales alone are too small: remaining listed stakes are worth under 200 crore.')
tb(s,.5,1.4,6.6,.35,'Borrowings with and without equity',15,NAVY,True)
bars(s,.5,1.75,6.6,3.35,['FY26','FY27','FY28','FY29','FY30'],[('No new equity',debt[0]),('Recommended plan',debt[1])],[GREY,NAVY],True,11,45)
table(s,7.3,1.45,5.53,[1.15,1.0,3.6],[['Tranche','₹ crore','Released when'],['Early FY28',n(eq[0]/2),'One breakeven definition, new controls and store gates agreed'],['Late FY28',n(eq[0]/2),'Run-rate loss is below ₹3,000 crore'],['FY29',n(eq[1]),'Run-rate loss is below ₹1,500 crore'],['Standby','up to '+n(P80-R(eqt)),'GST bill, slow stock, no Ekart sale; weak trading only after cuts start']],.5,12.5,12.5,.38)
tb(s,7.3,3.98,5.53,1.35,[f'**How equity lowers FY30 debt:** {n(ERQ["no_equity"])} − {n(ERQ["equity"])} equity − {n(ERQ["interest_saved"])} interest saved = {n(ERQ["plan"])}. The ₹2,639 crore Ekart sale is in both lines.',f'**Where cash goes:** interest is ₹{n(rc("Use: interest"))} crore, half of all FY28-FY30 uses. As FY30 ends, Flipkart still burns about ₹{n(R(-KJ["exit_cash_rate"],10))} crore a year (Appendix 11).','**If a milestone is missed:** money covers only interest and suppliers; stores and pilots stop, and the downside plan starts (Appendix 6).'],12.5,gap=3)
tb(s,.5,5.3,6,.35,'Order in which new money is spent',15,NAVY,True)
for i,(t,b_) in enumerate((('1  Stay solvent','Keep ₹4,000 crore cash; service debt'),('2  Fix the core','Seller terms, freight, demand planning'),('3  Fund proven growth','Ads tools; stores that pass the gate'),('4  Test options','Small, capped pilots'))):
    b=box(s,.5+i*3.11,5.65,3.0,1.2,NAVY if i==0 else PALE); tb(s,.65+i*3.11,5.75,2.7,.35,t,14,YEL if i==0 else NAVY,True); tb(s,.65+i*3.11,6.13,2.7,.65,b_,12.5,WHT if i==0 else INK)
# ---- 5
s=slide('Rivals can copy a fee cut, so Flipkart should compete on reliability','Flipkart shipping is our estimate; Meesho rates are seller-reported. Source: pre-case p.5-7; Amazon seller pages; Inc42; Entrackr; Storyboard18; Meesho filings; Shiprocket; Upstox.','Flipkart waived commission under 1,000 rupees on 14 November 2025 and Amazon announced a match on 2 March 2026, 108 days later. We found no Amazon match for the July 2026 fashion waiver, and no Meesho reliability discount, but did not rule either out. Amazon electronics accessories under 1,000 still pay 5%. Amazon and Meesho seller and customer shares are company figures. Meesho cash share of shipped orders: 88.7% in FY23, 85.4%, 77.0%, then 72.0% in the first half of FY26. Its cash orders failed 24.15% of the time against 3.61% for prepaid. Detailed terms by seller type are in Appendix 8.')
table(s,.5,1.42,12.33,[1.45,2.75,2.75,2.55,3.0],[['','Flipkart today','Amazon India','Meesho','What we propose'],
['Commission','Zero under ₹1,000 and on all fashion','Zero under ₹1,000 in most categories; matched in 108 days','Zero since 2021','Hold. Test lower rates only in pilots'],
['Shipping, 500g','About ₹55','₹55, same rate nationwide','About ₹35-90 by distance','Cheaper for prepaid and on-time orders'],
['Late or cancelled','₹30-90 an order','Cancelling costs up to 10% of order value','No comparable charge found','Reliability discount instead of flat penalties'],
['Advertising','₹9,597 cr in FY26, up 31%','₹8,370 cr in FY25, up 24%','Not disclosed separately','Pay per sale, with a spending cap'],
['Seller loans','Through partners','Partners and its own lender, Axio','Through partner lenders','Partner loans based on sales history'],
['Smaller cities','~60% of 2026 sale buyers','Over 70% of festive sellers from Tier 2/3','~88% of users outside top 8 cities','Prepaid rewards and regional voice']],.48,12.5,13,.4)
tb(s,.5,4.85,8,.35,'Three ideas that make it work',15,NAVY,True)
for i,(t,b_) in enumerate((('Reliability discount',['Uses Ekart\'s own delivery records, seller by seller','On-time sellers earn cheaper shipping; repeat offenders lose it']),('Prepaid nudge',['Meesho\'s cash orders fail 24% of the time; prepaid under 4%','Meesho took about three years to move 17 in 100 orders, so we phase it']),('Pay when you grow',['A 1.5-2% fee applies only above a seller\'s own past sales','No growth, no fee; it stays optional so it isn\'t seen as commission']))): card(s,.5+i*4.165,5.2,4.0,1.72,t,b_,size=13.5,gap=3)
# ---- 6
assert [round((W['Seller orders'][c+'16'].value-1)*100) for c in 'CEG']==[1,4,3]
s=slide('Cutting fees for every seller would lose money, so each step must pay for itself','Left: ₹ crore a year, FY30, middle outcome. Sample orders of ₹2,500, ₹1,200 and ₹400; 1%, 4% and 3% extra orders. Small and Tier 2+ sellers pay a 1.5-2% success fee on extra sales. Our estimates.',f'Check for the small seller: 2,672 × 1.04 = 2,779, less a success fee of 63 on four extra orders (1,056 delivered value × 1.5% × 4) = 2,716. Seller and Flipkart figures use the same base of 100 current orders, so the flat and growth cases compare directly. Flipkart earns about 2 rupees less on each small-seller order; extra orders recover only a little of that, and not the full fee cost. Most of the large-brand gain comes from cheaper delivery and smaller discounts, not from the fee cut. Method: the fee cut per sample order is applied to an assumed sales mix of 45% large brands, 35% small sellers and 20% Tier 2+, scaled so total fees match reported FY26 revenue. Range for the net effect: {n(SG["All segments"]["package"]["p10_50_90"][0])} to {n(SG["All segments"]["package"]["p10_50_90"][2])} crore. Delivery savings are left out of the chart because the plan already counts them under Ekart freight. Price studies of Amazon and eBay shoppers put demand response at 1.2 to 2 times a price change, and only part of a fee cut reaches shoppers. Earlier drafts assumed 6%, 10% and 12% more orders; the evidence does not support that. Coverage counts measured return and delivery savings, new ad income and extra orders, against a control group.')
tb(s,.5,1.4,6.2,.35,'If all sellers got the new terms',15,NAVY,True)
wf(s,.5,1.75,6.2,2.75,[('Lower fees',fo,False),('Extra orders\nand ads',co-fo,False),('Fewer returns,\nless discount',pk-co,False),('Net effect',pk,True)],11.5,40)
tb(s,7.0,1.4,5.8,.35,'Seller profit per 100 current orders (₹)',15,NAVY,True)
Z='Seller profit per 100 orders if volume does not grow (₹)'; P1='Seller profit per 100 current orders (₹)'; FC='Flipkart contribution per 100 current orders (₹)'
bars(s,7.0,1.75,5.83,2.75,SN,[('Now',[u(P1,c) for c in 'BDF']),('New terms, same orders',[u(Z,c) for c in 'CEG']),('New terms, with extra orders',[u(P1,c) for c in 'CEG'])],[GREY,BLUE,NAVY],True,10.5,40)
gw=[round((U[f'{c}16'].value-1)*100) for c in 'CEG']
rg=lambda v:f'{v[0]:.0f}-{v[2]:.0f}%'
need=lambda k:'No number is enough' if CV[k]['treated_uplift_needed_no_savings'][1]>500 else f"{CV[k]['treated_uplift_needed_no_savings'][1]:.0f}%"
table(s,.5,4.6,7.75,[2.75,1.65,1.65,1.75],[['For each seller type']+SN,['Flipkart per order, same orders (₹)']+[f'{n(U[a_+"40"].value)} → {n(U[b_+"40"].value)}' for a_,b_ in ('BC','DE','FG')],['Flipkart per 100, extra orders (₹)']+[f'{n(u(FC,a_))} → {n(u(FC,b_))}' for a_,b_ in ('BC','DE','FG')],['Fee cut per order']+[f"₹{n(-GR['per_order_change_rs'][k]['fee'])}" for k in SN],['Extra orders needed to pay for it']+[need(k) for k in SN],['Extra orders evidence supports']+[rg(SG[k]['treated_seller_uplift_pct']) for k in SN],['Our rollout','If stock savings show','Reliable sellers only','First: prepaid rewards']],.325,12.5,12.5,.34)
card(s,8.45,4.65,4.38,2.27,'The rule for every rollout',['**Expand** when measured savings and new income cover the fee cost for two quarters','**Stop** if they cover under 70% after two quarters',f'**Cap** the cost at ₹{n(R(reinv,10))} crore a year, already set aside from ad gains','**Track** returns, delivery cost and seller retention (Appendix 8)'],size=13,gap=2)
# ---- 7
s=slide('Four customer segments need different reasons to come back','Retention and spending figures cover Indian shopping apps, not Flipkart alone. Source: pre-case p.3, 7-8; Bain with Flipkart (2026); Indian Retailer; team analysis.','Flipkart Black had 7.6 lakh members against about 22 crore monthly users, or roughly 0.35%. Registered users include every sign-up to date, so 50 crore minus 22 crore is not a pool of recoverable customers.')
for i,(a_,b_) in enumerate((('−41%','fall in day-30 retention across Indian shopping apps, Q4 2025 to Q2 2026'),('−42%','fall in what those apps spend to bring users back'),('~60%','of 2026 Big Billion Days buyers came from Tier 2 and smaller cities'),('0.35%','of monthly users are paid Flipkart Black members'))):
    box(s,.5+i*3.11,1.42,3.0,1.35,NAVY); tb(s,.65+i*3.11,1.5,2.7,.5,a_,26,YEL,True); tb(s,.65+i*3.11,2.02,2.7,.7,b_,12.5,WHT)
table(s,.5,2.98,12.33,[1.7,2.9,3.6,3.0,1.9],[['Segment','What gets in the way','What we offer','What we won\'t do','Measure'],
['Tier 2+ shoppers','Typing, trust and failed deliveries','Regional voice, delivery dates we can keep, prepaid rewards','Promise 10-minute delivery everywhere','Second order within 60 days'],
['Gen Z (about half of 2026 sale buyers)','Many apps, little loyalty','Myntra and Flipkart picks under one optional login','Launch another AI app','Orders across two apps'],
['Frequent grocery buyers','Out-of-stock items','Repeat baskets, and stock matched to each pincode','Buy loyalty with discounts','Orders per month; stock-outs'],
['Premium members','Benefits spread over many brands','One Black plan, with travel from a partner','Add rewards without a test','Renewal rate']],.68,12.5,12.5,.4)
tb(s,.5,6.25,12.33,.6,'**The shift:** move part of the budget from winning new users to earning the second order, where the industry has cut back most.',14,NAVY)
# ---- 8
s=slide('Launch demand planning and one login; pilot refunds and voice before scaling','₹ crore, base case at full run. Uplift targets are assumptions to test. Source: INFORMS Journal on Applied Analytics (2026); Marketing Science study via Phys.org; TechCrunch; pre-case p.8; team model.',f'Total build is {n(KT[0])} crore. Contribution of about {n(KT[2])} crore a year roughly matches running costs of {n(KT[1])} crore. Simple payback on the whole programme is about 18 years, so we do not present it as a profit engine. Dropping it entirely changes the Q4 FY29 run-rate by 14 crore. The case for demand planning is freight and stock, which is measured in the Ekart line. We have not shown how much of the 543 crore freight saving comes from demand planning; if none of it arrived, Q4 FY29 would be 562 crore and breakeven Q3 FY29. The sales gates are the extra sales each feature needs to cover its running cost. Tata Neu enrolled many members, but far fewer reportedly bought, so sign-ups are not a measure.')
def kr(r): return [n(K[f'B{r}'].value),n(K[f'C{r}'].value)]
nt=lambda r:('+' if K[f'F{r}'].value>0 else '')+n(K[f'F{r}'].value); nd=lambda r:f"{K[f'B{r+12}'].value*100:.2f}%"
table(s,.5,1.42,12.33,[2.3,.7,.85,.95,3.1,2.6,2.9],[['Move','Build','Yearly cost','Net gain a year','Why we believe it','Limit we set','Continue only if'],
['**Launch:** demand planning by pincode']+kr(7)+[nt(7),'Flipkart\'s own system raised one-day deliveries 50% and halved unhealthy stock','Recommend stock placement; sellers own and control it',f'Freight per order falls, and sales rise {nd(7)} against matched pincodes'],
['**Launch:** optional login and SuperCoins']+kr(8)+[nt(8),'Several apps already share customers and SuperCoins','Clear consent, before privacy duties start in May 2027',f'Sales rise {nd(8)} against a control group'],
['**Pilot:** AI-assisted refunds']+kr(9)+[nt(9),'Partial refunds raised spending 2.2% in a large trial, but later returns rose 15.5%','About 5% of users, with a cap and abuse checks','Repeat orders beat refund and running cost in two quarters'],
['**Pilot:** regional voice shopping']+kr(10)+[nt(10),'Voice search is used mostly in Tier 2 and smaller cities','Three states, built on existing tools','More searches end in a purchase than in similar states']],.76,12.5,12.5,.55)
card(s,.5,5.2,4.0,1.7,'It does not carry the plan',[f'It nets only ₹{n(K["F11"].value)} crore a year on a ₹{n(KT[0])} crore build. The launches earn ₹{n(K["B24"].value)} crore; the pilots cost ₹{n(-K["B25"].value)} crore to learn from.'],bullet=False,size=13)
card(s,4.67,5.2,4.0,1.7,'If gains are counted twice',[f'Freight savings sit in the Ekart line, not here. If all these extra sales were already in core growth, breakeven would still be {CJ["Extra sales already in core growth"]["breakeven"]}. With half the freight saving, it is {CJ["Half the freight saving"]["breakeven"]}.'],bullet=False,size=13)
card(s,8.83,5.2,4.0,1.7,'Why rivals can\'t copy it quickly',['It joins Flipkart\'s order history, its planning system and Ekart. We give up flashy AI launches to fund it.'],bullet=False,size=13)
# ---- 9
s=slide('FY29 breakeven is more likely than not, but it leans on advertising growth','₹ crore, annualised EBITDA before stock option cost. FY29 is April 2028 to March 2029. Source: team model; 200,000 simulated outcomes (Appendix 4).',f'Base case: breakeven in {be}; after stock option cost the Q4 FY29 run-rate is {n(post29)} crore and breakeven comes after FY30. The simulation varies every input within its range, with linked inputs moving together. Its ranges and links are team judgement, so read the probabilities as approximate. Growth here means advertising and core revenue; actions are seller services, freight, overhead, portfolio, Minutes and the customer programme; headwinds are the fashion waiver, GST and inflation.')
tb(s,.5,1.4,7.6,.35,'FY26 full year to Q4 FY29 annualised run-rate, base case',15,NAVY,True)
wf(s,.5,1.75,7.6,3.6,[('FY26',-2969,True),('Ads',br['Advertising, after reinvestment'],False),('Core\ngrowth',br['Marketplace and logistics growth'],False),('Our\nactions',SPL['management'],False),('Fashion\nfee cut',br['Zero-commission fashion'],False),('GST,\ninflation',br['Delivery GST absorbed']+br['Cost inflation and contingency'],False),('Q4 FY29',pre29,True)],11,35)
tb(s,8.3,1.4,4.5,.35,'Model-implied chance of breakeven',15,NAVY,True)
d=CategoryChartData(); d.categories=MCR['quarters'][3:16]
d.add_series('Before stock option cost',MCH['cum_before'][3:16]); d.add_series('After stock option cost',MCH['cum_after'][3:16])
ch=s.shapes.add_chart(CT.LINE,I(8.3),I(1.75),I(4.53),I(3.6),d).chart; style(ch,11,True,True); ch.value_axis.tick_labels.number_format='0%'; ch.value_axis.maximum_scale=1; ch.value_axis.minimum_scale=0; ch.value_axis.major_unit=.25
sk=etree.Element(qn('c:tickLblSkip')); sk.set('val','2'); nm=ch.category_axis._element.find(qn('c:noMultiLvlLbl')); nm.addprevious(sk)
for se,c in zip(ch.series,(NAVY,GREY)):
    se.smooth=False; se.format.line.width=Pt(2.75); se.format.line.color.theme_color=c
    for i in ((6,8,12) if c==NAVY else (12,)):
        f=se.points[i].data_label; f.has_text_frame=True; f.text_frame.text=pp((MCH['cum_before'] if c==NAVY else MCH['cum_after'])[3+i]); f.position=DL.ABOVE if i==12 else DL.LEFT; f.text_frame.paragraphs[0].runs[0].font.size=Pt(11); f.text_frame.paragraphs[0].runs[0].font.bold=True
fy29=sum(lab(W['Summary'],f'Q{q} FY29','C',lab_row('Chart data: run-rate before stock option cost')) for q in (1,2,3,4))/4
for i,(t,b_) in enumerate((('What breakeven means',f'The run-rate turns positive in {be}. FY29 as a full year earns about ₹{n(fy29)} crore.'),('How sure we are',f'{pp(MCH["p_before"]["Q2 FY29"])} by Q2 FY29 is little better than even, so money is released by milestone.'),('Growth does most of it',f'Growth adds ₹{n(SPL["growth"])} crore and our actions ₹{n(SPL["management"])} crore; headwinds take ₹{n(-SPL["headwinds"])} crore.'),('What would delay it','Q1 FY30 if ads grow only 5% a year or a price war doubles reinvestment.'))): card(s,.5+i*3.11,5.5,3.0,1.42,t,[b_],bullet=False,size=12.5)
# ---- 10
s=slide('The first 100 days must rebuild trust with Walmart, sellers and staff','Day 1 is the new CEO\'s arrival in late February 2027. Source: pre-case p.19-21; Walmart (3 Dec 2026); Indian Startup News (5 Dec 2026); HRKatha; SEBI; team plan.','Former employees hold nearly half of the options but are excluded from the December 2026 buyback. SEBI rules appear to let leavers keep vested options, so exclusion looks like company policy; counsel should confirm.')
for i,(t,h_,b_) in enumerate((('Before day 1','Prepare',['Agree the breakeven definition with Walmart','List all related-party deals','Freeze store openings that lack a gate']),('Days 1-30','Stabilise',['Name permanent finance and risk leaders','Sign retention terms for key staff','Launch the store passport']),('Days 31-60','Reset',['Pilot the new seller fee card','Start refund and voice pilots','Open Cleartrip partner talks']),('Days 61-100','Prove',['Report results by business to the board','Open the staff share window','Request the first equity tranche']))):
    x0=.5+i*3.11; b=box(s,x0,1.42,3.0,.62,NAVY,SH.PENTAGON); tb(s,x0+.15,1.42,2.5,.62,f'**{t}:** {h_}',13.5,WHT,an=AN.MIDDLE,gap=0); box(s,x0,2.12,3.0,1.62,PALE); tb(s,x0+.15,2.22,2.7,1.5,b_,12.5,bullet=True,gap=4)
card(s,.5,3.92,3.95,2.98,'Fair access for former staff',['Include leavers in a ₹300 crore yearly window, split by options held','Let them exercise until the next sale or listing','Say plainly that this is limited access: options are worth about ₹37,600 crore'])
table(s,4.65,3.92,8.18,[2.4,3.3,3.0],[['Main risk','Early warning','Response'],['Ad growth slows','3 points below plan for two quarters','Cut reinvestment; slow hiring'],['Rivals take Minutes\' locations','Share falls in cities that pass the gate','Release the next store batch early'],['Cash or a funding gate is missed','Forecast cash below ₹4,000 crore','Start the downside plan (Appendix 6)'],['Possible GST bill of ₹1,500-2,000 cr','Adverse court ruling','Seek phased payment; ask Walmart for cover'],['Sellers reject the new fees','Active sellers fall 3%','Return to old terms within 30 days']],.51,12,12.5,.38)
# ---- thank you
dark('Thank you','Fix the core, gate the bets, earn the listing','Appendix: assumptions, evidence, legal limits and sources','')
# ---- appendix
AST=W['Assumptions']; ar={AST[f'A{r}'].value:r for r in range(5,AST.max_row+1)}
def av(t,f): return [f(AST[f'{c}{ar[t]}'].value) for c in 'CDE']
pc=lambda v:f'{v*100:.1f}%'.replace('.0%','%'); r_=lambda v:n(v)
s=slide('Appendix 1: The assumptions that matter most, and how sure we are','₹ crore unless stated. The workbook lists every assumption with its reason. Evidence grade is our judgement.','Full list is in Flipkart_turnaround_model.xlsx.','A1')
rows=[['Assumption','Downside','Base','Upside','Evidence','Basis']]
for t,l,f,e,w_ in (('Advertising growth through FY28','Ad growth in FY28',pc,'Medium','31% in FY26; Walmart International ads grew 20% in May-July 2026'),('Advertising flow-through to EBITDA','Ad profit margin',pc,'Weak','No Indian figure; US estimates run from 40% to 80%'),('Marketplace + logistics growth through FY28','Core growth in FY28',pc,'Medium','Market grew 19-21% in 2025'),('Incremental margin on that growth','Margin on core growth',pc,'Weak','Roughly fits the FY26 improvement'),('Commission revenue lost to zero-commission fashion','Commission lost to fashion waiver',pc,'Weak','Fashion share isn\'t disclosed'),('Metro contribution per order before fixed costs','Minutes contribution per order (₹)',r_,'Weak','Peers suggest about ₹15-40'),('Average orders per store per day, FY27','Minutes orders per store',r_,'Medium','UBS estimate of 800-1,000'),('Minutes central overhead, FY27 onwards','Minutes overhead',r_,'Weak','Peers spend more; Flipkart may absorb part'),('Finance cost as % of opening debt','Cost of debt',pc,'Medium','FY26: 8.8% on closing and 12.3% on average debt'),('Capex excluding Minutes','Other capital spending',r_,'Weak','Not disclosed'),('Ekart value, multiple of revenue','Ekart value (x revenue)',lambda v:f'{v:.1f}x','Medium','Peers and one distressed sale: 0.5-2.8x')):
    rows.append([l]+av(t,f)+[e,w_])
table(s,.5,1.42,12.33,[3,1,1,1,1,4.6],rows,.44,12,12.5,.4)
s=slide('Appendix 2: Results by scenario','₹ crore. Source: team model. Peak debt assumes no new equity.','All twelve workbook checks pass. The first check, a backcast to FY26, passes for the base inputs only.','A2')
sr=[['Result','Downside','Base','Upside']]
for t in ('Breakeven quarter, before stock option cost','Breakeven quarter, after stock option cost'): sr.append([t]+[g(t,c) for c in 'BCD'])
for y in (27,28,29,30): sr.append([f'Run-rate before stock option cost, Q4 FY{y}']+[n(g(f'Run-rate before stock option cost, Q4 FY{y}',c)) for c in 'BCD'])
for y in (29,30): sr.append([f'Run-rate after stock option cost, Q4 FY{y}']+[n(g(f'Run-rate after stock option cost, Q4 FY{y}',c)) for c in 'BCD'])
sr.append(['Peak year-end debt with no equity']+[n(g('Peak year-end debt with no equity',c)) for c in 'BCD'])
table(s,.5,1.42,7.6,[4,1.3,1.3,1.3],sr,.46,12.5,12.5,.42)
card(s,8.3,1.42,4.53,2.55,'How to read the range',['The range is wide because ad margins, Minutes costs and capital spending aren\'t published','The downside moves every assumption the wrong way at once, so it is a stress test, not a forecast'])
card(s,8.3,4.17,4.53,2.7,'Known limits',['Freight and overhead savings may overlap with core margin growth; without both, breakeven moves to Q4 FY29','A full seller fee cut isn\'t in the plan; Appendix 7 tests it','One-off closure costs aren\'t modelled','Seasonality is ignored'])
s=slide('Appendix 3: What happens when we remove or shock each part','₹ crore. Run-rate before stock option cost; equity is the amount that holds debt at its FY27 level. Source: team stress tests.','Ablation switches levers off one group at a time. The run-rate is additive, so the order of removal does not matter.','A3')
gr=STR['ablation']['groups']; sn=STR['scenarios']; q=lambda l,v:[l,v['breakeven'],n(v['q4fy29']),n(v['equity'])]
rows=[['Case','Breakeven','Q4 FY29 run-rate','Equity needed'],q('Base plan',STR['base']),q('Growth only, none of our actions',gr['headwinds + market growth']),q('Our actions only, no growth',gr['headwinds + management actions'])]+[q(l,EV['Evidence-weighted: overhead 2,000, orders +3.5%'] if k_=='EV' else sn[k_]) for l,k_ in (('Ads grow 5% a year from FY28','Ad growth stalls at 5% from FY28'),('Price war: 60% of ad gains reinvested','Ad price war: reinvest 60%'),('Recession in FY28-FY30','Recession FY28-30'),('Working capital stays at the FY26 level','Working capital 3,556 every year'),('Minutes: overhead ₹2,000 cr, slower order growth','EV'),('GST bill of ₹2,000 crore','GST demand 2,000 paid FY28'),('Ekart stake is not sold','Ekart stake sale fails'))]+[q('Our actions run two quarters late',STR['slippage']['2Q, about 100 a quarter while waiting'])]+[q('Severe: recession, price war, no cash release',[v for k_,v in sn.items() if k_.startswith('Severe A')][0])]
table(s,.5,1.42,7.7,[3.7,1.2,1.5,1.3],rows,.405,12,12,.4)
tb(s,8.45,1.4,4.4,.6,'Change in Q4 FY29 run-rate, one input at a time',14.5,NAVY,True)
tn=STR['tornado']; pick=[('All ad inputs','Advertising'),('mov','Minutes overhead'),('comm','Fashion waiver'),('infl','Inflation'),('All core growth years','Core growth'),('ov26','FY26 Minutes base'),('corem','Core margin'),('og','Minutes orders')]
ch=bars(s,8.35,2.0,4.5,4.6,[l for _,l in pick],[('Downside',[tn[k_]['Downside']['d_q4fy29'] for k_,_ in pick]),('Upside',[tn[k_]['Upside']['d_q4fy29'] for k_,_ in pick])],[RED,GRN],True,11,40,horiz=True); ch.plots[0].overlap=100
ch.value_axis.minimum_scale=-2600; ch.value_axis.maximum_scale=4200
s=slide('Appendix 4: 200,000 simulated outcomes, and how we checked the model','₹ crore, before stock option cost. PERT ranges read as 10th to 90th percentiles; linked inputs; 25% chance of a GST bill. Method in Appendix 10. Source: team simulation.','Drivers are measured with inputs independent. Ranges, links and the GST probability are team judgement. The simulation has no seasonality or competitor shock.','A4')
tb(s,.5,1.4,7,.35,'Q4 FY29 run-rate: share of outcomes (%)',15,NAVY,True)
hb=MCR['histogram_q4fy29']; ed=hb['bin_edges']; hv=hb['D C+correlation']; L_=list(range(-3000,6000,1000)); cat=[]; val=[]
for a_ in L_:
    cat.append(f'{n(a_/1000)} to {n(a_/1000+1)}'); val.append(sum(v for e0,v in zip(ed,hv) if a_<=e0<a_+1000)*100)
ch=bars(s,.5,1.75,6.9,3.0,cat,[('Share',val)],[NAVY],size=11,gap=15)
for i in range(3):
    f=ch.series[0].points[i].format.fill; f.solid(); f.fore_color.theme_color=RED
tb(s,.5,4.72,6.9,.3,'₹ thousand crore; red bars are losses',11,INK,al=AL.CENTER)
p3=lambda t,v:[t]+[n(z_) for z_ in v]
table(s,7.65,1.45,5.18,[2.5,1.1,1.1,1.1],[['Result','P10','P50','P90'],p3('Q4 FY29 run-rate',MCH['rr']),p3('Equity needed',MCH['equity']),p3('FY27 closing debt',MCH['debt27']),p3('Peak debt, no equity',MCH['peak_debt'])],.45,12.5,12.5,.4)
tb(s,7.65,3.9,5.18,1.0,[f'The base-case equity is enough in **{pp(MCH["p_11100_enough"])}** of outcomes. **₹{n(P80)} crore** covers 80%.','P10 means 10% of outcomes fall below that value.'],13)
card(s,.5,5.15,6.08,1.75,'How we checked it',['A second build of the model matched every scenario','A separate simulation matched within 1 point before inputs were linked','This checks our arithmetic, not our assumptions'])
card(s,6.75,5.15,6.08,1.75,'What moves the result most',['Ad inputs explain about 42% of the spread in run-rate, and Minutes about 28%','For equity, Minutes overhead matters most, then ad margin'])
s=slide('Appendix 5: How each line of the EBITDA bridge is calculated','₹ crore, base case. FY26 is a full year; Q4 FY29 is one quarter multiplied by four. Source: team model, Reconciliation sheet.','Every line is a live formula in the workbook. Percentages are the base assumptions on the Assumptions sheet.','A5')
rw=[['Line','Effect','Working'],['FY26 before stock option cost','−2,969','−5,891 EBITDA + 2,922 stock option cost']]
for t,k,w_ in (('Advertising','Advertising, after reinvestment',f'({n(BRW["ads_rr"])} − 9,597) × 50% margin × 70% kept'),('Core growth','Marketplace and logistics growth',f'({n(BRW["core_rr"])} − 29,778) × 10% margin'),('Fashion fee waiver','Zero-commission fashion','20% of 6,719 marketplace revenue'),('Seller services','Optional seller services','2% of 29,778 × 40% margin'),('Freight','Freight productivity','9,191 freight cost × 5.9% (3% a year for two years)'),('Overhead','Overhead savings','Target at full run'),('Cleartrip','Cleartrip','70% of the 640 loss'),('super.money','super.money','50% of 341 marketing'),('Myntra','Myntra','60% of the 435 loss'),('Minutes','Minutes','Store model: annual loss falls from 853 to 832'),('Customer programme','Customer programme','Contribution less running cost'),('Delivery GST','Delivery GST absorbed','150 a year assumed to be absorbed'),('Inflation and contingency','Cost inflation and contingency','250 a year for three years')):
    rw.append([t,('+' if br[k]>0 else '')+n(br[k]),w_])
rw.append(['**Q4 FY29 run-rate**','**+'+n(pre29)+'**','Before stock option cost'])
table(s,.5,1.42,7.9,[2.5,.9,4.5],rw,.338,12,12.5,.36)
card(s,8.6,1.42,4.23,1.72,'Portfolio slide to bridge',[f'Six businesses +{n(DN["portfolio"]["six"])}, group savings +{n(DN["portfolio"]["other"])}, GST and inflation {n(DN["portfolio"]["headwinds"])}: total +{n(DN["portfolio"]["total"])}. The "{gap}%" counts only Cleartrip, super.money and Myntra (+{n(port)}).'],size=13,bullet=False)
card(s,8.6,3.29,4.23,1.72,'Debt in FY30',[f'{n(ERQ["no_equity"])} with no equity, less {n(ERQ["equity"])} of equity and {n(ERQ["interest_saved"])} of interest saved over three years, gives {n(ERQ["plan"])}.'],size=13,bullet=False)
card(s,8.6,5.16,4.23,1.72,'Minutes network at end FY30',[f'Our plan: {n(MN["stores_g"])} stores at {n(MN["orders_g"])} orders. Rapid expansion: {n(MN["stores_c"])} stores at {n(MN["orders_c"])}. We accept about {round((1-MN["daily_orders_g"]/MN["daily_orders_c"])*100)}% fewer total orders.'],size=13,bullet=False)
s=slide('Appendix 6: If the downside happens, cost cuts help but new capital is needed','₹ crore, downside case, actions starting in Q3 FY28 and added one after another. Run-rate before stock option cost. Source: team model.','The downside moves every assumption the wrong way at once. The Minutes exit replaces the store step and assumes 0.5 crore a store to wind down; no sale value is counted. Trigger levels are our judgement.','A6')
dd=DN['downside']; rr=[['Trigger','Automatic action','Q4 FY29 run-rate','Equity to hold debt'],['','No response',n(dd['none']['rr29']),n(dd['none']['equity'])]]
for t,a_,k in (('Stores below 70% of their breakeven','Stop openings; close 15% more stores','+stores'),('Cleartrip not at breakeven by Sept 2027','Exit faster','+cleartrip'),('Ad growth 3 points under plan for two quarters','Cut reinvestment from 40% to 30% of gains','+reinvest'),('Any two triggers together','Double overhead savings to ₹400 crore','+overhead'),('Forecast cash below ₹4,000 crore','Cut other capital spending 15-30%; halve buybacks','+buyback'),('Run-rate loss still above ₹3,000 crore','Hand over or close Minutes','+exit')): rr.append([t,a_,n(dd[k]['rr29']),n(dd[k]['equity'])])
table(s,.5,1.42,12.33,[4,4.4,1.8,1.8],rr,.46,13,13,.42,bold0=False)
card(s,.5,5.3,4.0,1.6,'What the actions achieve',[f'They cut the Q4 FY29 loss from ₹{n(-dd["none"]["rr29"])} crore to ₹{n(-dd["+exit"]["rr29"])} crore. Leaving Minutes does most of it.'],bullet=False)
card(s,4.67,5.3,4.0,1.6,'What they don\'t fix',[f'Holding debt steady still needs about ₹{n(R(dd["+exit"]["equity"]))} crore, well above our ₹{n(P80)} crore request.'],bullet=False)
card(s,8.83,5.3,4.0,1.6,'What the board does then',['Bring in a new investor, or sell control of Ekart or part of Myntra. Decide by mid-FY28, not when cash runs out.'],bullet=False)
s=slide('Appendix 7: Growth from fee cuts is unproven, and rivals can match them','₹ crore. Rollout tests count fee cuts, extra orders and ads only. Source: Business Today on Fynd; Inc42; Amazon; Meesho; broker notes; NBER studies; team model.','These are before-and-after facts, not proof of cause. Company claims are marked. Meesho growth came with funding, heavy losses and cheaper delivery. By assumption about 35% of the extra orders survive if rivals match. Holding broad fees was best at every rival response within our base range; that would change only if demand responded about five times more than the evidence suggests.','A7')
tb(s,.5,1.4,6.6,.35,'What happened after fees were cut',15,NAVY,True)
table(s,.5,1.78,6.7,[1.75,4.9],[['Who','Result'],['Flipkart, Nov 2025 and July 2026','Flipkart and Myntra\'s joint share of festive fashion orders fell from 89% to 76.8%'],['Shopsy, zero commission','Orders reportedly fell from 3-4 lakh a day to about 50,000'],['Amazon, March 2026','Matched Flipkart in 108 days. Sellers up from 16 to 20 lakh in 18 months (company claim)'],['Meesho, July 2021','Orders grew 31-45% a year in FY24-FY26, helped by funding, losses and cheaper delivery'],['US studies of Amazon and eBay','A 1% price change moved demand by about 1.2-2%']],.6,12.5,12.5,.38)
tb(s,7.45,1.4,5.4,.35,'What a rollout does to our plan',15,NAVY,True)
q7=lambda l,v:[l,v['breakeven_p50_path'],n(v['q4fy29'][1]),n(v['equity'][1])]
table(s,7.45,1.78,5.38,[2.35,1.15,1.0,1.0],[['Case','Breakeven','Q4 FY29','Equity'],['Our plan',be,n(pre29),n(eqt)],q7('5% pilot, no savings',EN['pilot_only_5pct_core']),q7('All sellers, rivals hold',EN['No reaction']['core']),q7('All sellers, rivals match',EN['Matching']['core']),q7('All sellers, rivals undercut',EN['Undercutting']['core'])],.6,12.5,12.5,.38)
card(s,.5,5.4,6.7,1.5,'What this means',['Don\'t lead with another price cut. Hold today\'s waivers and compete on on-time delivery, fewer returns and better stock placement.'],bullet=False)
card(s,7.45,5.4,5.38,1.5,'If Amazon or Meesho undercuts',['Match only in categories where sellers are leaving, inside the capped budget. Don\'t follow across the board.'],bullet=False)
s=slide('Appendix 8: Proposed terms for each type of seller','Rates and targets are for the pilot; targets are our sample-order estimates. Source: pre-case p.5-7; Mercado Libre and Shopee seller programmes; team proposal.','Precedents: Mercado Libre discounts shipping for reliable sellers; Shopee charges opt-in programme fees only on completed orders. Lending stays with partners because Flipkart is seeking to transfer its lending licence.','A8')
table(s,.5,1.42,12.33,[1.5,3.3,3.3,3.3],[['Charge','Large brands','Small sellers','Tier 2+ value sellers'],
['Commission','Lower by about 0.5 points for stock kept near demand','Category rate, cut by about 1 point','Zero, matching Meesho and Amazon'],
['Shipping and fulfilment','Brand holds stock; Ekart delivers','Published price by weight and distance','Lowest rate for prepaid orders'],
['Advertising','Measured campaigns with sales reports','Pay per sale, with a spending cap','Simple boosts in regional languages'],
['Success fee','None','1.5% on extra sales only','2% on extra sales only'],
['Credit','Not needed','Partner loans based on sales history','Small partner loans, repaid from sales']],.62,13,13,.42)
card(s,.5,5.4,6.08,1.5,'Who gets the pilot',['About 5% of sellers, chosen at random from those who qualify, compared with similar sellers who keep today\'s terms.'],bullet=False)
ux=lambda r,c:U[f'{c}{r}'].value
card(s,6.75,5.4,6.08,1.5,'What we measure, for small and Tier 2+ sellers',[f'Failed or returned orders: {ux(14,"D")*100:.0f}% to {ux(14,"E")*100:.0f}%, and {ux(14,"F")*100:.0f}% to {ux(14,"G")*100:.0f}%',f'Flipkart delivery cost an order: ₹{ux(17,"D")} to ₹{ux(17,"E")}, and ₹{ux(17,"F")} to ₹{ux(17,"G")}','Seller retention and repeat orders above the control group'],size=12.5,gap=2)
s=slide('Appendix 9: How the funding, Minutes and working capital figures are built','₹ crore, base case. Source: pre-case p.13, 17; press reports of filings; Mint; Swiggy; team model, Reconciliation sheet.','Operating earnings are before stock option cost, which is not paid in cash. Instamart orders per store fell from 1,260 in Q2 FY25 to 985 in Q1 FY26 as it expanded quickly, then rose to 1,089 by Q1 FY27 (2.5% a quarter, from Swiggy\'s own letter) and to 1,192 in Q2 FY27, when it also spent more on pricing and its contribution margin fell. Over all five quarters that is about 4% a quarter. Discounts and seasons also changed, so this is not proof of cause. The FY29 working capital figure needs about 550 crore of further improvement that we cannot yet evidence. If working capital stays at the FY26 level the equity need rises to about 20,000 crore.','A9')
tb(s,.5,1.38,6,.3,'Sources and uses of cash, FY28-FY30',14.5,NAVY,True); r9=lambda l,t:[l,n(rc(t))]
table(s,.5,1.72,6.0,[4.4,1.2],[['Item','₹ crore'],r9('Operating earnings before stock option cost','Source: operating earnings before stock option cost'),r9('Walmart equity','Source: Walmart equity'),r9('Ekart stake sale','Source: Ekart stake sale'),['**Total sources**','**'+n(sum(rc(t) for t in ('Source: operating earnings before stock option cost','Source: Walmart equity','Source: Ekart stake sale')))+'**'],r9('Interest','Use: interest'),r9('Capital spending outside Minutes','Use: capital spending outside Minutes'),r9('Working capital and other','Use: working capital and other'),r9('Minutes setup, customer build, staff buybacks','Use: Minutes setup, customer build and staff buybacks'),r9('Debt repaid','Use: debt repaid')],.29,12,12.5,.32)
tb(s,6.83,1.38,6,.3,'Minutes in Q4 FY29, at a yearly rate',14.5,NAVY,True)
so,mm,fx,st_=[rc(t) for t in ('Orders per store per day','Average contribution per order (₹)','Fixed cost per store per day (₹)','Average stores in the quarter')]
table(s,6.83,1.72,6.0,[2.6,3.4],[['Step','Working'],['A store earns a day',f'{n(so)} orders × ₹{mm:.2f} = ₹{n(so*mm)}'],['A store costs a day',f'₹{n(fx)} fixed'],['All stores, a year',f'{n(st_)} stores × 365 × ₹{n(so*mm-fx)} = +{n(rc("Profit from stores before central overhead"))}'],['Less central overhead','−1,200 (our estimate)'],['**Minutes EBITDA**','**'+n(rc('Minutes EBITDA'))+'**'],['Average store to break even',f'1,344 stores must earn 1,200: ~{n(R(over,10))} orders a day']],.4,12,12.5,.32)
tb(s,.5,4.85,6,.3,'Why working capital outflow should fall',14.5,NAVY,True)
table(s,.5,5.17,6.0,[.8,.95,4.3],[['Year','Outflow','Reason'],['FY26','3,556','2,499 of extra stock and 1,057 of other items'],['FY28','1,000','Stock build-up stops; other items stay about the same'],['FY29','500','Pincode planning and faster collections; not yet proven']],.44,12,12.5,.32)
tb(s,6.83,4.85,6,.3,'If Minutes stores fill more slowly',14.5,NAVY,True)
ge=[('No growth','Orders per store +0.0% a quarter'),('2.5% a quarter','Orders per store +2.5% a quarter'),('5% a quarter (base)','Base')]
table(s,6.83,5.17,6.0,[2.3,1.2,1.4,1.1],[['Orders per store','Breakeven','Q4 FY29','Equity']]+[[l,EV[k]['breakeven'],n(EV[k]['q4fy29']),n(EV[k]['equity'])] for l,k in ge],.29,12,12.5,.32)
tb(s,6.83,6.42,6.0,.5,'Instamart managed 2.5% a quarter to Q1 FY27, then 9.5% in one quarter. So 5% is a stretch.',12.5)
s=slide('Appendix 10: How the simulation works, and what ad economics could change','Odds are model-implied: they follow from our ranges and links, not from observed data. Source: team simulation; script and seed are listed in the workbook.','Reproduce with tests/mc/mc.py, seed 20270101. The workbook sheet Simulation method lists the range of every input and the strength of every link. The first version left ad growth and ad margin independent; linking them moved the Q4 FY29 odds by about one point.','A10')
table(s,.5,1.42,7.1,[2.0,5.1],[['Question','Answer'],['Shape of each input','PERT curve: our base is the most likely value; our downside and upside are the 10th and 90th percentiles'],['Are inputs linked?','Yes: growth from year to year, ads with core sales, team execution, borrowing cost with results'],['Ad growth and margin','Linked at 0.4, with reinvestment, because a price war would hurt all three'],['Minutes orders and profit per order','Linked at 0.3; central overhead with orders at 0.2'],['GST bill','25% chance of ₹1,500-2,000 crore, paid in FY28'],['Cash and debt','Cash never falls below ₹4,000 crore. Each run finds the equity that holds debt at its FY27 level. No lender limit is applied'],['Same equations as the workbook?','Yes: 688 results match. That checks arithmetic, not assumptions'],['Not included','Seasons, rival shocks, a full seller fee cut']],.62,12.5,12.5,.36)
tb(s,7.9,1.38,4.93,.3,'Stronger ad links barely move the odds',14.5,NAVY,True)
table(s,7.9,1.72,4.93,[1.7,1.05,1.05,1.2],[['Link strength','Q2 FY29','Q4 FY29','80% equity']]+[[l,pp(AL_[k]['P before Q2 FY29']),pp(AL_[k]['P before Q4 FY29']),n(R(AL_[k]['equity P80']))] for l,k in (('0 (independent)','0.0'),('0.4 (used)','0.4'),('0.7','0.7'))],.36,12.5,12.5,.36)
tb(s,7.9,3.5,4.93,.3,'Breakeven by ad margin and reinvestment',14.5,NAVY,True)
table(s,7.9,3.84,4.93,[1.5,1.15,1.15,1.15],[['Ad margin']+[f'{x*100:.0f}% spent' for x in AG['reinvest']]]+[[f'{m_*100:.0f}%'+(' (base)' if m_==.5 else '')]+[c['breakeven'] for c in row] for m_,row in zip(AG['margin'],AG['cells'])],.36,12.5,12.5,.36)
card(s,7.9,5.85,4.93,1.06,'What to take from this',['Ad margin is the number to confirm first with management.'],bullet=False)
s=slide('Appendix 11: Milestones, self-funding and the Minutes decision, tested',f'₹ crore. Yearly cash is before equity and asset sales. EBITDA is before stock option cost. Q1 FY32 extends the FY30 trend beyond the model. Source: team model and simulation.',f'The three named events explain about 47% of the extra money needed across cases above the base amount, and fully explain only a third of the cases the standby line covers. That is why weaker trading is now a trigger, but only once the downside cuts have started. Self-funding date: the run-rate must reach about 4,570 before stock option cost; if it keeps rising at the FY30 pace of about 425 a quarter it gets there in Q1 FY32, with a further gap of about 700 on the way. That is an extension beyond the model. A listing after breakeven, or a further Ekart sale, could fill it. The breakeven split by milestone is partly built in, because the model has no quarterly noise; real milestones will separate good and bad paths less cleanly.','A11')
tb(s,.5,1.38,6,.3,'1  Do the milestones release money at the right time?',14.5,NAVY,True)
bp,bm=KJ['need_if_both_pass'],KJ['need_if_missed']
table(s,.5,1.72,6.0,[2.6,1.7,1.7],[['In our simulation','Both met','One missed'],['Share of cases',pp(KJ['both']),pp(1-KJ['both'])],['Breakeven by Q4 FY29',pp(KJ['be_q4fy29_if_pass']),pp(KJ['be_q4fy29_if_missed'])],['Equity, middle case',n(R(bp[0])),n(R(bm[0]))],['Equity, 80% of cases',n(R(bp[1])),n(R(bm[1]))]],.36,12.5,12.5,.36)
tb(s,.5,3.62,6.0,.5,'They separate good paths from bad. But bad paths need more money, so a missed milestone must start cuts, not just stop the cheque.',12.5)
tb(s,6.83,1.38,6,.3,'2  When does Flipkart fund itself?',14.5,NAVY,True)
yy=KJ['years']; oth=lambda y:y['before_sales']-y['ebitda']-y['interest']
table(s,6.83,1.72,6.0,[2.7,1.1,1.1,1.1],[['Yearly cash','FY28','FY29','FY30'],['EBITDA']+[n(y['ebitda']) for y in yy[1:]],['Interest']+[n(y['interest']) for y in yy[1:]],['Investment and other']+[n(oth(y)) for y in yy[1:]],['**Cash before new money**']+['**'+n(y['before_sales'])+'**' for y in yy[1:]]],.36,12.5,12.5,.36)
tb(s,6.83,3.62,6.0,.5,f'Not by FY30. Debt is still {KJ["debt_to_ebitda_exit"]:.1f}x EBITDA then. At the FY30 pace, cash turns positive around Q1 FY32.',12.5)
tb(s,.5,4.35,6,.3,'3  Why not leave Minutes now?',14.5,NAVY,True)
lv=KJ['leave']; lr=lambda t,k:[t,lv[k]['breakeven'],n(lv[k]['q4fy29']),n(lv[k]['equity'])]
table(s,.5,4.69,6.0,[2.7,1.1,1.1,1.1],[['Choice','Breakeven','Q4 FY29','Equity'],lr('Our plan','Our plan'),lr('Leave from Q3 FY28','Leave Minutes from Q3 FY28'),lr('Keep, 2.5% order growth','Our plan, Minutes grows 2.5% a quarter'),lr('Keep, overhead of 2,000','Our plan, Minutes overhead 2,000')],.36,12.5,12.5,.36)
card(s,6.83,4.4,6.0,2.5,'What we conclude',[f'Keeping Minutes costs one quarter and ₹{n(lv["Our plan"]["equity"]-lv["Leave Minutes from Q3 FY28"]["equity"])} crore of equity','We pay that to keep a place in quick commerce, but only until Q2 FY29','If the average store is not above 1,025 orders a day by then, we hand it over','A listing after breakeven should repay debt first'],size=13,gap=4)
s=slide('Appendix 12: Legal limits the plan respects','Source: Khaitan & Co; Argus Partners; Mirvo Legal; Taxmann; Cyril Amarchand Mangaldas; TaxGuru; LiveLaw; pre-case p.20. This is not legal advice.','Counsel should confirm each point.','A12')
table(s,.5,1.42,12.33,[2.2,5,5],[['Area','What applies','What we changed'],['Foreign-owned marketplaces','Can\'t own or control sellers\' stock; services must be fair and arm\'s-length','Demand planning only recommends placement, on equal terms for all sellers'],['Dark stores','Trade bodies have asked for scrutiny of quick-commerce stocking','Openings pause and sellers hold the stock if rules tighten'],['Customer data','Main privacy duties start about 13 May 2027; no exemption for group companies','Shared login is optional, with consent for each purpose'],['Listing','At ₹1-5 lakh crore value, the public offer must be at least ₹6,250 crore and 2.75%','Listing only after breakeven; loss-making route kept as a fallback'],['Employee options','Leavers can keep vested options, subject to company terms','Former staff join a capped window'],['Competition case','High Court judgment reserved in April 2026; no later ruling found','No preferred-seller terms; published fee card'],['GST on delivery','5% without input credit since 1 Nov 2026; past exposure is disputed','₹150 crore a year absorbed in the base case']],.64,12.5,12.5,.4)
s=slide('Appendix 13: Main sources','Read on 29 December 2026. Checked in company documents: Walmart Q2 and Q3 FY27, Swiggy Q1 FY27. Flipkart figures are press reports of its filings, which we did not open.','The workbook gives the source or reasoning beside each case fact and assumption.','A13')
src=[['Topic','Source'],['Case facts','Indian Case Challenge 2027 Pre-Case, Business Club, IIT Kharagpur'],['Group costs and stock options','startupfox.in (18 Oct 2026); bwdisrupt.com and inc42.com (16 Oct 2026)'],['Cleartrip, Myntra, super.money','entrackr.com and inc42.com FY26 reports; Adani Enterprises FY25 accounts'],['Ekart and peer values','inc42.com; screener.in and stockanalysis.com market data (28-29 Dec 2026)'],['Minutes','indianretailer.com (28 Dec 2026); storyboard18.com on UBS (6 Sept 2026); techcrunch.com (22 Aug 2026)'],['Blinkit and Instamart','Swiggy Q1 FY27 letter; press reports of Q2 FY27 letters; Mint on Instamart stores; bestmediainfo.com on Elara (Dec 2026)'],['Seller fees and failed deliveries','seller.flipkart.com; globalwebsters.com; clickpost.ai; upstox.com (Aug 2026); JM Financial (Jan 2026)'],['Rivals\' seller terms and growth','sell.amazon.in; press.aboutamazon.com (Mar 2026); inc42.com; Meesho filings; businesstoday.in (6 Nov 2026)'],['Demand response and seller programmes','NBER working papers 20052 and 18018; Mercado Libre filing (Oct 2025); easystore.co on Shopee'],['Demand planning','ideas.repec.org: INFORMS Journal on Applied Analytics, vol. 56 (2026)'],['Refunds, support and loyalty','phys.org on Marketing Science (2026); techcrunch.com on Meesho (2024); lapaas.com on Tata Neu'],['Shoppers','Bain with Flipkart, How India Shops Online 2026'],['Walmart on Flipkart','Walmart Q2 and Q3 FY27 earnings releases (20 Aug and 19 Nov 2026)'],['Leadership and staff shares','corporate.walmart.com (3 Dec 2026); indianstartupnews.com (5 Dec 2026); hrkatha.com (Oct 2026)']]
table(s,.5,1.42,12.33,[3,9.3],src,.36,12,12.5,.36)
prs.core_properties.title='Flipkart turnaround plan'; prs.core_properties.author=''
prs.save('ICC27_Flipkart_Solution.pptx'); print('slides',len(prs.slides))
