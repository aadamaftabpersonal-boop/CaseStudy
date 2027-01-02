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
pal=dict(dk1='1E2638',lt1='FFFFFF',dk2='0C1E4A',lt2='F5F7FC',accent1='0C1E4A',accent2='FFC533',accent3='2356E0',accent4='A3B2CE',accent5='D14B3A',accent6='14805E',hlink='0D7285',folHlink='6246C2')
for k,v in pal.items():
    e=x.find(f'.//{a}{k}'); 
    for c in list(e): e.remove(c)
    etree.SubElement(e,a+'srgbClr').set('val',v)
for tag,ff in (('majorFont','Franklin Gothic Medium'),('minorFont','Calibri')): x.find(f'.//{a}{tag}/{a}latin').set('typeface',ff)
th._blob=etree.tostring(x,xml_declaration=True,encoding='UTF-8',standalone=True)
NAVY,YEL,BLUE,GREY,RED,GRN,INK,WHT,PALE=T.ACCENT_1,T.ACCENT_2,T.ACCENT_3,T.ACCENT_4,T.ACCENT_5,T.ACCENT_6,T.TEXT_1,T.BACKGROUND_1,T.BACKGROUND_2
TEAL,VIO=T.HYPERLINK,T.FOLLOWED_HYPERLINK; lay=prs.slide_layouts[5]
master.background.fill.solid(); master.background.fill.fore_color.theme_color=PALE; master.background.fill.fore_color.brightness=0
def shade_(fill,c,light=0.0,dark=-.35,angle=300):
    fill.gradient(); fill.gradient_angle=angle
    for st,br in zip(fill.gradient_stops,(dark,light)):
        st.color.theme_color=c
        e=st._gs.find(qn('a:schemeClr'))
        for q in list(e): e.remove(q)
        if br<0: etree.SubElement(e,qn('a:lumMod')).set('val',str(int((1+br)*100000)))
for ph in list(lay.placeholders):
    if ph.placeholder_format.type==1 or ph.placeholder_format.idx==0:
        ph.left,ph.top,ph.width,ph.height=I(.5),I(.56),I(12.33),I(.66)
        bp=ph.text_frame._txBody.find(qn('a:bodyPr')); bp.set('anchor','ctr'); bp.set('lIns','0')
        for c in list(bp): bp.remove(c)
        ls=ph.text_frame._txBody.find(qn('a:lstStyle')); 
        for c in list(ls): ls.remove(c)
        l=etree.SubElement(ls,qn('a:lvl1pPr')); l.set('algn','l'); d=etree.SubElement(l,qn('a:defRPr')); d.set('sz','2600'); d.set('b','0'); f=etree.SubElement(etree.SubElement(d,qn('a:solidFill')),qn('a:schemeClr')); f.set('val','accent1')
    else: ph._element.getparent().remove(ph._element)
def runs(p,t,size,color,bold):
    for k,part in enumerate(str(t).split('**')):
        if part:
            r=p.add_run(); r.text=part; r.font.size=Pt(size); r.font.bold=bold or k%2==1; r.font.color.theme_color=color
def tb(s,x,y,w,h,t,size=13,color=INK,bold=False,al=AL.LEFT,an=AN.TOP,gap=5,bullet=False,serif=False):
    b=s.shapes.add_textbox(I(x),I(y),I(w),I(h)); f=b.text_frame; f.word_wrap=True; f.vertical_anchor=an
    f.margin_left=f.margin_right=f.margin_top=f.margin_bottom=0
    for i,q in enumerate(t if isinstance(t,list) else [t]):
        p=f.paragraphs[0] if i==0 else f.add_paragraph(); p.alignment=al; p.space_after=Pt(gap); runs(p,q,size,color,bold)
        if bullet:
            pp=p._p.get_or_add_pPr(); pp.set('marL','171450'); pp.set('indent','-171450'); c=etree.SubElement(pp,qn('a:buChar')); c.set('char','•')
    if serif:
        for p in f.paragraphs:
            for r in p.runs: r.font.name='+mj-lt'; r.font.bold=False
    return b
def box(s,x,y,w,h,fill=PALE,shape=None):
    full=x==0; small=min(w,h)<.3
    b=s.shapes.add_shape(shape or (SH.RECTANGLE if full or small else SH.ROUNDED_RECTANGLE),I(x),I(y),I(w),I(h)); b.shadow.inherit=False
    if not full and not small and shape is None: b.adjustments[0]=min(.5,.09/min(w,h))
    b.line.fill.background()
    if fill==PALE and not full:
        b.fill.solid(); b.fill.fore_color.theme_color=WHT; b.line.color.theme_color=GREY; b.line.color.brightness=.55; b.line.width=Pt(.75)
    elif full: b.fill.solid(); b.fill.fore_color.theme_color=GREY; b.fill.fore_color.brightness=.72
    elif small or fill in (WHT,YEL): b.fill.solid(); b.fill.fore_color.theme_color=fill
    else: shade_(b.fill,fill)
    return b
def tint(cell,c,br=.86): cell.fill.solid(); cell.fill.fore_color.theme_color=c; cell.fill.fore_color.brightness=br; e=cell.fill._xPr.find(qn('a:solidFill')+'/'+qn('a:schemeClr')); q=etree.Element(qn('a:satMod')); q.set('val','100000' if c in (YEL,BLUE,RED) and c!=TEAL else '45000'); e.insert(0,q)
def line(s,x1,y1,x2,y2,c=GREY,w=1.25):
    l=s.shapes.add_connector(1,I(x1),I(y1),I(x2),I(y2)); l.line.width=Pt(w); l.line.color.theme_color=c; z=l._element.find('.//'+qn('a:effectRef')); z.set('idx','0'); return l
def arrow(s,*a):
    l=line(s,*a,INK); e=etree.SubElement(l.line._get_or_add_ln(),qn('a:tailEnd')); e.set('type','triangle'); return l
def rule(s,x,y,w,c=GREY,dash=False):
    l=line(s,x,y,x+w,y,c,.75)
    if dash: l.line.dash_style=4
def receipt(s,x,y,w,h,teeth=18):
    """white till receipt with a torn bottom edge"""
    d=w/teeth; fb=s.shapes.build_freeform(I(x),I(y),scale=1.0); pts=[(x+w,y),(x+w,y+h)]+[(x+w-d*(k+.5*(m+1)),y+h-(.11 if m==0 else 0)) for k in range(teeth) for m in (0,1)]+[(x,y)]
    fb.add_line_segments([(I(a),I(b)) for a,b in pts],close=True); q=fb.convert_to_shape(); q.fill.solid(); q.fill.fore_color.theme_color=WHT; q.line.fill.background(); q.shadow.inherit=False; return q
def fixplot(ch,x,y,w,h):
    pl=ch._chartSpace.find('.//'+qn('c:plotArea')); lo=pl.find(qn('c:layout'))
    if lo is None: lo=etree.Element(qn('c:layout')); pl.insert(0,lo)
    for c in list(lo): lo.remove(c)
    m=etree.SubElement(lo,qn('c:manualLayout'))
    for k,v in (('layoutTarget','inner'),('xMode','edge'),('yMode','edge'),('x',x),('y',y),('w',w),('h',h)): etree.SubElement(m,qn('c:'+k)).set('val',str(v))
def card(s,x,y,w,h,title,body,fill=PALE,size=14,tc=NAVY,bc=INK,bullet=True,ts=14.5,gap=5):
    box(s,x,y,w,h,fill); tb(s,x+.18,y+.12,w-.36,.32,title,ts,tc,True,serif=True); tb(s,x+.18,y+.5,w-.36,h-.6,body,size,bc,bullet=bullet,gap=gap)
import re
NUM=re.compile(r'^(Over )?[+−₹]*[\d,.]+[%x]?$')
def table(s,x,y,w,cols,rows,rh,size=11.5,hs=12,hh=.36,bold0=True,shade=None,num=True,serif0=None,hserif=False):
    if any(abs(x-v)<.001 for v in (.42,4.6,3.82,9.37,6.75)): x+=.08; w-=.08
    t=s.shapes.add_table(len(rows),len(cols),I(x),I(y),I(w),I(hh+rh*(len(rows)-1))); g=t.table; k=w/sum(cols)
    tp=g._tbl.tblPr; tp.set('bandRow','0'); st=tp.find(qn('a:tableStyleId')); st.text='{2D5ABB26-0587-4C30-8999-92F81FD0307C}'
    R_=[num and c>0 and all(NUM.match(str(q[c]).replace('**','')) for q in rows[1:]) for c in range(len(cols))]
    for i,c in enumerate(cols): g.columns[i].width=I(c*k)
    for r,row in enumerate(rows):
        g.rows[r].height=I(hh if r==0 else rh)
        for c,v in enumerate(row):
            z=g.cell(r,c); z.margin_left=I(.08); z.margin_right=I(.2 if R_[c] and c<len(cols)-1 else .08); z.margin_top=z.margin_bottom=I(.025); z.vertical_anchor=AN.MIDDLE
            if r==0: tint(z,BLUE,.86)
            elif str(row[0]).replace('**','').startswith(('Our plan','Base plan')): tint(z,YEL,.8)
            else: z.fill.solid(); z.fill.fore_color.theme_color=WHT
            p=z.text_frame.paragraphs[0]; z.text_frame.word_wrap=True; runs(p,v,hs if r==0 else size,NAVY if r==0 else INK,r==0 or (c==0 and bold0))
            if R_[c]: p.alignment=AL.RIGHT
            if (r==0 and hserif) or (c==0 and r and serif0):
                for q in p.runs:
                    q.font.name='+mj-lt'; q.font.bold=False; q.font.color.theme_color=NAVY
                    if c==0 and serif0: q.font.size=Pt(serif0)
            pr=z._tc.get_or_add_tcPr(); ln=etree.Element(qn('a:lnB')); ln.set('w','6350'); q=etree.SubElement(etree.SubElement(ln,qn('a:solidFill')),qn('a:schemeClr')); q.set('val','accent4')
            for k_,v_ in (('lumMod','45000'),('lumOff','55000')): etree.SubElement(q,qn('a:'+k_)).set('val',v_)
            pr.insert(0,ln)
    return g
num=[0]
SEC={0:('Delivery and risk',NAVY),1:('Question 1: Money and businesses',T.ACCENT_3),2:('Question 2: Sellers',TEAL),3:('Question 3: Customers',VIO)}
def slide(title,src,notes,page=None,sec=0):
    global BLUE
    s=prs.slides.add_slide(lay); num[0]+=1; tag,c=SEC[sec]; BLUE=T.ACCENT_3 if sec==0 else c
    if ': ' in title and (page or title.startswith('Executive summary')): tag,title=title.split(': ',1); title=title[0].upper()+title[1:]; c=NAVY if page else T.ACCENT_3
    s.shapes.title.text=title
    if page: s.shapes.title.text_frame.paragraphs[0].runs[0].font.size=Pt(24)
    w_=.34+len(tag)*.083; b=s.shapes.add_shape(SH.ROUNDED_RECTANGLE,I(.5),I(.27),I(w_),I(.28)); b.adjustments[0]=.5; b.shadow.inherit=False; b.line.fill.background(); b.fill.solid(); b.fill.fore_color.theme_color=c; b.name='Section tag'
    f=b.text_frame; f.margin_left=f.margin_right=f.margin_top=f.margin_bottom=0; f.vertical_anchor=AN.MIDDLE; f.word_wrap=False; p=f.paragraphs[0]; p.alignment=AL.CENTER; runs(p,tag,11.5,WHT,True)
    for z in (tb(s,.5,7.06,11.6,.3,src,10 if page else 11,INK),tb(s,12.33,7.06,.5,.3,page or str(num[0]),11,INK,al=AL.RIGHT)):
        for r in z.text_frame.paragraphs[0].runs: r.font.color.brightness=.35
    s.notes_slide.notes_text_frame.text=notes; return s
def style(ch,size=11,legend=False,val=False):
    ch.font.size=Pt(size); ch.font.color.theme_color=INK; ch.has_title=False; ch.has_legend=legend
    if legend: ch.legend.position=LP.BOTTOM; ch.legend.include_in_layout=False
    ch.category_axis.has_major_gridlines=False; ch.category_axis.format.line.color.theme_color=GREY; ch.category_axis.tick_label_position=TL.LOW
    v=ch.value_axis; v.visible=val; v.has_major_gridlines=val
    if val: v.major_gridlines.format.line.color.theme_color=PALE; v.format.line.fill.background(); v.tick_labels.number_format='#,##0'; v.tick_labels.number_format_is_linked=False
def colour(se,c): se.format.fill.solid(); se.format.fill.fore_color.theme_color=c
def bars(s,x,y,w,h,cats,series,cols,legend=False,size=11,gap=60,labels=True,horiz=False):
    box(s,max(x,.5),y,w-max(0,.5-x),h)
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
    box(s,max(x,.5),y+.03,w-max(0,.5-x),h); ch,rows,(mx,mn)=waterfall(s,x,y,w,h,steps,size,gap)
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
RV=json.load(open('tests/review.json')); SF=RV['self']; SHR=RV['share']; KP=RV['keep']; LT=RV['late']; CH=RV['chase']; G31=RV['fy31']['gap']
SN=['Large brand','Small seller','Tier 2+ value']; ERQ=DN['equity']; MN=DN['minutes']; BRW=DN['bridge']
fo,co,pk=[SG['All segments'][k]['p10_50_90'][1] for k in ('fee_only','core','package')]
TM=json.load(open('tests/team.json')); WM,SH_,CHO=TM['walmart'],TM['selfhelp'],TM['choices']; STB=P80-R(eqt); sl=STR['slippage']['2Q, about 100 a quarter while waiting']; sx=STR['scenarios']
QR=lab_row('Chart data: run-rate before stock option cost'); QN=[S[f'A{QR+1+i}'].value for i in range(16)]; QV=[S[f'C{QR+1+i}'].value for i in range(16)]; f26=W['Checks']['C5'].value
fy29=sum(QV[8:12])/4; odds=lambda q:pp(MCH['cum_before'][MCR['quarters'].index(q)])
import sys as _s; _s.path.insert(0,'tests'); _s.dont_write_bytecode=True
import engine as EG
def case(**k):
    F_,S_,C_=EG.load(); q_=EG.run(F_,{**S_['Base'],**k},C_,plan=True); return EG.Q[int(EG.breakeven(q_['runrate_before']))],float(q_['equity'].sum())
M19,W20=case(mov=1900.),case(comm=2000/6719); assert M19[0]==W20[0]=='Q4 FY29' and R(M19[1])==16100 and round(W20[1])==15888
# ---- title
def dark(title,sub,foot,notes):
    global BLUE
    BLUE=T.ACCENT_3; s=prs.slides.add_slide(lay); num[0]+=1; shade_(s.background.fill,BLUE,0,-.68,330)
    for x_,y_,d_,al_ in ((6.9,-1.1,7.6,9),(9.3,3.2,6.2,10)):
        o=s.shapes.add_shape(SH.OVAL,I(x_),I(y_),I(min(d_,13.333-x_) if 0 else d_),I(d_)); o.line.fill.background(); o.shadow.inherit=False; o.fill.solid(); o.fill.fore_color.theme_color=WHT; e=o.fill._xPr.find('.//'+qn('a:schemeClr')); etree.SubElement(e,qn('a:alpha')).set('val',str(al_*1000)); o.name='Background shape'
    t=s.shapes.title; t.left,t.top,t.width,t.height=I(.7),I(1.1),I(6.9),I(2.5); t.text=title
    for r in t.text_frame.paragraphs[0].runs: r.font.size=Pt(50); r.font.color.theme_color=WHT
    tb(s,.7,3.8,6.6,.5,sub,18,YEL); tb(s,.7,6.3,6.6,.4,foot,13,WHT); s.notes_slide.notes_text_frame.text=notes; return s
def promises(s):
    receipt(s,8.35,.75,4.2,6.0); tb(s,8.65,1.05,3.6,.4,'Three promises',20,NAVY,True,serif=True); tb(s,8.65,1.47,3.6,.3,'Each one can be checked',13)
    for i,(a_,b_,c_) in enumerate((('To investors','No target met,\nno next payment','Checked by: quarterly results'),('To sellers','We miss your pickup,\nwe pay you ₹30','Checked by: the pickup scan'),('To shoppers','Your prepaid order is late,\nyou get ₹30 (trial)','Checked by: the delivery scan'))):
        y=2.0+i*1.47; rule(s,8.65,y,3.6,dash=True); tb(s,8.65,y+.14,3.6,.25,a_,12.5,BLUE,True); tb(s,8.65,y+.4,3.6,.6,b_.split('\n'),15,NAVY,True,gap=0); tb(s,8.65,y+1.02,3.6,.25,c_,12)
promises(dark('Fix the core,\vslow the bets,\vkeep the promise','A turnaround plan for Flipkart\'s board and incoming CEO','Indian Case Challenge 2027, Pre-Case, January 2027','We advise the board of Flipkart. One idea holds the three answers together: money goes first to what already works, every new bet has to prove itself, and when Flipkart lets a seller down, Flipkart pays.'))
# ---- exec summary
s=slide('Executive summary: break even in FY29, with promises we can prove','₹ crore. Breakeven is a quarterly EBITDA run-rate, annualised, before non-cash stock option cost. Source: pre-case; press reports of filings; team model.','The whole answer on one page: when breakeven comes, what we do on each of the three questions, and what we ask the board to approve. We show both breakeven measures. Stock option cost is not paid in cash, so our target leaves it out; counting it, we do not break even by FY30. Walmart has not published which measure it uses, so the first request is one agreed definition. A 5% trial costs about 217 crore a year in lower fees; 1,130 is the cap for any wider rollout.')
box(s,.5,1.4,3.75,5.45,BLUE); tb(s,.75,1.55,3.3,.85,be,46,YEL,True,serif=True); tb(s,.75,2.42,3.3,.3,'breakeven in our base case',15,WHT,True); tb(s,.75,2.73,3.35,.9,f'{odds("Q2 FY29")} likely by then, {odds("Q4 FY29")} by the end of FY29. March 2027 is not possible. After stock option cost, we are still ₹{n(-g("Run-rate after stock option cost, Q4 FY30","C"))} crore short in Q4 FY30.',12.5,WHT)
for i,(a_,b_) in enumerate((('₹5,891 crore','lost in FY26 (EBITDA), or ₹2,969 crore before stock option cost'),(f'₹{n(R(eqt))} crore',f'from Walmart in steps through FY30. FY31 needs about ₹{n(R(G31,10))} crore more, from standby'),('₹12 to ₹27','a small seller\'s profit on one ₹1,200 order, with no new fee'))):
    y=3.74+i*1.0; rule(s,.75,y,3.25,WHT); tb(s,.75,y+.1,3.3,.4,a_,20,WHT,True,serif=True); tb(s,.75,y+.48,3.25,.5,b_,12.5,WHT)
table(s,4.6,1.4,8.23,[1.35,3.5,2.15,1.25],[['','What we do','Our promise','The proof'],
['Money','Keep Ekart. Keep and fix Myntra. Sell most of Cleartrip. Halve super.money marketing. Pause new Minutes stores.','**No target met, no next payment from Walmart**','Quarterly results'],
['Sellers','No extra delivery fee; shared pickups instead. Earn more from ads and brand data. Loans through partners.','**We miss the pickup, we pay the seller ₹30**','Pickup scan'],
['Customers','Better size help. One return and refund tracker. One rewards plan for all apps.','**Prepaid order late, the shopper gets ₹30 (trial)**','Delivery scan']],1.0,13,12.5,.34,serif0=15)
tb(s,4.68,4.98,8,.35,'What we ask the board to approve',16,NAVY,True,serif=True)
for i,(t,b_) in enumerate((('Target','Move breakeven to FY29, with one agreed definition'),('Funding',f'₹{n(R(eqt))} crore in steps, ₹{n(STB)} crore on standby'),('Cleartrip','Start a majority sale; expect little cash'),('Minutes','Pause openings; keep or leave by Q2 FY29'),('Sellers',f'A 5% trial first; any rollout capped at ₹{n(R(reinv,10))} crore a year'))):
    x0=4.68+i*1.64; tb(s,x0,5.45,1.5,.3,t,13.5,BLUE,True); tb(s,x0,5.74,1.47,1.1,b_,12.5)
# ---- 1 breakeven
s=slide(f'Breakeven by March 2027 is not possible; our plan reaches it in {be}','₹ crore. Each quarter\'s EBITDA times four, before stock option cost, base case. Source: pre-case p.11-13, 21; team model; 200,000 simulated outcomes (Appendix 4).',f'FY26 EBITDA was -5,891 crore, or -2,969 before 2,922 of stock option cost that is not paid in cash. The improvement from FY25 to FY26 was {n(f26)} crore in a full year. FY27 has under three months left. The loss widens from Q2 FY27 because we set aside about 1,344 crore a year for the two commission waivers, most recently fashion in July 2026, and delivery GST starts in November 2026. Seasonality is ignored, so read quarters as run-rates. After stock option cost, breakeven comes after FY30. Odds come from our own input ranges. The full bridge from FY26 to Q4 FY29 is in Appendix 5.',sec=1)
tb(s,.5,1.45,2.15,.3,'Why not FY27',15,NAVY,True,serif=True); tb(s,.5,1.78,2.1,1.2,f'EBITDA improved ₹{n(f26)} crore in all of FY26. Only three months are left.',13)
tb(s,.5,3.1,2.15,.3,'What it leans on',15,NAVY,True,serif=True); tb(s,.5,3.43,2.1,1.2,'If ads grow 5% a year from FY28, not 13-18%, it slips to Q1 FY30.',13)
CX,CY,CH_=2.83,1.35,3.5; ch=bars(s,CX,CY,10,CH_,QN,[('Run-rate before stock option cost',QV)],[RED],size=11,gap=28); fixplot(ch,0,.05,1,.85); ch.value_axis.maximum_scale=3400; ch.value_axis.minimum_scale=-4400
for i,v in enumerate(QV):
    if v>0: f=ch.series[0].points[i].format.fill; f.solid(); f.fore_color.theme_color=GRN
tb(s,3.85,1.75,2.4,.5,['Walmart\'s target date','March 2027'],12.5,INK,True,AL.CENTER,gap=0); line(s,5.05,2.2,5.05,2.66,INK)
tb(s,7.3,1.43,2.95,.5,['First quarter above zero','Q2 FY29'],12.5,GRN,True,AL.CENTER,gap=0); line(s,8.77,1.88,8.77,2.33,GRN)
yr=lambda y:n(g(f'Run-rate before stock option cost, Q4 FY{y}','C')); ya=lambda y:n(g(f'Run-rate after stock option cost, Q4 FY{y}','C'))
table(s,.42,4.95,12.41,[2.41,2.5,2.5,2.5,2.5],[['Last quarter of','FY27','FY28','FY29','FY30'],
['What changes','Openings pause; Cleartrip sale starts; controls set','Cleartrip sold; marketing, freight and overhead savings begin','Seller services and Myntra savings build up','Ads and freight gains add up; Minutes loss halves'],
['Before stock option cost']+[yr(y) for y in (27,28,29,30)],['After stock option cost']+[ya(y) for y in (27,28,29,30)],
['Chance of breakeven']+['**'+('Under 1%' if MCH['cum_before'][MCR['quarters'].index(f'Q4 FY{y}')]<.01 else odds(f'Q4 FY{y}'))+'**' for y in (27,28,29,30)]],.3,12.5,13,.32,num=False).rows[1].height=I(.5)
# ---- 2 portfolio
s=slide('Keep Ekart and Myntra, sell most of Cleartrip, and slow the costly bets','₹ crore. Score is out of 5, on team judgement. Gains are yearly, at the Q4 FY29 pace. Sales and share are our estimates. Source: pre-case p.14-17; Entrackr; Inc42; team model.',f'Scores: cash flow 30%, synergy with the group 25%, low capital need 20%, return on capital 15%, low risk 10%. Team judgement, documented in the workbook. Ranks hold when return on capital is weighted 30%, except that Minutes and super.money tie. Cleartrip, super.money and Myntra together close about {gap}% of the 2,969 gap. Market share: the case puts market growth at 19-21% and Flipkart at 50-60% of sales. Quick commerce is about 16-17% of online sales (Bain with Flipkart, April 2026) and the case says it brings 45-50% of new sales. Take it out and the rest grows about 14% a year. Counting quick commerce, our share falls from about 55% to about 43% by FY30, because we choose not to chase store openings. Moving ad reinvestment from 30% to 45% delays breakeven one quarter and adds about 1,545 crore to the need. We assume sales grow as fast as marketplace and delivery income. Why we accept the lower total share: 100 openings a month through FY28 would lift FY30 share by only {(CH["share_chase"]-CH["share_plan"])*100:.1f} points, because new stores are emptier, and would delay breakeven to {CH["breakeven"]} and raise the need to {n(CH["equity"])}. Holding 55% through Minutes alone would take {CH["times_plan"]:.1f} times our planned FY30 Minutes sales. If we hand Minutes over, total share is about {CH["share_none"]*100:.0f}%. Cleartrip: FY26 net loss 805, EBITDA loss 640, revenue 198, net worth -3,066. We keep 30% of its loss in the plan for handover costs and any stake we keep. We count zero sale proceeds. If Flipkart had to pay 300 to close the sale, the Walmart need rises by 300. If nothing happens, breakeven moves to Q3 FY29. Myntra net loss includes a 137.5 deferred tax write-off. super.money: halving marketing saves about 170.',sec=1)
f1=lambda k:f'{int(sc[k][0]*10+.5+1e-6)/10:.1f}'
PV=[br['Advertising, after reinvestment']+br['Marketplace and logistics growth']+br['Zero-commission fashion']+br['Optional seller services'],br['Freight productivity'],br['Myntra'],br['super.money'],br['Minutes'],br['Cleartrip']]
RW=[('Marketplace, ads','Marketplace and ads','Scale',GRN,'The group depends on it; ads grew 31%','Put 30% of ad gains back into sellers and prices'),('Ekart','Ekart','Keep',GRN,'Carries 85-90% of deliveries; 69% of its revenue is Flipkart','Fill trucks, share pickups, rent out spare space'),('Myntra','Myntra','Keep and fix',BLUE,'Profit turned to loss, but ads grew 35%','Share warehouses and tech; cut costly marketing'),('super.money','super.money','Cut and partner',BLUE,'Spent ₹341 cr on marketing to earn ₹292 cr','Halve marketing; stay a loan marketplace'),('Minutes','Minutes','Slow and test',RED,'About 100 stores a month on borrowed money','No openings in FY28; judge store by store'),('Cleartrip','Cleartrip','Sell a majority',RED,'Lost ₹805 cr on ₹198 cr of revenue','Sell to a travel company; count ₹0 of cash')]
t_=table(s,.42,1.35,12.41,[1.65,.65,1.6,3.5,3.2,1.8],[['Business','Score','Decision','Why','What we do','Yearly gain by FY29']]+[[a_,f1(k_),'**'+d_+'**',w_,h_,''] for a_,k_,d_,_,w_,h_ in RW],.57,13,12.5,.36,num=False)
for i,(r_,v) in enumerate(zip(RW,PV)):
    t_.cell(i+1,2).text_frame.paragraphs[0].runs[0].font.color.theme_color=r_[3]; tint(t_.cell(i+1,2),r_[3]); y=1.71+.57*i; L=max(.03,1.0*v/max(PV)); q=box(s,11.1,y+.17,L,.23,NAVY); tb(s,11.16+L,y+.18,.7,.28,'+'+n(v),12.5,NAVY,True)
assert 0<CH['share_chase']-CH['share_plan']<.01 and LT['0.025 hand over']['equity']<eqt
for x0,w0,t,b_ in ((.5,5.3,'Do we keep our lead?',f'Sales grow from ₹{RV["size"]["sales_fy26"]/1e5:.1f} to ₹{RV["size"]["sales_fy30"]/1e5:.1f} lakh crore by FY30. Our share slips from {SHR["other_share_now"]*100:.0f}% to {SHR["other_share_fy30"]*100:.0f}% outside quick commerce, and from {SHR["all_now"]*100:.0f}% to {SHR["all_fy30"]*100:.0f}% with it. **Opening 100 stores a month in FY28 would win back under 1 point and cost ₹{n(R(CH["equity"]-eqt,50))} crore more.**'),(6.2,3.1,'How we score','Cash flow 30%, help to the group 25%, low capital need 20%, return 15%, low risk 10% (Appendix 19).'),(9.73,3.1,'Quick gains or long-term',' Cut travel, marketing and new stores now. Protect Ekart, because it gives us delivery control.'.strip())):
    tb(s,x0,5.45,w0,.32,t,15,NAVY,True,serif=True); tb(s,x0,5.8,w0,1.15,b_,13)
# ---- 3 Minutes
LE0=KJ['leave']['Leave Minutes from Q3 FY28']['equity']; M=W['Minutes']; need=lab(M,'Average orders needed for stores to break even, before central overhead')
s=slide('Minutes: pause new stores, track every one, and test fashion in ten','1,025 = 45% × 1,300 (metro) + 55% × 800 (small city). 1,630 repays setup in 5 years at 12%. Failing case: 2.5% growth a quarter. Source: pre-case p.10, 15-18; UBS; afaqs!; Swiggy; model.',f'Skipping 1,200 openings at 2 crore each saves 2,400 crore in FY28. We then spend 480 on stores opened in FY29-FY30, so the net saving to FY30 is 1,920. Exit test: 1,200 orders a day is where our plan stands in Q2 FY29 (1,206). At that pace the network covers its central costs too around Q4 FY31, when it needs about 1,860 because more stores share them. Only about 56% of simulated cases pass, against 88% for a bar of 1,025, so leaving is a real possibility, and leaving brings breakeven forward. Growth of 4% a quarter, Instamart\'s recent pace, would not pass. Setup cost is assumed at 2 crore a store; the case says up to 2.5. The case gives about 100 openings a month, but press counts of 1,300 stores in late December suggest the pace has already slowed, so the real saving may be smaller. Our comparison is 1,200 openings in FY28 (100 a month) and then none, against no openings in FY28 and about 10 a month after. Base orders grow 5% a quarter from 900; at 2.5% the average store reaches 1,044 by Q2 FY29 and fails the exit test; with no growth it stays at 900. Even on plan, Minutes still loses about 830 crore a year at Q4 FY29. Instamart managed about 4% a quarter over five quarters. Price of waiting: against leaving from Q3 FY28, our plan costs one quarter and {n(eqt-LE0)} crore. If orders grow only 2.5% and we hand over from Q3 FY29, breakeven is Q3 FY29, two quarters later than leaving early, and the need is {n(LT["0.025 hand over"]["equity"])}. That counts no sale price and 0.5 crore a store to wind down. Even with no order growth the need is {n(LT["0 hand over"]["equity"])}. Ekart lost 26 crore in FY26, or 444 without other income. Leaving Minutes from Q3 FY28 would bring breakeven forward one quarter and cut the equity need by about {n(R(KJ["leave"]["Our plan"]["equity"]-KJ["leave"]["Leave Minutes from Q3 FY28"]["equity"],50))} crore (Appendix 11), so staying has a price and a deadline. M-Now figures are company or press claims: about 1.8 lakh styles in 12 cities, 80-90 stores, about 10% of Myntra orders in live areas. The point of the small test is that one clothing style needs several sizes, so a small store can hold only a few styles. We count no gain from the fashion test. Central cost: 1,200 is our estimate. Instamart spent about 2,730 crore in FY26 between its store contribution and its EBITDA (Swiggy KPI book), though Flipkart can share some of that with its main business. At 1,900 we need {n(M19[1]-eqt)} crore more, which the standby covers if nothing else goes wrong, and staying in Minutes then costs three quarters, not one.',sec=1)
tb(s,.5,1.38,6.2,.35,'The average store doesn\'t pay for itself yet',16,NAVY,True,serif=True); tb(s,.5,1.72,6,.28,'Orders a store gets or needs each day (today is an estimate)',12.5)
ch=bars(s,.4,2.03,6.2,1.86,['Average store today','Stores cover their own costs','Our exit test, Q2 FY29','Central costs covered (FY29)'],[('Orders',[900,need,1200,R(over,10)])],[GREY],size=12.5,gap=32,horiz=True)
for k_,c_ in ((0,YEL),(2,BLUE)): q=ch.series[0].points[k_].format.fill; q.solid(); q.fore_color.theme_color=c_
ch.value_axis.maximum_scale=2300; ch.value_axis.minimum_scale=0; fixplot(ch,.4,.06,.57,.88)
t_=table(s,.42,4.02,6.2,[1.05,2.5,3.05],[['Each store','Orders against breakeven','What happens'],['Invest','Above 100% for two quarters','Add a store, if it can reach 1,630'],['Fix','70-100%','Change range, staff and stock'],['Close','Under 70% for a year','Merge with a nearby store']],.36,13,12.5,.34)
for i,c_ in enumerate((GRN,BLUE,RED),1): t_.cell(i,0).text_frame.paragraphs[0].runs[0].font.color.theme_color=c_; tint(t_.cell(i,0),c_)
assert abs(1200*2-2400)<1 and R(mc)==1900
tb(s,.5,5.62,6.1,1.35,['**No openings in FY28 saves ₹2,400 crore:** 1,200 stores at ₹2 crore each.','**Exit test:** if the average store is under 1,200 orders a day in Q2 FY29, we hand Minutes over.'],13,gap=3)
tb(s,7.1,1.38,5.7,.35,'M-Now and Minutes: test before merging',16,NAVY,True,serif=True); tb(s,7.1,1.72,5.7,.3,'One style needs many sizes, and a small store can\'t hold them all.',13)
for i,(a_,b_) in enumerate((('10 stores','in two cities, for the first test'),('300 items','basics, innerwear and free-size accessories'),('1 in 10','is the most size requests that may be out of stock'))):
    x0=7.1+i*1.95; tb(s,x0,2.12,1.85,.45,a_,22,BLUE,True,serif=True); tb(s,x0,2.57,1.8,.5,b_,12.5)
tb(s,7.1,3.22,5.7,.5,'**If it beats the groceries it replaces,** add 50 stores. If not, keep the two apart and share only riders.',13)
LF=LT['0.025 hand over']; LE=KJ['leave']['Leave Minutes from Q3 FY28']; assert LF['breakeven']=='Q3 FY29' and LE['breakeven']=='Q1 FY29'
box(s,7.1,4.02,5.73,2.83,PALE); tb(s,7.33,6.25,5.3,.5,f'**If central costs are ₹1,900 crore, not ₹1,200 crore:** breakeven is {M19[0]} and we need ₹{n(R(M19[1]))} crore.',13); tb(s,7.33,4.13,5.3,.35,'Why wait until Q2 FY29?',16,NAVY,True,serif=True); tb(s,7.33,4.47,5.3,.3,'Quick commerce should bring 45-50% of new online sales.',13)
for i,(a_,b_) in enumerate(((f'₹{n(R(eqt-LE["equity"],50))} crore','and one quarter: the price of not leaving in FY28'),(f'{RV["chance"]["1200"]*100:.0f}%','of simulated cases pass. It takes 5% growth a quarter'),(LF['breakeven'],f'breakeven if it fails. We need ₹{n(R(LF["equity"]))} crore, inside our ask'))):
    x0=7.33+i*1.84; tb(s,x0,4.84,1.8,.42,a_,18,BLUE,True,serif=True); tb(s,x0,5.24,1.7,.9,b_,12.5)
_y=KJ['years'][1:]; use_=(-sum(y['buyback'] for y in _y),-sum(y['minutes'] for y in _y),KT[0]); assert abs(sum(use_)-rc('Use: Minutes setup, customer build and staff buybacks'))<1
PF=TM['proof']; NS=TM['new_store_orders']; assert round(NS,-1)==1630
# ---- 4 funding
CHO0=2639; WA,WN,W1=WM['Pays every step'],WM['Pays nothing'],WM['Pays the first step only']; shr=eqt/235000*100; assert 5.5<shr<6.5
s=slide(f'Walmart pays ₹{n(R(eqt))} crore through FY30; standby covers FY31\'s ₹{n(R(G31,10))} crore',f'₹ crore, base case. {SF["plan"]["quarter"]} extends the FY30 trend beyond the model. The steps are {shr:.0f}% of the lowest value estimate, 2,35,000. Source: pre-case p.13-14, 18-21; team model.',f'Self-funding means the yearly run-rate covers interest, investment, working capital and buybacks: about 4,590 crore before stock option cost. We end FY30 at 2,804 and gain about 425 a quarter, so it takes five more quarters. FY31 as a whole is {n(G31)} short, and our base ask does not include it. We pay it from the standby line, which therefore has to stay open to March 2031. If the standby is already used, selling 20% of Ekart brings about 2,639. If the run-rate improves at only half the FY30 pace, the FY31 gap is {n(RV["fy31"]["gap_at_half_pace"])}. Each faster step alone saves one quarter; all three together give {SF["all three"]["quarter"]}. If Walmart pays only the first step, FY30 debt is {n(W1["debt30"])}. Uses of cash are in Appendix 9. The base need is {n(eqt)} crore: {n(eq[0])} in FY28, {n(eq[1])} in FY29 and {n(eq[2])} in FY30. It is enough in only {pp(MCH["p_11100_enough"])} of simulated cases because the likely surprises mostly cost money. {n(P80)} covers 80%; that is {P80/2350:.0f}% of the lowest value estimate. The paused pre-IPO round was 18,800-23,500 crore, so the ask is large and we say so. Debt still rises by about 9,800 crore in FY27, before any equity arrives; Appendix 9 shows why. Selling 20% of Ekart in FY30 at 1.0x revenue would bring about 2,639 and cut the ask to {n(CHO["Ekart: 20% sold in FY30"]["equity"])}, but the plan does not count it. Remaining listed stakes are worth under 200 crore. Repaying 1,000 of debt saves about 100 a year at 10% and changes EBITDA by nothing. Self-help means leaving Minutes, halving staff buybacks, cutting other investment 15-30% and selling 20% of Ekart. Even then about {n(R(SH_["Sell 20% of Ekart in FY30"]["equity"]))} is still missing. Guarantee: an option to ask for, not in our numbers. 8.5% would include Walmart\'s fee. It lowers interest, not the operating loss, and Walmart carries the risk. We found no sign that Walmart has offered one. If working capital stays at the FY26 level the need is about 22,600.',sec=1)
tb(s,.5,1.38,5.6,.35,'Year-end borrowings (₹ crore)',16,NAVY,True,serif=True)
ch=bars(s,.4,1.7,5.9,2.65,['FY26','FY27','FY28','FY29','FY30'],[('Walmart refuses',debt[0]),('Walmart pays',debt[1])],[RED,BLUE],True,11,40)
tb(s,6.83,1.38,6,.35,'Cash before new money (₹ crore a year)',16,NAVY,True,serif=True)
for i,(a_,v,c_) in enumerate([(f'FY{28+i}',n(y['before_sales']),RED) for i,y in enumerate(KJ['years'][1:])]+[('FY31','about '+n(-R(G31,10)),RED),(SF['plan']['quarter'],'above 0',GRN)]):
    x0=6.83+(0,1.1,2.2,3.3,4.85)[i]; tb(s,x0,1.78,1.45,.28,a_,13); tb(s,x0,2.05,1.55,.42,v,18,c_,True,serif=True)
assert SF['loans at 8.5%']['quarter']==SF['sell 20% of Ekart, repay debt']['quarter']==SF['leave Minutes']['quarter']
table(s,6.75,2.68,6.08,[4.1,1.9],[['What brings it forward','Funds itself from'],['Sell 20% of Ekart and repay debt',SF['sell 20% of Ekart, repay debt']['quarter']],['Walmart guarantees loans, at 8.5% interest',SF['loans at 8.5%']['quarter']],['Leave Minutes',SF['leave Minutes']['quarter']],['All three','**'+SF['all three']['quarter']+'**']],.32,13,13,.34,num=False,bold0=False)
for i,(a_,v,c_) in enumerate((('Early FY28',n(eq[0]/2),'One breakeven definition and new controls agreed'),('Late FY28',n(eq[0]/2),'Loss pace under ₹3,000 crore'),('FY29',n(eq[1]),'Loss pace under ₹1,500 crore'),('FY30',n(eq[2]),'Two quarters in a row above zero'),('Standby','up to '+n(STB),'GST bill, slow stock, weak trading, or the FY31 gap'))):
    x0=.5+i*2.4925; f_=BLUE if i<4 else PALE; w_=WHT if i<4 else NAVY; box(s,x0,4.5,2.36,1.32,f_); tb(s,x0+.14,4.57,2.1,.25,a_,12.5,w_); tb(s,x0+.14,4.8,2.15,.4,v,20,YEL if i<4 else NAVY,True,serif=True); tb(s,x0+.14,5.22,2.15,.55,c_,12,w_)
for x0,w0,t,b_ in ((.5,4.0,f'If the standby is already used',f'Sell 20% of Ekart for about ₹{n(R(CHO0,10))} crore. Asset sales are only a bonus, so the plan counts none after FY27.'),(4.85,3.85,'If Walmart refuses',f'We leave Minutes, halve buybacks, cut other investment 15-30% and sell 20% of Ekart, and are still ₹{n(R(SH_["Sell 20% of Ekart in FY30"]["equity"]))} crore short.'),(9.05,3.78,'Why Walmart says yes',f'It can stop after any missed target. **The steps alone cover {pp(MCH["p_11100_enough"])} of our simulated cases; with standby, ₹{n(P80)} crore covers 80%.**')):
    tb(s,x0,5.97,w0,.28,t,14,NAVY,True,serif=True); tb(s,x0,6.27,w0,.7,b_,13)
# ---- 5 one order
uv=lambda c,r:U[f'{c}{r}'].value
def one(c):
    k=1-uv(c,14); P_=uv(c,5); sale=k*P_; comm=k*P_*uv(c,7); fix=k*uv(c,8); col=k*P_*uv(c,9); ship=k*uv(c,10); ads=sale*(uv(c,11)+uv(c,12))
    cogs=sale*uv(c,6); sret=uv(c,14)*uv(c,15); keep=sale-cogs-comm-fix-col-ship-ads-sret
    inc=comm+fix+col+ship+ads; dl=uv(c,17); oth=sale*uv(c,18)+uv(c,20)+sale*uv(c,12)*uv(c,22); ret=uv(c,14)*uv(c,19); disc=sale*uv(c,21)
    fk=inc-dl-oth-ret-disc; assert abs(keep-uv(c,28))<.01 and abs(fk-U[f'{c}40'].value)<.01,(c,keep,uv(c,28),fk); return dict(sale=sale,cogs=cogs,comm=comm,fix=fix,col=col,ship=ship,ads=ads,sret=sret,keep=keep,inc=inc,dl=dl,oth=oth,ret=ret,disc=disc,fk=fk)
o0,o1=one('D'),one('E'); rs=lambda v:('−' if v<0 else '')+'₹'+n(abs(v))
s=slide(f'On a ₹1,200 order, the seller keeps ₹{n(o1["keep"])}, not ₹{n(o0["keep"])}; Flipkart keeps ₹{n(o1["fk"])}','₹ per order sent, including orders that fail or come back. No GST. Lines may be off by 1. Source: commission, pre-case p.5; other rates, seller sites; costs, our assumptions (workbook).',f'This is an illustration, not Flipkart\'s published figures. The sample is a home and kitchen product from a small seller. Of every 100 orders sent, 14 fail or come back today; we aim for 12. Sales are therefore 1,200 x 86% = 1,032 today and 1,200 x 88% = 1,056 in our offer. Assumed: product cost 68% of price; commission 11% to 10%; fixed fee 65 to 50; collection 2%; shipping 85 to 80; ads 4% to 4.5%; optional services 0 to 1%; return handling 100 for the seller and 80 for Flipkart; delivery 78 to 74 through shared pickups; payment cost 1%; support and packing 18; Flipkart discount 4% to 3.5%. Counting optional ads, total charges fall from 29.5% to 28.3% of sales. The seller gain depends on all of these. If failed orders do not fall, the gain is smaller. Large-brand and low-price orders are in the small table.',sec=2)
df=lambda k,sg=1:[n(sg*o0[k]),n(sg*o1[k])]
box(s,0,1.3,13.333,5.62,PALE)
for x0,h_,rows,tot in ((.5,'The seller\'s receipt',[['Sales, after failed orders']+df('sale'),['Product cost']+df('cogs',-1),['Commission']+df('comm',-1),['Fixed and payment fees',n(-o0['fix']-o0['col']),n(-o1['fix']-o1['col'])],['Shipping fee']+df('ship',-1),['Ads and services (optional)']+df('ads',-1),['Cost of returns']+df('sret',-1)],['Seller keeps',rs(o0['keep']),rs(o1['keep'])]),
  (4.9,'Flipkart\'s receipt',[['Fees from the seller',n(o0['inc']-o0['ads']),n(o1['inc']-o1['ads'])],['Ads and services (optional)']+df('ads'),['Delivery']+df('dl',-1),['Failed and returned orders']+df('ret',-1),['Discounts Flipkart pays for']+df('disc',-1),['Payment, support, packing']+df('oth',-1)],['Flipkart keeps',rs(o0['fk']),rs(o1['fk'])])):
    receipt(s,x0,1.5,4.15,5.25); tb(s,x0+.25,1.65,3.6,.35,h_,17,NAVY,True,serif=True)
    table(s,x0+.17,2.05,3.81,[2.3,.75,.8],[['₹ per order','Today','Offer']]+rows,.44 if len(rows)>6 else .5,13,12.5,.34,bold0=False)
    rule(s,x0+.25,5.55,3.65,dash=True); tb(s,x0+.25,5.72,1.9,.4,tot[0],15,NAVY,True,an=AN.MIDDLE,gap=0); tb(s,x0+1.95,5.72,1.02,.4,tot[1],16,INK,True,AL.RIGHT,AN.MIDDLE,0,serif=True); tb(s,x0+2.95,5.67,.95,.5,tot[2],22,GRN if x0<1 else BLUE,True,AL.RIGHT,AN.MIDDLE,0,serif=True)
tb(s,4.95+.2,6.2,3.6,.25,'before fixed costs',12)
tb(s,9.45,1.6,3.4,.6,'The same test on three kinds of order',16,NAVY,True,serif=True)
table(s,9.37,2.3,3.46,[1.2,1.05,1.3],[['Order','Seller','Flipkart']]+[[l,f'₹{n(uv(a_,28))} → ₹{n(uv(b_,28))}',rs(U[a_+'40'].value)+' → '+rs(U[b_+'40'].value)] for l,a_,b_ in (('Large brand, ₹2,500','B','C'),('Small seller, ₹1,200','D','E'),('Small-city value, ₹400','F','G'))],.55,12.5,12.5,.34)
ch_=lambda c:(uv(c,25),uv(c,27)); assert abs(ch_('D')[0]-(o0['inc']-o0['ads']))<.01,ch_('D')
tb(s,9.45,4.5,3.4,2.3,[f'**Must-pay fees fall** from ₹{n(o0["inc"]-o0["ads"])} to ₹{n(o1["inc"]-o1["ads"])}. Ads stay a choice.',f'**₹{n(o1["keep"]-o0["keep"])} more for the seller:** ₹{n(o0["inc"]-o1["inc"])} from lower charges, after buying more ads, and ₹{n(o1["keep"]-o0["keep"]-o0["inc"]+o1["inc"])} from fewer failed or returned orders.','**Trial first:** for every seller at once, this would cost about ₹830 crore a year.'],13,gap=7)
# ---- 6 seller offer
MX=TM['mix']
s=slide('Sellers: when Flipkart breaks the promise, Flipkart pays','Example order. Amounts and targets are our proposals for a 5% trial (Appendix 18). Source: pre-case p.5-7, 11; Storyboard18; Upstox; Inc42; team model.',f'Logistics is 59% of what Flipkart earns from sellers, ads 24% and marketplace fees 17% (pre-case p.11). The FY29 mix is for Q4: fees and delivery grow at the same pace, then our 1,344 crore allowance for the two commission waivers comes out of fees; ads and optional services follow the model. Ads rise because sellers choose them and see sales. They are not a hidden charge: a small seller\'s total charges fall from 29.5% to 28.3% of sales. Brand data: Flipkart already has an insights tool for brands called IRIS, so this is a paid upgrade, using grouped data only and never one seller\'s figures. Sponsored samples: brands pay to put trial packs in regular orders. Both sit in the optional services line (+238 a year), which is 2% of fee income at 40% margin. Pickup rule: from 23 August 2026 sellers pay 30 rupees for a late order, 60 for a cancelled one, 90 for both, when the order is not ready for pickup in time. New sellers are exempt for three months. We found no report that settles who pays when the Flipkart courier does not come. Amazon sellers have complained about being charged in that case; Amazon says it protects them. So the picture shows what is missing today, an automatic payment, not a proven fine. Ask Flipkart sellers about this. We found no other marketplace that pays a seller a fixed credit for a missed pickup. Seller guides disagree on what Amazon refunds, so do not claim anything about Amazon. That search was limited. Cost: 10 crore orders x 5% missed x 30 = 15 crore; the 5% is assumed. It is paid from the seller trial cap, and we add no saving for it, because fewer failed deliveries are already in the Ekart freight line.'+' Lower commission for large brands applies to stock kept near buyers. Small sellers get about one point less in the trial. The trial stops if active sellers fall 3%. Delivery is 59% of seller income today, so growth must come from elsewhere.',sec=2)
def node(x,y,w,h,a_,b_,f_=PALE,c_=INK,hc=NAVY):
    box(s,x,y,w,h,f_); tb(s,x+.15,y,w-.25,h,['**'+a_+'**',b_],13,c_,an=AN.MIDDLE,gap=1).text_frame.paragraphs[0].runs[0].font.color.theme_color=hc
node(.5,1.95,2.2,.95,'11 am','Seller marks the order ready'); node(3.15,1.95,2.5,.95,'2 to 6 pm','Pickup is booked. Nobody comes'); arrow(s,2.7,2.42,3.15,2.42)
tb(s,6.35,1.3,2,.25,'Today',13,RED,True); node(6.35,1.56,3.0,.68,'Seller gets nothing','We found no automatic payout',PALE,INK,RED); node(9.83,1.56,3.0,.68,'Shopper waits','and has to ask where it is',PALE,INK,RED)
tb(s,6.35,2.38,2,.25,'Our rule',13,BLUE,True); node(6.35,2.64,3.0,.82,'Seller gets ₹30','No pickup scan, so no fine either',BLUE,WHT,YEL); node(9.83,2.64,3.0,.82,'Shopper gets ₹30 if it is late','Credit arrives with no form (trial)',BLUE,WHT,YEL)
line(s,5.65,2.42,6.0,2.42,INK); line(s,6.0,1.9,6.0,3.05,INK); arrow(s,6.0,1.9,6.35,1.9); arrow(s,6.0,3.05,6.35,3.05); arrow(s,9.35,1.9,9.83,1.9); arrow(s,9.35,3.05,9.83,3.05)
tb(s,.5,3.08,5.2,.5,'Costs ₹15 crore per 10 crore orders if 5% of pickups are missed. Riders never pay.',13)
table(s,.42,3.72,8.5,[1.45,2.2,2.3,2.55],[['What sellers pay','Large brands','Small sellers','Small-city value sellers'],
['Commission','0.5 points lower','1 point lower','Zero, like rivals'],
['Delivery','Ekart, from own stock','No extra fee; shared pickups','Lowest rate if prepaid'],
['Fulfilment','No storage fee','Optional, paid by use','No storage fee'],
['Ads and data','Paid reports and samples','Pay per sale, capped','Simple local-language boosts'],
['Loans','Not needed','From partners','Small, from partners']],.335,13,13,.36)
tb(s,.5,5.98,1.75,.8,'Trial targets',14,NAVY,True,serif=True)
E_=W['EBITDA']; c26,c29=E_['B28'].value*4,E_[f'{[c.column_letter for c in E_[26] if c.value=="Q4 FY29"][0]}28'].value*4; a26,a29=E_['B27'].value*4,E_[f'{[c.column_letter for c in E_[26] if c.value=="Q4 FY29"][0]}27'].value*4
k29=c29/c26; m26=[23059,a26,6719,0]; m29=[23059*k29,a29,6719*k29+br['Zero-commission fashion'],br['Optional seller services']/.4]; p26,p29=[[v/sum(m)*100 for v in m] for m in (m26,m29)]; print('mix',p26,p29)
table(s,9.15,3.72,3.68,[1.8,.9,.95],[['Seller income from','FY26','FY29']]+[[l,f'{x_:.0f}%',f'{y_:.0f}%'] for l,x_,y_ in zip(('Delivery','Ads','Fees','Other services'),p26,p29)],.335,13,13,.36)
for i,(a_,b_) in enumerate((('No fall','in active sellers'),('+2 points','sellers staying a year, against a comparison group'),(f'₹{n(o1["fk"])}','or more kept per order'),('14 to 12','failed or returned orders in every 100 (sample home order)'))):
    x0=2.4+i*2.65; tb(s,x0,5.93,2.4,.35,a_,17,BLUE,True,serif=True); tb(s,x0,6.3,2.4,.6,b_,12.5)
# ---- 7 customers
s=slide('Customers: prevent wrong orders, show every refund, reward loyalty','₹ crore, base case. Source: pre-case p.3, 7-9; LocalCircles via press (self-selected sample); YourStory; INFORMS Journal (2026); team model.',f'One in 100 of 22 crore monthly users is 22 lakh shoppers. Flipkart\'s sales per monthly user are about 14,270 rupees a year, so they bring about 3,140 crore of sales and 126 crore at our 4% margin, if they spend like the average shopper. They may spend less, so 126 is the upper case. The plan counts 1.2% more sales from all four tools, about 3,700 crore, or about 3 crore orders at 1,200 rupees. Flipkart\'s own repeat rate is not public, so each target is measured against a comparison group. The programme costs {n(KT[0])} crore to build and {n(KT[1])} a year, and nets about {n(KT[3])} a year, so it is not a profit engine. Better product details and the return tracker do not pay back from extra sales alone. They would need about {TM["returns_needed"]["lakh"]:.0f} lakh fewer failed or returned orders a year at about 68 rupees each to cover their cost. We leave that out of the plan so it is not counted twice with Ekart freight. Myntra says its size engine covers 85% of eligible clothing; no audited effect on returns was found. Studies suggest only 10-20% of shoppers use such tools. We did not find proof that faster refunds, or credit for a late order, raise repeat buying, so we test both. The late-order credit is the customer side of the pickup rule: in the trial, a prepaid shopper whose order is late because of Flipkart gets 30 rupees without asking (Appendix 18). Demand planning keeps popular goods close to buyers: Flipkart\'s own system raised one-day deliveries 50% and halved unhealthy stock. Law: new e-commerce rules from January 2027 ask for clearer return terms.'+' Keep rules: returns fall against similar products without the tool; refund calls fall and second orders rise; sales rise against a control group; delivery cost per order falls in matched areas.',sec=3)
box(s,.5,1.4,3.0,5.45,BLUE); tb(s,.72,1.55,2.6,.95,'51%',54,YEL,True,serif=True); tb(s,.72,2.55,2.6,1.0,'of surveyed shoppers struggled with returns or refunds, up from 24%',14,WHT)
rule(s,.72,3.55,2.55,WHT); tb(s,.72,3.68,2.6,.35,'If 1 in 100 more stay',15,WHT,True,serif=True)
for i,(a_,b_) in enumerate(((f'{KP["point_users"]/1e5:.0f} lakh','shoppers'),(f'₹{n(R(KP["point_gmv"]))} crore','of sales a year'),(f'₹{n(KP["point_contrib"])} crore','a year at most, before tool costs'))):
    tb(s,.72,4.08+i*.66,2.6,.35,a_,18,YEL,True,serif=True); tb(s,.72,4.41+i*.66,2.6,.28,b_,12.5,WHT)
tb(s,.72,6.14,2.6,.65,'So we fix these first. No new AI app and no AR until after breakeven.',12.5,WHT)
for i,(t,h_,b_) in enumerate((('Before buying','Fewer wrong orders',['AI checks photos and sizes','Myntra\'s size tool on Flipkart']),('After buying','One return tracker',['One screen for all our apps','AI chat in Hindi and English']),('Coming back','One rewards plan',['One login, size and address in every app, if the shopper agrees','Black is its paid level']))):
    x0=3.9+i*3.05; tb(s,x0,1.38,2.8,.28,t,13,BLUE,True); tb(s,x0,1.66,2.85,.35,h_,17,NAVY,True,serif=True); tb(s,x0,2.08,2.75,1.3,b_,13,gap=4)
kr=lambda r:[n(K[f'B{r}'].value),n(K[f'C{r}'].value)]; nt=lambda r:('+' if K[f'F{r}'].value>0 else '')+n(K[f'F{r}'].value)
table(s,3.82,3.4,9.01,[2.75,.75,1.0,1.0,3.5],[['Tool','Build','Yearly cost','Net a year','We keep it only if'],
['Product details and size help']+kr(10)+[nt(10),'returns fall'],['Return and refund tracker']+kr(9)+[nt(9),'refund calls fall'],
['One rewards plan']+kr(8)+[nt(8),f'sales rise {K["B20"].value*100:.2f}%'],['Stock near buyers (supports all)']+kr(7)+[nt(7),'delivery cost falls']],.37,13,12.5,.36)
tb(s,3.9,5.5,8.9,.35,'First-year targets',16,NAVY,True,serif=True)
for i,(a_,b_) in enumerate((('14 to 12','failed or returned in every 100 (sample order)'),('95%','of refunds on the promised date'),('+2 points','more order again than in a comparison group'))):
    x0=3.9+i*2.0; tb(s,x0,5.88,1.95,.38,a_,19,BLUE,True,serif=True); tb(s,x0,6.24,1.85,.65,b_,12.5)
tb(s,10.0,5.5,2.83,.35,'Hard to copy',16,NAVY,True,serif=True); tb(s,10.0,5.9,2.8,1.0,'One purchase history and delivery arm across all our apps.',13)
# ---- 8 segments
s=slide('Each customer group needs its own reason to come back','Retention covers Indian shopping apps, not Flipkart alone. Targets are ours, against a comparison group. Source: pre-case p.7-8; Bain with Flipkart (2026); team analysis.','Flipkart Black had 7.6 lakh members against about 22 crore monthly users, or roughly 0.35%. Hindi voice search has been live since 2021, so we improve it rather than launch it. AR, donations and the other parked ideas are good ideas with the wrong timing. Appendix 15 lists every idea we looked at and why some wait.',sec=3)
tb(s,.5,1.38,12.33,.5,'Across Indian shopping apps, **day-30 retention fell 41%** between Q4 2025 and Q2 2026. About **60%** of Flipkart\'s 2026 sale buyers came from smaller cities, and only **0.35%** of monthly users pay for Black.',14)
t_=table(s,.42,2.1,12.41,[1.6,2.7,2.7,2.7,2.7],[['','Small-city shoppers','Gen Z','Regular grocery buyers','Premium members'],['What stops them','Trust, typing, failed deliveries','Wrong size; little loyalty','Items out of stock','Benefits spread over many brands'],['What we offer','Dates we keep, better Hindi voice search, prepaid rewards','Size help, and points that work on both apps','Repeat baskets, and stock matched to each area','Black as the top level of one plan; travel from a partner'],['Main app','Flipkart','Myntra and Flipkart','Minutes','All apps']],.5,13,15,.42,num=False,hserif=True); t_.rows[2].height=I(.62); t_.rows[3].height=I(.38)
tb(s,.5,4.2,1.5,.5,'First-year target',13,INK,True)
for i,(a_,b_) in enumerate((('+2 points','order again within 60 days'),('+2 points','use two of our apps'),('Under 5%','of items out of stock'),('+5 points','renew their membership'))):
    x0=2.1+i*2.7; tb(s,x0,4.12,2.5,.42,a_,22,BLUE,True,serif=True); tb(s,x0,4.56,2.5,.3,b_,13)
box(s,0,5.2,13.333,1.72,PALE); tb(s,.5,5.33,1.5,.9,'Good ideas that wait',15,NAVY,True,serif=True)
for i,(t,b_) in enumerate((('AR previews','Costly, and they don\'t fix refunds or sizes. Back after breakeven.'),('Donation pickups','Good for the brand, but extra stops for Ekart. Back once shared pickups work.'),('Family cart, price history','Useful, but they don\'t cut returns. Back if rewards raise repeat orders.'),('Buyback, subscriptions','They need cash or stock. Partner-run trials only.'))):
    x0=2.1+i*2.7; tb(s,x0,5.35,2.5,.3,t,13.5,NAVY,True); tb(s,x0,5.65,2.45,1.15,b_,13)
# ---- 9 100 days
s=slide('The first 100 days: stop the leaks, start the trials, and report openly','Day 1 is the new CEO\'s arrival in late February 2027, so much of this falls in FY28. Source: pre-case p.19-21; Walmart (3 Dec 2026); HRKatha; SEBI; team plan.','Also in the first weeks: list all deals between group companies, set retention terms for key people, and get at least two serious bidders for Cleartrip by day 100. Former employees hold nearly half of the options but are excluded from the December 2026 buyback. SEBI rules appear to let leavers keep vested options, so exclusion looks like company policy; counsel should confirm. Controls: the press has reported an internal review of alleged kickbacks of over 150 crore, which is not proven, and the consumer authority fined Flipkart over toys sold without safety certification, which Flipkart is challenging. FY27 ends on 31 March 2027, about a month after day 1, which is another reason the FY27 target cannot hold.')
line(s,.6,1.62,12.83,1.62,GREY,2)
for i,(t,h_,b_) in enumerate((('Before day 1','Prepare',['Agree one breakeven definition','Pause Minutes openings','Check that scans are accurate']),('Days 1-30','Stop the leaks',['Halve super.money marketing','Name finance and risk leaders','Count every missed pickup','Start monthly store profit checks']),('Days 31-60','Start the trials',['Seller trial with the pickup rule','M-Now range in ten Minutes stores','Invite bids for Cleartrip']),('Days 61-100','Show proof',['Launch the return tracker','First promise report to the board','Ask for the first funding step']))):
    x0=.5+i*3.11; o_=s.shapes.add_shape(SH.OVAL,I(x0),I(1.5),I(.24),I(.24)); o_.fill.solid(); o_.fill.fore_color.theme_color=YEL if i==3 else BLUE; o_.line.fill.background(); o_.shadow.inherit=False; tb(s,x0,1.86,2.9,.28,t,13,BLUE,True); tb(s,x0,2.13,2.9,.38,h_,18,NAVY,True,serif=True); tb(s,x0,2.58,2.9,1.3,b_,13,gap=3)
tb(s,.5,4.02,8,.35,'What the board should see by day 100',16,NAVY,True,serif=True)
table(s,.42,4.36,7.9,[1.3,4.6,2.0],[['Area','Result','Who answers for it'],['Cash','₹4,000 crore held; no unplanned borrowing','CFO'],['Minutes','Every store rated invest, fix or close','Head of Minutes'],['Sellers','Trial running; missed pickups counted and paid','Marketplace head'],['Customers','Tracker live in Flipkart and Myntra','Product chief'],['Controls','Outside review of kickback claims; listing safety checks','Audit committee']],.42,13.5,13,.36)
box(s,8.75,4.02,4.08,2.83,PALE); tb(s,8.97,4.15,3.7,.35,'Be fair to staff and leavers',16,NAVY,True,serif=True)
tb(s,8.97,4.57,3.7,2.25,['**₹300 crore a year** to buy shares from staff, former staff included','One outside fund buys more from leavers, so Flipkart\'s cash isn\'t used (lawyer to check)','Say plainly that access is limited: options are worth about ₹37,600 crore'],13,gap=6)
# ---- 10 risks
SB=STR['base']['equity']
s=slide('Eight risks could delay the plan; each has a warning sign and a response',f'₹ crore. Base case: breakeven {be}, Walmart need {n(eqt)}. Chance is our judgement. One effect at a time. Source: pre-case p.17-21; team stress tests (Appendices 3, 9).','Each line changes one thing in the base case. The largest is cash tied up in stock: if the outflow stays at the FY26 level of 3,556 every year, breakeven does not move but the need reaches about 22,600, more than our ask and standby together. In FY26 about 2,499 of it was extra stock. That is why the CFO caps stock days by category and stops buying above the cap. If the outflow is 1,500, then 1,000 and 1,000, the need is about 15,300 and the standby covers it. If several happen together the plan does not hold: recession, price war and no working capital release push breakeven beyond FY30, and Appendix 6 shows the response.'+f' We put the chance of a GST bill at about 25%. Warning sign for ads: 3 points under plan for two quarters; for Minutes: under 1,050 orders a day at the end of FY28 (plan 1,094), with a hand-over if it is under 1,200 in Q2 FY29. Sellers rejecting the changes is tested as core growth stopping for a full year. We rate it low because must-pay fees fall, and the 5% trial shows it before a wider launch. A smaller risk: if nobody buys Cleartrip, breakeven moves to Q3 FY29 and the need rises by 952. Two smaller surprises together, a 40% ad margin and no growth in Minutes orders, move breakeven to {PF["Ad margin 40% and flat Minutes orders"]["breakeven"]} and the need to {n(PF["Ad margin 40% and flat Minutes orders"]["equity"])}.')
RK=[('Walmart refuses, or stops','Medium','None without cash',None,'No yes by June 2027','Leave Minutes, cut investment, find an investor','Chair')]+[(a_,c_,v['breakeven'],v['equity']-eqt,w_,r_,o_) for a_,c_,v,w_,r_,o_ in (
('Cash stays tied up in stock','Medium',sx['Working capital 3,556 every year'],'Stock grows faster than sales','Cap stock days; stop over-buying','CFO'),
('Ads grow only 5% a year','Medium',sx['Ad growth stalls at 5% from FY28'],'3 points under plan','Spend less; slow hiring','Ads head'),
('Rivals start a price war','Medium',sx['Ad price war: reinvest 60%'],'Share falls for two months','Match only where needed','CEO'),
('Our actions run six months late','Medium',sl,'Two milestones missed','Refocus the best people','CEO'),
('Sellers reject the new terms','Low',sx['Seller revolt: core growth zero FY28'],'Active sellers fall 3%','Return to old terms','Sellers'),
('Minutes stores don\'t fill up','High',sx['Minutes orders per store flat'],'Under 1,050 by March 2028','Close weak stores','Minutes'),
('GST bill of ₹1,500-2,000 crore','Low',sx['GST demand 2,000 paid FY28'],'Court rules against Flipkart','Use the standby line','CFO'))]
t_=table(s,.42,1.35,12.41,[2.5,1.0,1.0,1.75,2.75,2.6,.85],[['Risk','Chance','Breakeven','Extra money needed','Warning sign','What we do','Owner']]+[[a_,c_,b_ if d_ is not None else 'Not funded','' if d_ is not None else f'Debt {n(WN["debt30"])}',w_,r_ if d_ is not None else 'Leave Minutes; find an investor',o_] for a_,c_,b_,d_,w_,r_,o_ in RK],.525,13,13,.38,num=False)
k_=12.41/sum([2.5,1.0,1.0,1.75,2.75,2.6,.85]); xb=.5+4.5*k_; mxr=max(r_[3] or 0 for r_ in RK)
for i,r_ in enumerate(RK):
    tint(t_.cell(i+1,1),{'High':RED,'Medium':YEL,'Low':GRN}[r_[1]],.84 if r_[1]!='Medium' else .72)
    if r_[1]=='High': t_.cell(i+1,1).text_frame.paragraphs[0].runs[0].font.color.theme_color=RED; t_.cell(i+1,1).text_frame.paragraphs[0].runs[0].font.bold=True
    if r_[3]: y=1.73+.525*i; L=.95*r_[3]/mxr; box(s,xb,y+.14,L,.24,RED); tb(s,xb+L+.07,y+.14,.7,.28,'+'+n(r_[3]),12.5,INK,True)
box(s,.5,6.1,12.33,.78,BLUE); tb(s,.72,6.1,11.9,.78,f'**Severe case: recession, price war and slow stock release together.** Breakeven moves past FY30 and the need passes ₹{n(R(next(v for k__,v in sx.items() if k__.startswith("Severe A"))["equity"],1000))} crore. Cost cuts (Appendix 6) start by mid-FY28.',13,WHT,an=AN.MIDDLE,gap=0)
# ---- thank you
promises(dark('Thank you','Fix the core, slow the bets, keep the promise','Appendix: assumptions, evidence, legal limits and sources','Questions.'))
# ---- appendix
AST=W['Assumptions']; ar={AST[f'A{r}'].value:r for r in range(5,AST.max_row+1)}
def av(t,f): return [f(AST[f'{c}{ar[t]}'].value) for c in 'CDE']
pc=lambda v:f'{v*100:.1f}%'.replace('.0%','%'); r_=lambda v:n(v)
s=slide('Appendix 1: The assumptions that matter most, and how sure we are','₹ crore unless stated. The workbook lists every assumption with its reason. Evidence grade is our judgement.','Full list is in Flipkart_turnaround_model.xlsx.','A1')
rows=[['Assumption','Downside','Base','Upside','Evidence','Basis']]
for t,l,f,e,w_ in (('Advertising growth through FY28','Ad growth in FY28',pc,'Medium','31% in FY26; Walmart International ads grew 20% in May-July 2026'),('Advertising flow-through to EBITDA','Ad profit margin',pc,'Weak','No Indian figure; US estimates run from 40% to 80%'),('Marketplace + logistics growth through FY28','Core growth in FY28',pc,'Medium','Outside quick commerce, market grows about 14.5% a year to 2030'),('Incremental margin on that growth','Margin on core growth',pc,'Weak','Roughly fits the FY26 improvement'),('Commission revenue lost to zero-commission fashion','Commission lost to both waivers',pc,'Weak','Our allowance: a third of Flipkart\'s own line, without Myntra'),('Metro contribution per order before fixed costs','Minutes contribution per order (₹)',r_,'Weak','Before store costs; peers suggest about ₹15-40'),('Average orders per store per day, FY27','Minutes orders per store',r_,'Medium','UBS estimate of 800-1,000'),('Minutes central overhead, FY27 onwards','Minutes overhead',r_,'Weak','Instamart spent about 2,730 in FY26; Flipkart may share part'),('Finance cost as % of opening debt','Cost of debt',pc,'Medium','FY26: 8.8% on closing and 12.3% on average debt'),('Capex excluding Minutes','Other capital spending',r_,'Weak','Not disclosed'),('Myntra EBITDA loss closed','Myntra loss removed',pc,'Weak','Shared warehouses and less marketing; loss already fell 19% in FY26')):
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
rows=[['Case','Breakeven','Q4 FY29 run-rate','Equity needed'],q('Base plan',STR['base']),q('Growth only, none of our actions',gr['headwinds + market growth']),q('Our actions only, no growth',gr['headwinds + management actions'])]+[q(l,EV['Evidence-weighted: overhead 2,000, orders +3.5%'] if k_=='EV' else sn[k_]) for l,k_ in (('Ads grow 5% a year from FY28','Ad growth stalls at 5% from FY28'),('Price war: 60% of ad gains reinvested','Ad price war: reinvest 60%'),('Recession in FY28-FY30','Recession FY28-30'),('Working capital stays at the FY26 level','Working capital 3,556 every year'),('Sellers reject the new terms; no growth in FY28','Seller revolt: core growth zero FY28'),('Minutes: overhead ₹2,000 cr, slower order growth','EV'),('GST bill of ₹2,000 crore','GST demand 2,000 paid FY28'),('Bonus: 20% of Ekart sold in FY30','Ekart 20% stake sold'))]+[q('Our actions run two quarters late',STR['slippage']['2Q, about 100 a quarter while waiting'])]+[q('Severe: recession, price war, no cash release',[v for k_,v in sn.items() if k_.startswith('Severe A')][0])]
table(s,.5,1.42,7.7,[3.7,1.2,1.5,1.3],rows,.374,12,12,.4)
tb(s,8.45,1.4,4.4,.6,'Change in Q4 FY29 run-rate, one input at a time',14.5,NAVY,True)
tn=STR['tornado']; pick=[('All ad inputs','Advertising'),('mov','Minutes overhead'),('comm','Commission waivers'),('infl','Inflation'),('All core growth years','Core growth'),('ov26','FY26 Minutes base'),('corem','Core margin'),('og','Minutes orders')]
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
tb(s,.5,4.79,6.9,.25,'₹ thousand crore; red bars are losses',11,INK,al=AL.CENTER)
p3=lambda t,v:[t]+[n(z_) for z_ in v]
table(s,7.65,1.45,5.18,[2.5,1.1,1.1,1.1],[['Result','P10','P50','P90'],p3('Q4 FY29 run-rate',MCH['rr']),p3('Equity needed',MCH['equity']),p3('FY27 closing debt',MCH['debt27']),p3('Peak debt, no equity',MCH['peak_debt'])],.45,12.5,12.5,.4)
tb(s,7.65,3.9,5.18,1.0,[f'The base-case equity is enough in **{pp(MCH["p_11100_enough"])}** of outcomes. **₹{n(P80)} crore** covers 80%.','P10 means 10% of outcomes fall below that value.'],13)
card(s,.5,5.15,6.08,1.75,'How we checked it',['A second build of the model matched every scenario','A separate simulation matched within 1 point before inputs were linked','This checks our arithmetic, not our assumptions'])
card(s,6.75,5.15,6.08,1.75,'What moves the result most',['Ad inputs explain about 42% of the spread in run-rate, and Minutes about 28%','For equity, Minutes overhead matters most, then ad margin'])
s=slide('Appendix 5: How each line of the EBITDA bridge is calculated','₹ crore, base case. FY26 is a full year; Q4 FY29 is one quarter multiplied by four. Source: team model, Reconciliation sheet.','Every line is a live formula in the workbook. Percentages are the base assumptions on the Assumptions sheet.','A5')
rw=[['Line','Effect','Working'],['FY26 before stock option cost','−2,969','−5,891 EBITDA + 2,922 stock option cost']]
for t,k,w_ in (('Advertising','Advertising, after reinvestment',f'({n(BRW["ads_rr"])} − 9,597) × 50% margin × 70% kept'),('Core growth','Marketplace and logistics growth',f'({n(BRW["core_rr"])} − 29,778) × 10% margin'),('Commission waivers','Zero-commission fashion','20% of 6,719 marketplace revenue'),('Seller services','Optional seller services','2% of 29,778 × 40% margin'),('Freight','Freight productivity','9,191 freight cost × 5.9% (3% a year for two years)'),('Overhead','Overhead savings','Target at full run'),('Cleartrip','Cleartrip','70% of the 640 loss'),('super.money','super.money','50% of 341 marketing'),('Myntra','Myntra','60% of the 435 loss'),('Minutes','Minutes','Store model: annual loss falls from 853 to 832'),('Customer programme','Customer programme','Contribution less running cost'),('Delivery GST','Delivery GST absorbed','150 a year assumed to be absorbed'),('Inflation and contingency','Cost inflation and contingency','250 a year for three years')):
    rw.append([t,('+' if br[k]>0 else '')+n(br[k]),w_])
rw.append(['**Q4 FY29 run-rate**','**+'+n(pre29)+'**','Before stock option cost'])
table(s,.5,1.42,7.9,[2.5,.9,4.5],rw,.338,12,12.5,.36)
card(s,8.6,1.42,4.23,1.05,'Portfolio slide to bridge',[f'Six businesses +{n(DN["portfolio"]["six"])}, group savings +{n(DN["portfolio"]["other"])}, GST and inflation {n(DN["portfolio"]["headwinds"])}: total +{n(DN["portfolio"]["total"])}.'],size=12.5,bullet=False)
card(s,8.6,2.59,4.23,1.66,'Commission waivers',[f'1,344 is our allowance for the November 2025 and July 2026 cuts, about a third of Flipkart\'s own commission once Myntra is removed. At 2,000, breakeven is {W20[0]} and the need is {n(W20[1])}.'],size=12.5,bullet=False)
card(s,8.6,4.37,4.23,1.2,'Debt in FY30',[f'{n(ERQ["no_equity"])} with no equity, less {n(ERQ["equity"])} of equity and {n(ERQ["interest_saved"])} of interest saved over three years, gives {n(ERQ["plan"])}.'],size=12.5,bullet=False)
card(s,8.6,5.69,4.23,1.2,'Minutes network at end FY30',[f'Our plan: {n(MN["stores_g"])} stores at {n(MN["orders_g"])} orders. Rapid expansion: {n(MN["stores_c"])} stores at {n(MN["orders_c"])}. We accept about {round((1-MN["daily_orders_g"]/MN["daily_orders_c"])*100)}% fewer total orders.'],size=12.5,bullet=False)
s=slide('Appendix 6: If the downside happens, cost cuts help but new capital is needed','₹ crore, downside case, actions starting in Q3 FY28 and added one after another. Run-rate before stock option cost. Source: team model.','The downside moves every assumption the wrong way at once. The Minutes exit replaces the store step and assumes 0.5 crore a store to wind down; no sale value is counted. Trigger levels are our judgement.','A6')
dd=DN['downside']; rr=[['Trigger','Automatic action','Q4 FY29 run-rate','Equity to hold debt'],['','No response',n(dd['none']['rr29']),n(dd['none']['equity'])]]
for t,a_,k in (('Stores below 70% of their breakeven','Stop openings; close 15% more stores','+stores'),('No Cleartrip buyer by Sept 2027','Close it down faster','+cleartrip'),('Ad growth 3 points under plan for two quarters','Cut reinvestment from 40% to 30% of gains','+reinvest'),('Any two triggers together','Double overhead savings to ₹400 crore','+overhead'),('Forecast cash below ₹4,000 crore','Cut other capital spending 15-30%; halve buybacks','+buyback'),('Run-rate loss still above ₹3,000 crore','Hand over or close Minutes','+exit')): rr.append([t,a_,n(dd[k]['rr29']),n(dd[k]['equity'])])
table(s,.5,1.42,12.33,[4,4.4,1.8,1.8],rr,.46,13,13,.42,bold0=False)
card(s,.5,5.3,4.0,1.6,'What the actions achieve',[f'They cut the Q4 FY29 loss from ₹{n(-dd["none"]["rr29"])} crore to ₹{n(-dd["+exit"]["rr29"])} crore. Leaving Minutes does most of it.'],bullet=False)
card(s,4.67,5.3,4.0,1.6,'What they don\'t fix',[f'Holding debt steady still needs about ₹{n(R(dd["+exit"]["equity"]))} crore, well above our ₹{n(P80)} crore request.'],bullet=False)
card(s,8.83,5.3,4.0,1.6,'What the board does then',['Bring in a new investor. As a last resort, sell part of Ekart or Myntra. Decide by mid-FY28, not when cash runs out.'],bullet=False)
s=slide('Appendix 7: Growth from fee cuts is unproven, and rivals can match them','₹ crore. Rollout tests count fee cuts, extra orders and ads only. Source: Business Today on Fynd; Inc42; Amazon; Meesho; broker notes; NBER studies; team model.','These are before-and-after facts, not proof of cause. Company claims are marked. Meesho growth came with funding, heavy losses and cheaper delivery. By assumption about 35% of the extra orders survive if rivals match. Holding broad fees was best at every rival response within our base range; that would change only if demand responded about five times more than the evidence suggests.','A7')
tb(s,.5,1.4,6.6,.35,'What happened after fees were cut',15,NAVY,True)
table(s,.5,1.78,6.7,[1.75,4.9],[['Who','Result'],['Flipkart, Nov 2025 and July 2026','Flipkart and Myntra\'s joint share of festive fashion orders fell from 89% to 76.8%'],['Shopsy, zero commission','Orders reportedly fell from 3-4 lakh a day to about 50,000'],['Amazon, March 2026','Announced a match in 108 days. Passed 20 lakh sellers, up over 3 lakh in about a year (company claim)'],['Meesho, July 2021','Orders grew 31-45% a year in FY24-FY26, helped by funding, losses and cheaper delivery'],['US studies of Amazon and eBay','A 1% price change moved demand by about 1.2-2%']],.6,12.5,12.5,.38)
tb(s,7.45,1.4,5.4,.35,'What a rollout does to our plan',15,NAVY,True)
q7=lambda l,v:[l,v['breakeven_p50_path'],n(v['q4fy29'][1]),n(v['equity'][1])]
table(s,7.45,1.78,5.38,[2.35,1.15,1.0,1.0],[['Case','Breakeven','Q4 FY29','Equity'],['Our plan',be,n(pre29),n(eqt)],q7('5% pilot, no savings',EN['pilot_only_5pct_core']),q7('All sellers, rivals hold',EN['No reaction']['core']),q7('All sellers, rivals match',EN['Matching']['core']),q7('All sellers, rivals undercut',EN['Undercutting']['core'])],.6,12.5,12.5,.38)
card(s,.5,5.4,6.7,1.5,'What this means',['Don\'t lead with another price cut. Hold today\'s waivers and compete on pickups that happen, fewer returns and better stock placement. To be cautious, the pilot row adds its cost on top of money already set aside.'],bullet=False,size=13)
card(s,7.45,5.4,5.38,1.5,'If Amazon or Meesho undercuts',['Match only in categories where sellers are leaving, inside the capped budget. Don\'t follow across the board.'],bullet=False)
s=slide('Appendix 8: Proposed terms for each type of seller','Rates and targets are for the pilot; targets are our sample-order estimates. Source: pre-case p.5-7; Mercado Libre seller programme; team proposal.','Precedent: Mercado Libre rewards reliable sellers on shipping. We considered a fee on extra sales and rejected it because the case asks us not to rely on more charges. Lending stays with partners because Flipkart is seeking to transfer its lending licence.','A8')
table(s,.5,1.42,12.33,[1.5,3.3,3.3,3.3],[['Charge','Large brands','Small sellers','Tier 2+ value sellers'],
['Commission','Lower by about 0.5 points for stock kept near demand','Category rate, cut by about 1 point','Zero, matching Meesho and Amazon'],
['Shipping and pickup','Brand holds stock; Ekart delivers','No extra fee; shared pickup rounds','No extra fee; lowest rate if prepaid'],
['Advertising','Measured campaigns with sales reports','Pay per sale, with a spending cap','Simple boosts in regional languages'],
['If we miss the pickup','₹30 paid, and no late penalty','₹30 paid, and no late penalty','₹30 paid, and no late penalty'],
['Credit','Not needed','Partner loans based on sales history','Small partner loans, repaid from sales']],.62,13,13,.42)
card(s,.5,5.4,6.08,1.5,'Who gets the pilot',['About 5% of sellers, chosen at random from those who qualify, compared with similar sellers who keep today\'s terms.'],bullet=False)
ux=lambda r,c:U[f'{c}{r}'].value
card(s,6.75,5.4,6.08,1.5,'What we measure, for small and Tier 2+ sellers',[f'Failed or returned orders: {ux(14,"D")*100:.0f}% to {ux(14,"E")*100:.0f}%, and {ux(14,"F")*100:.0f}% to {ux(14,"G")*100:.0f}%',f'Flipkart delivery cost an order: ₹{ux(17,"D")} to ₹{ux(17,"E")}, and ₹{ux(17,"F")} to ₹{ux(17,"G")}','Seller retention and repeat orders above the control group'],size=12.5,gap=2)
s=slide('Appendix 9: How the funding, Minutes and working capital figures are built','₹ crore, base case. Source: pre-case p.13, 17; press reports of filings; Mint; Swiggy; team model, Reconciliation sheet.','Operating earnings are before stock option cost, which is not paid in cash. Instamart orders per store fell from 1,260 in Q2 FY25 to 985 in Q1 FY26 as it expanded quickly, then rose to 1,089 by Q1 FY27 (2.5% a quarter, from Swiggy\'s own letter) and to 1,192 in Q2 FY27, when it also spent more on pricing and its contribution margin fell. Over all five quarters that is about 4% a quarter. Discounts and seasons also changed, so this is not proof of cause. The FY29 working capital figure needs about 550 crore of further improvement that we cannot yet evidence. If working capital stays at the FY26 level the equity need rises to about 22,600 crore. Other capital spending of 1,200 a year is our estimate and has to cover lease payments too, which Flipkart does not publish. In FY27, 300 of buybacks and 300 from small stake sales cancel out.','A9')
tb(s,.5,1.38,6,.3,'Sources and uses of cash, FY28-FY30',14.5,NAVY,True); r9=lambda l,t:[l,n(rc(t))]
table(s,.5,1.72,6.0,[4.4,1.2],[['Item','₹ crore'],r9('Operating earnings before stock option cost','Source: operating earnings before stock option cost'),r9('Walmart equity','Source: Walmart equity'),['**Total sources**','**'+n(sum(rc(t) for t in ('Source: operating earnings before stock option cost','Source: Walmart equity')))+'**'],r9('Interest','Use: interest'),r9('Other capital spending, including lease payments','Use: capital spending outside Minutes'),r9('Working capital and other','Use: working capital and other'),r9('Minutes setup, customer build, staff buybacks','Use: Minutes setup, customer build and staff buybacks'),r9('Debt repaid','Use: debt repaid')],.29,12,12.5,.32)
tb(s,6.83,1.38,6,.3,'Minutes in Q4 FY29, at a yearly rate',14.5,NAVY,True)
so,mm,fx,st_=[rc(t) for t in ('Orders per store per day','Average contribution per order (₹)','Fixed cost per store per day (₹)','Average stores in the quarter')]
table(s,6.83,1.72,6.0,[2.6,3.4],[['Step','Working'],['Store income before fixed costs',f'{n(so)} orders × ₹{mm:.2f} = ₹{n(so*mm)}'],['A store costs a day',f'₹{n(fx)} fixed'],['All stores, a year',f'{n(st_)} stores × 365 × ₹{n(so*mm-fx)} = +{n(rc("Profit from stores before central overhead"))}'],['Less central overhead','−1,200 (our estimate)'],['**Minutes EBITDA**','**'+n(rc('Minutes EBITDA'))+'**'],['Average store to break even',f'1,344 stores must earn 1,200: ~{n(R(over,10))} orders a day']],.4,12,12.5,.32)
tb(s,.5,4.85,6,.3,'Why working capital outflow should fall',14.5,NAVY,True)
table(s,.5,5.17,6.0,[.8,.95,4.3],[['Year','Outflow','Reason'],['FY26','3,556','2,499 of extra stock and 1,057 of other items'],['FY28','1,000','Stock build-up stops; other items stay about the same'],['FY29','500','Pincode planning and faster collections; not yet proven']],.33,12,12.5,.32)
tb(s,.5,6.52,6.05,.45,'**Why debt rises 9,820 in FY27:** trading loss 3,475, stock and other 3,000, interest 1,371, other investment 1,200, Minutes stores 1,160, less 385 of our own cash.',12)
tb(s,6.83,4.85,6,.3,'If Minutes stores fill more slowly',14.5,NAVY,True)
ge=[('No growth','Orders per store +0.0% a quarter'),('2.5% a quarter','Orders per store +2.5% a quarter'),('5% a quarter (base)','Base')]
table(s,6.83,5.17,6.0,[2.3,1.2,1.4,1.1],[['Orders per store','Breakeven','Q4 FY29','Equity']]+[[l,EV[k]['breakeven'],n(EV[k]['q4fy29']),n(EV[k]['equity'])] for l,k in ge],.29,12,12.5,.32)
tb(s,6.83,6.42,6.0,.5,'Instamart managed 2.5% a quarter to Q1 FY27, then 9.5% in one quarter. So 5% is a stretch.',12.5)
s=slide('Appendix 10: How the simulation works, and what ad economics could change','Odds are model-implied: they follow from our ranges and links, not from observed data. Source: team simulation; script and seed are listed in the workbook.','Reproduce with tests/mc/mc.py, seed 20270101. The workbook sheet Simulation method lists the range of every input and the strength of every link. Treating ad growth and ad margin as independent would move the Q4 FY29 odds by about one point.','A10')
table(s,.5,1.42,7.1,[2.0,5.1],[['Question','Answer'],['Shape of each input','PERT curve: our base is the most likely value; our downside and upside are the 10th and 90th percentiles'],['Are inputs linked?','Yes: growth from year to year, ads with core sales, team execution, borrowing cost with results'],['Ad growth and margin','Linked at 0.4, with reinvestment, because a price war would hurt all three'],['Minutes orders and profit per order','Linked at 0.3; central overhead with orders at 0.2'],['GST bill','25% chance of ₹1,500-2,000 crore, paid in FY28'],['Cash and debt','Cash never falls below ₹4,000 crore. Each run finds the equity that holds debt at its FY27 level. No lender limit is applied'],['Same equations as the workbook?','Yes: 688 results match. That checks arithmetic, not assumptions'],['Not included','Seasons, rival shocks, a full seller fee cut']],.62,12.5,12.5,.36)
tb(s,7.9,1.38,4.93,.3,'Stronger ad links barely move the odds (smaller sample)',14.5,NAVY,True)
table(s,7.9,1.72,4.93,[1.7,1.05,1.05,1.2],[['Link strength','Q2 FY29','Q4 FY29','80% equity']]+[[l,pp(AL_[k]['P before Q2 FY29']),pp(AL_[k]['P before Q4 FY29']),n(R(AL_[k]['equity P80']))] for l,k in (('0 (independent)','0.0'),('0.4 (used)','0.4'),('0.7','0.7'))],.36,12.5,12.5,.36)
tb(s,7.9,3.5,4.93,.3,'Breakeven by ad margin and reinvestment',14.5,NAVY,True)
table(s,7.9,3.84,4.93,[1.5,1.15,1.15,1.15],[['Ad margin']+[f'{x*100:.0f}% spent' for x in AG['reinvest']]]+[[f'{m_*100:.0f}%'+(' (base)' if m_==.5 else '')]+[c['breakeven'] for c in row] for m_,row in zip(AG['margin'],AG['cells'])],.36,12.5,12.5,.36)
card(s,7.9,5.85,4.93,1.06,'What to take from this',['Ad margin is the number to confirm first with management.'],bullet=False)
s=slide('Appendix 11: Milestones, self-funding and the Minutes decision, tested',f'₹ crore. Yearly cash is before equity and asset sales. EBITDA is before stock option cost. Q1 FY32 extends the FY30 trend beyond the model. Source: team model and simulation.',f'The two named events, a GST bill and slow stock release, explain about 37% of the extra money needed across cases above the base amount, and fully explain only about 3 in 10 of the cases the standby line covers. That is why weaker trading is now a trigger, but only once the downside cuts have started. Self-funding date: the run-rate must reach about 4,590 before stock option cost; if it keeps rising at the FY30 pace of about 425 a quarter it gets there in Q1 FY32, with {n(G31)} still missing in FY31, paid from the standby line. That is an extension beyond the model. A listing after breakeven, or selling part of Ekart, could fill it. The breakeven split by milestone is partly built in, because the model has no quarterly noise; real milestones will separate good and bad paths less cleanly.','A11')
tb(s,.5,1.38,6,.3,'1  Do the milestones release money at the right time?',14.5,NAVY,True)
bp,bm=KJ['need_if_both_pass'],KJ['need_if_missed']
table(s,.5,1.72,6.0,[2.6,1.7,1.7],[['In our simulation','Both met','One missed'],['Share of cases',pp(KJ['both']),pp(1-KJ['both'])],['Breakeven by Q4 FY29','Over 99%',pp(KJ['be_q4fy29_if_missed'])],['Equity, middle case',n(R(bp[0])),n(R(bm[0]))],['Equity, 80% of cases',n(R(bp[1])),n(R(bm[1]))]],.36,12.5,12.5,.36)
tb(s,.5,3.62,6.0,.5,'They separate good paths from bad. But bad paths need more money, so a missed milestone must start cuts, not just stop the cheque.',12.5)
tb(s,6.83,1.38,6,.3,'2  When does Flipkart fund itself?',14.5,NAVY,True)
yy=KJ['years']; oth=lambda y:y['before_sales']-y['ebitda']-y['interest']
table(s,6.83,1.72,6.0,[2.7,1.1,1.1,1.1],[['Yearly cash','FY28','FY29','FY30'],['EBITDA']+[n(y['ebitda']) for y in yy[1:]],['Interest']+[n(y['interest']) for y in yy[1:]],['Investment and other']+[n(oth(y)) for y in yy[1:]],['**Cash before new money**']+['**'+n(y['before_sales'])+'**' for y in yy[1:]]],.36,12.5,12.5,.36)
tb(s,6.83,3.62,6.0,.5,f'Not by FY30. Debt is still {KJ["debt_to_ebitda_exit"]:.1f}x EBITDA then. FY31 is still about ₹{n(R(G31,10))} crore short, paid from standby. Cash turns positive around Q1 FY32.',12.5)
tb(s,.5,4.35,6,.3,'3  Why not leave Minutes now?',14.5,NAVY,True)
lv=KJ['leave']; lr=lambda t,k:[t,lv[k]['breakeven'],n(lv[k]['q4fy29']),n(lv[k]['equity'])]
table(s,.5,4.69,6.0,[2.7,1.1,1.1,1.1],[['Choice','Breakeven','Q4 FY29','Equity'],lr('Our plan','Our plan'),lr('Leave from Q3 FY28','Leave Minutes from Q3 FY28'),lr('Keep, 2.5% order growth','Our plan, Minutes grows 2.5% a quarter'),['2.5% growth, hand over Q3 FY29',LT['0.025 hand over']['breakeven'],n(LT['0.025 hand over']['q4fy29']),n(LT['0.025 hand over']['equity'])],lr('Keep, overhead of 2,000','Our plan, Minutes overhead 2,000')],.33,12.5,12.5,.34)
card(s,6.83,4.4,6.0,2.5,'What we conclude',[f'Keeping Minutes costs one quarter and ₹{n(lv["Our plan"]["equity"]-lv["Leave Minutes from Q3 FY28"]["equity"])} crore of equity','We pay that to keep a place in quick commerce, but only until Q2 FY29',f'Under 1,200 orders a day by then, we hand it over. {RV["chance"]["1200"]*100:.0f}% of simulated cases pass','If it fails at 2.5% growth, the need still stays inside our ask','A listing after breakeven should repay debt first'],size=13,gap=4)
# ---- 1
s=slide('Appendix 12: Where the cash went in FY26','₹ crore, FY26. The first and last bars are case figures; the split between them is ours. Source: pre-case p.11-13; stock option cost and purchases from StartupFox and BW Disrupt.','The EBITDA loss includes 2,922 crore of stock option cost that is not paid in cash. After adding it back, working capital and other items used about 3,556 crore, more than the cash trading loss. Purchases exceeded goods expensed by about 2,499 crore, which suggests a stock build-up; the filing itself was not opened. The 6,525 crore total is the cash used in operations printed in Figure 8 of the pre-case, not our estimate. Stock, payment timing and other is the balancing item.','A12')
tb(s,.5,1.4,7.4,.35,'What used ₹6,525 crore of operating cash in FY26',15,NAVY,True)
wf(s,.5,1.75,7.4,3.55,[('EBITDA loss',-5891,True),('Stock option cost\n(not paid in cash)',2922,False),('Stock, payment timing\nand other',-3556,False),('Cash used in\noperations (p.13)',-6525,True)],12)
tb(s,8.2,1.4,4.6,.35,'Year-end borrowings',15,NAVY,True); bars(s,8.2,1.75,4.6,3.55,['FY25','FY26'],[('Borrowings',[5900,13708])],[NAVY],size=12,gap=80)
for i,(t,b_) in enumerate((('Trading loss','Before stock options, the EBITDA loss is about ₹2,969 crore. Fees, freight and weak units must fix this.'),('Cash tied up','Goods bought ran about ₹2,499 crore ahead of goods sold. Ending that stock build-up is most of our cash fix (Appendix 9).'),('Unclear target','Walmart\'s breakeven measure isn\'t public. Counting stock options moves the date by more than a year.'))): card(s,.5+i*4.165,5.45,4.0,1.45,t,[b_],bullet=False)
# ---- 5
s=slide('Appendix 13: Rivals can copy a fee cut, so price alone will not win sellers','Flipkart shipping is our estimate; Meesho rates are seller-reported. Source: pre-case p.5-7; Amazon seller pages; Inc42; Entrackr; Storyboard18; Meesho filings; Shiprocket; Upstox.','Flipkart waived commission under 1,000 rupees on 14 November 2025 and Amazon announced a match on 2 March 2026, 108 days later. We found no Amazon match for the July 2026 fashion waiver, and no Meesho payment for missed pickups, but did not rule either out. Amazon electronics accessories under 1,000 still pay 5%. Amazon and Meesho seller and customer shares are company figures. Meesho cash share of shipped orders: 88.7% in FY23, 85.4%, 77.0%, then 72.0% in the first half of FY26. Its cash orders failed 24.15% of the time against 3.61% for prepaid. Detailed terms by seller type are in Appendix 8.','A13')
table(s,.5,1.42,12.33,[1.45,2.75,2.75,2.55,3.0],[['','Flipkart today','Amazon India','Meesho','What we propose'],
['Commission','Zero under ₹1,000 and on all fashion','Zero under ₹1,000 in most categories','Zero since 2021','Hold. Test lower rates only in pilots'],
['Shipping, 500g','About ₹55','₹55, same rate nationwide','About ₹35-90 by distance','No extra fee; shared pickups'],
['Late or cancelled','₹30-90 an order','Cancelling costs up to 10% of order value','No comparable charge found','No penalty and ₹30 to the seller if we miss the pickup'],
['Advertising','₹9,597 cr in FY26, up 31%','₹8,370 cr in FY25, up 24%','Not disclosed separately','Pay per sale, with a spending cap'],
['Seller loans','Through partners','Partners and its own lender, Axio','Through partner lenders','Partner loans based on sales history'],
['Smaller cities','~60% of 2026 sale buyers','Over 70% of festive sellers from Tier 2/3','~88% of users outside top 8 cities','Prepaid rewards and help to list']],.48,12.5,13,.4)
tb(s,.5,4.85,8,.35,'What we learn from them',15,NAVY,True)
for i,(t,b_) in enumerate((('Price is easy to match',['Amazon announced a match to zero commission in 108 days','Paying for our own missed pickups needs a delivery arm like Ekart']),('Prepaid nudge',['Meesho\'s cash orders fail 24% of the time; prepaid under 4%','Meesho took about three years to move 17 in 100 orders, so we phase it']),('Trust is the open space',['Sellers pay for late orders on Flipkart, and cancelled ones on Amazon','We found no rival that pays sellers a fixed credit for a missed pickup']))): card(s,.5+i*4.165,5.2,4.0,1.72,t,b_,size=13.5,gap=3)
# ---- 6
assert [round((W['Seller orders'][c+'16'].value-1)*100) for c in 'CEG']==[1,4,3]
s=slide('Appendix 14: Cutting fees for every seller would lose money, so we trial it first','Left: ₹ crore a year, FY30, middle outcome. Sample orders of ₹2,500, ₹1,200 and ₹400; 1%, 4% and 3% extra orders. Our estimates.',f'Check for the small seller: 2,672 × 1.04 = 2,779. Seller and Flipkart figures use the same base of 100 current orders, so the flat and growth cases compare directly. Flipkart earns about 2 rupees less on each small-seller order; extra orders recover only a little of that, and not the full fee cost. Most of the large-brand gain comes from cheaper delivery and smaller discounts, not from the fee cut. Method: the fee cut per sample order is applied to an assumed sales mix of 45% large brands, 35% small sellers and 20% Tier 2+, scaled so total fees match reported FY26 revenue. Range for the net effect: {n(SG["All segments"]["package"]["p10_50_90"][0])} to {n(SG["All segments"]["package"]["p10_50_90"][2])} crore. Delivery savings are left out of the chart because the plan already counts them under Ekart freight. Price studies of Amazon and eBay shoppers put demand response at 1.2 to 2 times a price change, and only part of a fee cut reaches shoppers. We found no evidence for gains of 6-12% more orders, so we do not assume them. Coverage counts measured return and delivery savings, new ad income and extra orders, against a control group.','A14')
tb(s,.5,1.4,6.2,.35,'If all sellers got the new terms',15,NAVY,True)
wf(s,.5,1.75,6.2,2.75,[('Lower fees',fo,False),('Extra orders\nand ads',co-fo,False),('Fewer returns,\nless discount',pk-co,False),('Net effect',pk,True)],11.5,40)
tb(s,7.0,1.4,5.8,.35,'Seller profit per 100 current orders (₹)',15,NAVY,True)
Z='Seller profit per 100 orders if volume does not grow (₹)'; P1='Seller profit per 100 current orders (₹)'; FC='Flipkart contribution per 100 current orders (₹)'
bars(s,7.0,1.75,5.83,2.75,SN,[('Now',[u(P1,c) for c in 'BDF']),('New terms, same orders',[u(Z,c) for c in 'CEG']),('New terms, with extra orders',[u(P1,c) for c in 'CEG'])],[GREY,BLUE,NAVY],True,10.5,40)
gw=[round((U[f'{c}16'].value-1)*100) for c in 'CEG']
rg=lambda v:f'{v[0]:.0f}-{v[2]:.0f}%'
need=lambda k:'No number is enough' if CV[k]['treated_uplift_needed_no_savings'][1]>500 else f"{CV[k]['treated_uplift_needed_no_savings'][1]:.0f}%"
table(s,.5,4.6,7.75,[2.75,1.65,1.65,1.75],[['For each seller type']+SN,['Flipkart per order, same orders (₹)']+[f'{n(U[a_+"40"].value)} → {n(U[b_+"40"].value)}' for a_,b_ in ('BC','DE','FG')],['Flipkart per 100, extra orders (₹)']+[f'{n(u(FC,a_))} → {n(u(FC,b_))}' for a_,b_ in ('BC','DE','FG')],['Fee cut per order']+[f"₹{n(-GR['per_order_change_rs'][k]['fee'])}" for k in SN],['Extra orders needed to pay for it']+[need(k) for k in SN],['Extra orders evidence supports']+[rg(SG[k]['treated_seller_uplift_pct']) for k in SN],['Our rollout','If stock savings show','5% trial first','First: prepaid rewards']],.325,12.5,12.5,.34)
card(s,8.45,4.65,4.38,2.27,'The rule for every rollout',['**Expand** when measured savings and new income cover the fee cost for two quarters','**Stop** if they cover under 70% after two quarters',f'**Cap** the cost at ₹{n(R(reinv,10))} crore a year, already set aside from ad gains','**Track** returns, delivery cost and seller retention (Appendix 8)'],size=13,gap=2)
s=slide('Appendix 15: Every idea our team raised, and what we did with it','Effect is our judgement unless a number is given. Source: team discussion; research notes; team model.','We listed every idea and asked three things: does it fix a problem named in the case, can Flipkart afford it now, and can we measure it? Brand data, samples and off-peak rental sit inside lines the model already has, so no extra profit is added for them.','A15')
table(s,.5,1.42,12.33,[3.9,1.35,7.1],[['Idea','Decision','Why'],
['Sell Cleartrip; keep a fee per booking','Use now','Ends most of an ₹805 crore loss. We count no sale price and no fee income'],
['Combine M-Now and Minutes stores','Test small','Clothes need many sizes, so ten stores and 300 items come first'],
['Track profit for each Minutes store','Use now','It costs little and decides which stores get money'],
['Paid samples and grouped brand data','Use now','Brands pay. Builds on IRIS, never one seller\'s data. Part of +₹238 crore of services'],
['Credit for shoppers when we deliver late','Test small','Same rule as missed pickups. We found no proof yet that it brings shoppers back'],
['Rent idle Minutes shelves to brands','Test small','Brands keep owning the stock. No gain counted until a store test shows one'],
['Stop the Minutes food delivery pilot','Use now','Stores must fill up first'],
['Walmart guarantees our loans for a fee','Ask','Cuts the funding need by about ₹1,100 crore if interest falls to 8.5%; not counted'],
['Rent out spare trucks and space off-peak','Use now','Part of raising Ekart\'s outside work from 31% to 40%; no extra gain counted'],
['Use asset sales to repay loans','Bonus only','₹1,000 crore repaid saves about ₹100 crore a year; the operating loss stays'],
['Small delivery charge for small sellers','Rejected','The case warns against raising charges, and rivals are cutting theirs'],
['Seller reputation badge; help for new sellers','Use now','Rewards good service with visibility, not cash'],
['Instant refund through super.money','Later','First show refund status in one place; then test speed, with fraud checks'],
['AI personal picks','Existing tools','Use what Flipkart already has; no new AI app'],
['AR, donations, family cart, price history, buyback','Later','Money is tight, and they don\'t fix wrong orders or slow refunds']],.345,12.5,12.5,.36)
s=slide('Appendix 16: Legal limits the plan respects','Source: Khaitan & Co; Argus Partners; Mirvo Legal; Taxmann; Cyril Amarchand Mangaldas; TaxGuru; LiveLaw; Gazette G.S.R. 789(E), 9 Sept 2026; pre-case p.20. This is not legal advice.','Counsel should confirm each point. New e-commerce rules: rule 5(6) limits using customer data to sell goods that share the marketplace\'s brand or to promote a linked seller. The consent wording sits in the second part only, so lawyers differ on whether consent also allows own-brand use. It is not a general consent rule and does not mention rewards plans.','A16')
table(s,.5,1.42,12.33,[2.2,5,5],[['Area','What applies','What we changed'],['Foreign-owned marketplaces','Can\'t own or control sellers\' stock; services must be fair and arm\'s-length','Demand planning only recommends placement, on equal terms for all sellers'],['Dark stores','Trade bodies have asked for scrutiny of quick-commerce stocking','Openings pause, and sellers hold the stock if rules tighten'],['Customer data','Main privacy duties start about 13 May 2027; no exemption for group companies','Shared login is optional, with consent for each purpose'],['Listing','At ₹1-5 lakh crore value, the public offer must be at least ₹6,250 crore and 2.75%','Listing only after breakeven; loss-making route kept as a fallback'],['Employee options','Leavers can keep vested options, subject to company terms','Former staff join a capped window'],['Competition case','High Court judgment reserved in April 2026; no later ruling found','No preferred-seller terms; published fee card'],['GST on delivery','5% without input credit since 1 Nov 2026; past exposure is disputed','₹150 crore a year absorbed in the base case'],['Payments for missed promises','A 2022 tax circular (178/10/2022) generally treats damages for a broken contract as outside GST','Seller terms call it compensation; a tax adviser confirms'],['New e-commerce rules','Since 1 January 2027: clear return terms, clear labels on paid listings, and consent before customer data promotes linked sellers','One return tracker; ads labelled; no such use without consent. Own-brand use may be barred: counsel to confirm']],.56,12.5,12.5,.4)
s=slide('Appendix 17: Main sources','Read between 29 December 2026 and 2 January 2027. Checked in company documents: Walmart Q2 and Q3 FY27, Swiggy Q1 FY27. Flipkart figures are press reports of its filings, which we did not open.','The workbook gives the source or reasoning beside each case fact and assumption.','A17')
src=[['Topic','Source'],['Case facts','Indian Case Challenge 2027 Pre-Case, Business Club, IIT Kharagpur'],['Group costs and stock options','startupfox.in (18 Oct 2026); bwdisrupt.com and inc42.com (16 Oct 2026)'],['Cleartrip, Myntra, super.money','entrackr.com and inc42.com FY26 reports; Adani Enterprises FY25 accounts'],['Ekart and peer values','inc42.com; screener.in and stockanalysis.com market data (28-29 Dec 2026)'],['Minutes','indianretailer.com (28 Dec 2026); storyboard18.com on UBS (6 Sept 2026); techcrunch.com (22 Aug 2026)'],['Blinkit and Instamart','Swiggy Q1 FY27 letter; press reports of Q2 FY27 letters; Mint on Instamart stores; bestmediainfo.com on Elara (Dec 2026)'],['Seller fees and failed deliveries','seller.flipkart.com; globalwebsters.com; clickpost.ai; upstox.com (Aug 2026); JM Financial (Jan 2026)'],['Rivals\' seller terms and growth','sell.amazon.in; press.aboutamazon.com (Mar 2026); inc42.com; Meesho filings; businesstoday.in (6 Nov 2026)'],['Demand, seller programmes','NBER working papers 20052 and 18018; Mercado Libre filing (Oct 2025); easystore.co on Shopee'],['Demand planning','ideas.repec.org: INFORMS Journal on Applied Analytics, vol. 56 (2026)'],['Refunds, support and loyalty','phys.org on Marketing Science (2026); techcrunch.com on Meesho (2024); lapaas.com on Tata Neu and LocalCircles (21 Dec 2026)'],['Shoppers','Bain with Flipkart, How India Shops Online 2026'],['M-Now, size help, brand data','afaqs.com and franchiseindia.com on M-Now; yourstory.com (July 2026) on Myntra\'s size help; inc42.com on IRIS'],['Walmart on Flipkart','Walmart Q2 and Q3 FY27 earnings releases (20 Aug and 19 Nov 2026)'],['Leadership and staff shares','corporate.walmart.com (3 Dec 2026); indianstartupnews.com (5 Dec 2026); hrkatha.com (Oct 2026)']]
table(s,.5,1.42,12.33,[3,9.3],src,.33,12,12.5,.34)
g_=lambda k_:[PF[k_]['breakeven'],n(PF[k_]['q4fy29']),n(PF[k_]['equity'])]
s=slide('Appendix 18: One rule for both sides: whoever breaks the promise pays','₹ crore unless stated. Amounts are trial proposals. Monthly figures are made up to show the format. Source: RBI circular of 20 Sept 2019 on failed payments; team model.','Precedent: since 2019 the RBI has told banks to pay customers for failed transactions that are not reversed in time, 100 rupees a day in many cases, without waiting for a complaint. We did not find an Indian marketplace that pays both sellers and shoppers this way, but our search was limited. Late packing uses the 30 rupee fine that sellers already pay, sent to the shopper instead of kept, so it is not a new charge; Flipkart gives up that fine income, which it does not publish. Trial cost: 10 crore orders x 5% missed pickups x 30 = 15 crore, and up to another 15 crore if 5% of orders reach prepaid shoppers late. Both come from the 1,130 crore trial cap. The table runs the rule across all sellers from FY28. The middle case assumes 200 crore orders a year, 15% failing, 120 rupees wasted on each and about a sixth of them prevented: 600 saved and 300 paid. None of those inputs is published, so we leave any gain out of the plan. To avoid double counting, every case below our plan keeps only half of the Ekart freight saving. Video and extra refund fraud would cost more; that is why video is limited to one test.','A18')
table(s,.5,1.42,7.6,[1.75,2.35,1.35,2.5],[['Broken promise','Who pays whom','Amount','Proof'],['We miss a pickup','Flipkart pays the seller','₹30','Seller marked ready; no pickup scan'],['We deliver late (prepaid)','Flipkart credits the shopper','₹30','Delivery scan after the date'],['Seller packs late','Today\'s fine goes to the shopper','₹30','Ready scan after the deadline'],['Wrong or damaged item','Whoever caused it','Refund and return cost','Packing photo; video only in a phone test']],.5,12.5,12.5,.36)
tb(s,8.3,1.38,4.53,.32,'Monthly promise report (sample)',15,NAVY,True)
table(s,8.3,1.78,4.53,[3.0,1.5],[['One month in the trial','Result'],['Promises kept','90 in 100'],['Missed pickups, paid to sellers','₹1.1 crore'],['Late orders, paid to shoppers','₹1.0 crore'],['Average promised delivery time','3.2 days']],.37,12.5,12.5,.34)
tb(s,.5,4.0,7.6,.32,'If we ran it for every seller: the saving decides',15,NAVY,True)
table(s,.5,4.35,7.6,[3.9,1.2,1.2,1.3],[['Saving and payout a year','Breakeven','Q4 FY29','Equity'],['**Our plan:** rule not counted']+g_('Our plan: rule not counted'),['Saves 600, pays 300']+g_('Middle: saves 600, pays 300, half the freight saving'),['Saves 240, pays 300']+g_('Low: saves 240, pays 300, half the freight saving'),['Saves nothing, pays 300']+g_('Pays 300, saves nothing, half the freight saving'),['Saves nothing, pays 600']+g_('Pays 600, saves nothing, half the freight saving')],.36,12.5,12.5,.34,bold0=False)
tb(s,.5,6.52,7.6,.4,'Rows below our plan count only half of Ekart\'s freight saving, to avoid double counting.',12.5)
card(s,8.3,4.0,4.53,1.42,'How we stop cheating',['Seller and rider both confirm each scan','Monthly audit; repeat false claims lose the payment','Riders never pay, so they don\'t rush or fake scans'],size=12.5,gap=2)
card(s,8.3,5.52,4.53,1.42,'When we go wider, or stop',['Wider: savings cover the cost for two quarters','Stop shopper credit if repeat orders don\'t rise','Report goes public after two audited quarters'],size=12.5,gap=2)
s=slide('Appendix 19: Scores, market share, self-funding and the value of a kept shopper','₹ crore unless stated. Scores are team judgement, 1 weak to 5 strong. Source: pre-case p.3, 9-10; Bain with Flipkart (2026); team model.','Market share: FY26 is matched to calendar 2025 and FY30 to 2029. The market grows from about 5,70,900 crore in 2025 to about 15,25,300 in 2030 (case, midpoints). Quick commerce is 16.5% of it in 2025 and about 5,88,300 in 2030. Flipkart starts at 55%, the case midpoint. Its sales outside Minutes are assumed to grow 15%, 13%, 12% and 11%, the same as marketplace and delivery income in our base case. Minutes sales use a 517 rupee order. Second reading: the case\'s shares add up to more than the market outside quick commerce, so 55% may already leave quick commerce out. Then we go from 55% to 52% outside it, and from 47% to 37% of all online sales. Breakeven and funding do not change. Self-funding dates extend the FY30 pace beyond the model. Value of a kept shopper assumes average spending; new or nearly lost shoppers may spend less. Script: tests/review_points.py.','A19')
tb(s,.5,1.38,6.0,.3,'Sub-scores behind slide 4',14.5,NAVY,True)
table(s,.5,1.72,6.0,[1.75,.8,.8,.8,.8,.7,.8],[['Business','Cash','Group','Capital','Return','Risk','Score'],['Weight','30%','25%','20%','15%','10%','']]+[[l]+[n(G[f'{c}{r}'].value) for c in 'BCDEF']+['**'+f1(k_)+'**'] for l,k_,r in sorted([(('Marketplace, ads' if G[f'A{r}'].value=='Marketplace and ads' else G[f'A{r}'].value),G[f'A{r}'].value,r) for r in range(9,15)],key=lambda q:-sc[q[1]][0])],.3,12.5,12.5,.34,num=False)
tb(s,6.83,1.38,6.0,.3,'Our share of online sales',14.5,NAVY,True)
P_=lambda v:f'{v*100:.0f}%'
M25=570900; O25=M25-SHR["quick25"]; gr_=SHR["other_share_fy30"]/SHR["other_share_now"]; O29=O25*(1+SHR["g_other"])**4; M29_=(SHR["other_share_fy30"]*O29+SHR["minutes_fy30"])/SHR["all_fy30"]
A47=(.55*O25+SHR["minutes_fy26"])/M25; A37=(.55*gr_*O29+SHR["minutes_fy30"])/M29_; assert round(A47*100)==47 and round(A37*100)==37 and round(55*gr_)==52
table(s,6.83,1.72,6.0,[3.6,1.05,1.05],[['Share','FY26','FY30'],['Outside quick commerce',P_(SHR['other_share_now']),P_(SHR['other_share_fy30'])],['All online sales, our plan',P_(SHR['all_now']),P_(SHR['all_fy30'])],['All online, 100 new stores a month in FY28',P_(SHR['all_now']),P_(CH['share_chase'])],['All online, Minutes handed over',P_(SHR['all_now']),P_(CH['share_none'])],['All online, if the 55% leaves out quick commerce',P_(A47),P_(A37)]],.3,12.5,12.5,.34)
tb(s,6.83,3.6,6.0,.9,[f'Chasing stores adds {(CH["share_chase"]-CH["share_plan"])*100:.1f} points, needs ₹{n(R(CH["equity"]-eqt,50))} crore more and costs a quarter.','**If our share outside quick commerce drops under 60%:** put 45% of ad gains into prices, not 30%. That costs one quarter and about ₹1,500 crore.'],12.5,gap=4)
tb(s,.5,4.5,6.0,.3,'When Flipkart funds itself',14.5,NAVY,True)
table(s,.5,4.84,6.0,[2.9,1.15,1.1,1.1],[['Case','Needs a year','End of FY30','From']]+[[l,n(SF[k_]['need']),n(SF[k_]['have']),SF[k_]['quarter']] for l,k_ in (('Our plan','plan'),('Sell 20% of Ekart','sell 20% of Ekart, repay debt'),('Loans at 8.5%','loans at 8.5%'),('Leave Minutes','leave Minutes'),('All three','all three'))],.33,12.5,12.5,.34)
tb(s,6.83,4.68,6.0,.3,'One more shopper in 100 stays',14.5,NAVY,True)
table(s,6.83,5.02,6.0,[3.4,2.6],[['Step','Working'],['Shoppers kept','1% × 22 crore = 22 lakh'],['Sales each, a year',f'3,13,995 ÷ 22 crore = ₹{n(R(KP["gmv_per_user"],10))}'],['Extra sales',f'₹{n(R(KP["point_gmv"],10))} crore'],['Left after delivery costs, at 4%',f'₹{n(KP["point_contrib"])} crore a year at most']],.33,12.5,12.5,.34,num=False)
prs.core_properties.title='Flipkart turnaround plan'; prs.core_properties.author=''
prs.core_properties.last_modified_by=''; prs.save('ICC27_Flipkart_Solution.pptx'); print('slides',len(prs.slides))
