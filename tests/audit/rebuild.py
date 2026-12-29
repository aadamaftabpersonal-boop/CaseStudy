"""Independent rebuild. Inputs read from the sheets; all maths written here from labels/economics."""
import openpyxl,copy
wb=openpyxl.load_workbook('Flipkart_turnaround_model.xlsx',data_only=True)
F={r:wb['Case facts'].cell(r,2).value for r in range(5,35)}
AS=wb['Assumptions']; A0={s:{r:AS.cell(r,c).value for r in range(6,60)} for s,c in (('D',3),('B',4),('U',5))}
CU=wb['Customer']; feats=[[CU.cell(r,c).value for c in (2,3,4,9)] for r in range(7,11)]
Q=range(16); yr=lambda q:q//4
def ramp(q,start,n): return min(1,max(0,(q-start+1)/n))
def minutes(a,f,mode='gate',overhead=None):
    st=[1000,1200,1300,1330]; od=[a[32]]*4
    for q in range(4,16):
        if mode=='gate': st.append(st[3]*(1-a[35]*(q-3)/4) if q<8 else st[-1]+a[36]); od.append(od[-1]*(1+a[33]))
        else: st.append(st[-1]+(a[37] if q<8 else 0)); od.append(od[-1]*(1+a[34]))
    fm=a[30]*f[22]; ft=fm*f[24]; ct=ft/f[23]
    def store(o): # Rs/day for an average store
        m,d=a[31],f[25]
        return m*((o*d/m)*a[30]-fm)+(1-m)*((o*(1-d)/(1-m))*ct-ft)
    days=365/4
    base=a[40]*store(a[42])*days/1e7-a[43]/4
    prev=a[41];e=[];cx=[]
    for q in Q:
        e.append((prev+st[q])/2*store(od[q])*days/1e7-a[38]/4); cx.append(max(0,st[q]-prev)*a[39]); prev=st[q]
    return base,e,cx,st,od
def ebitda(a,f=F,adj=lambda q:0,drop=()):
    def path(b,g):
        lvl=b/4*(1+g[0])**(2.5/4);o=[lvl]
        for q in range(1,16): o.append(o[-1]*(1+g[yr(q)])**.25)
        return o
    ad=path(f[7],[a[i] for i in (6,7,8,9)]); co=path(f[10],[a[i] for i in (12,13,14,15)])
    mb,me,cx,_,_=minutes(a,f); gmv=f[28]*f[29]
    up=sum(x[2]*x[3] for x in feats); run=sum(x[1]*x[3] for x in feats); prog=gmv*up*a[45]*a[46]-run
    out=[]
    for q in Q:
        L=dict(ads=(ad[q]-f[7]/4)*a[10]*(1-a[11]),core=(co[q]-f[10]/4)*a[16],fashion=-(f[9]/4*a[17] if q>=1 else 0),
          svc=f[10]/4*a[21]*a[22]*ramp(q,5,6),freight=f[12]/4*(1-(1-a[23])**(max(0,q-3)/4)),over=a[24]/4*ramp(q,4,4),
          clear=f[14]/4*a[26]*ramp(q,6,4),superm=f[15]/4*a[27]*ramp(q,4,4),myntra=f[16]/4*a[28]*ramp(q,4,8),
          minutes=me[q]-mb,cust=prog/4*ramp(q,5,6),gst=-a[19]/4*(0 if q<2 else 2/3 if q==2 else 1),infl=-a[18]/4*(q+1)/4)
        out.append(f[5]/4+sum(v for k,v in L.items() if k not in drop)+adj(q))
    return out,cx
def cash(a,f=F,plan=False,int_mode='open',drop=(),adj=lambda q:0,addback=None,extra=(0,0,0,0),**k):
    e,cx=ebitda(a,f,adj,drop); debt,c=f[17],f[21]; eq=[];D=[]
    addback=addback or [f[31]]*4; bld=sum(x[0]*x[3] for x in feats)
    for y in range(4):
        pre=sum(e[4*y:4*y+4])+addback[y]-a[49+y]-a[53]-sum(cx[4*y:4*y+4])-a[54]+extra[y]
        if y==0: pre+=a[55]
        if y==1: pre-=bld+f[34]*a[58]
        if y==2: pre+=f[13]*a[56]*a[57]
        need=a[59]-c
        if int_mode=='open': i=debt*a[48]
        else:
            if plan and y>0: i=debt*a[48]
            else: # closing D = debt - pre + i + need ; i=r*(debt+D)/2
                i=a[48]*(2*debt-pre+need)/2/(1-a[48]/2)
        fl=pre-i; n=max(0,-(fl-need)) if plan and y>0 else 0
        nd=max(0,debt-fl-n+need); c=c+fl+n+nd-debt; debt=nd; eq.append(n);D.append(debt)
    return eq,D,e
qn=[f'Q{q%4+1} FY{27+q//4}' for q in Q]
def be(e,s=2922): return next((qn[q] for q in Q if e[q]*4+s>=0),'After FY30')
if __name__=='__main__':
    E=wb['EBITDA'];C=wb['Cash and debt'];M=wb['Minutes']
    for s,re,rc,rm in (('D',21,18,15),('B',43,36,21),('U',65,54,27)):
        eq,D,e=cash(A0[s]); mb,me,cx,st,od=minutes(A0[s],F)
        x=lambda ws,r,n,c0=3:[ws.cell(r,c0+i).value for i in range(n)]
        d=lambda u,v:max(abs(p-q) for p,q in zip(u,v))
        print(s,'EBITDA',d(e,x(E,re,16)),'Minutes',d(me,x(M,rm+2,16)),'capex',d(cx,x(M,rm+3,16)),'stores',d(st,x(M,rm,16)),'debt',d(D,x(C,rc,4)),be(e),round(e[11]*4+2922))
    eq,D,e=cash(A0['B'],plan=True);print('plan eq',d(eq,x(C,70,4)),'debt',d(D,x(C,72,4)),eq,sum(eq))
    _,me,cx,_,_=minutes(A0['B'],F,'fast');print('fast',d(me,x(M,35,16)),d(cx,x(M,36,16)))
    S=wb['Seller orders'];mx=0
    for c in range(2,8):
        g=lambda r:S.cell(r,c).value
        P,ret,V=g(5),g(14),g(16);dl=1-ret
        mand=dl*(P*(g(7)+g(9))+g(8)+g(10)); extra=(V-1)/V
        def calc(succ):
            opt=dl*P*(g(11)+g(12)+succ)
            return opt,dl*(P-P*g(6))-mand-opt-ret*g(15),mand+opt-g(17)-dl*P*(g(18)+g(21)+g(12)*g(22))-ret*g(19)-g(20)
        o,sp,fk=calc(g(13)*extra);_,sp0,fk0=calc(0)
        for r,v in ((25,mand),(26,o),(27,(mand+o)/(dl*P)),(28,sp),(29,fk),(30,sp*100*V),(31,fk*100*V),(32,sp0*100),(40,fk0)): mx=max(mx,abs(g(r)-v))
    print('seller',mx)
    # ablations
    B=A0['B']
    def show(n,a=None,f=F,sbc=2922,**k):
        a={**B,**(a or {})}; eq,D,e=cash(a,f,plan=True,**k)
        r=[v*4+sbc for v in e]; print(f'{n:52s} {be(e,sbc):11s} Q4FY29 {r[11]:7.0f} Q4FY30 {r[15]:7.0f} eq {sum(eq):7.0f} FY27debt {D[0]:7.0f}')
    show('base'); show('no freight',drop=('freight',)); show('no myntra',drop=('myntra',)); show('no overhead',drop=('over',)); show('no freight+overhead',drop=('freight','over'))
    show('no freight+overhead+myntra',drop=('freight','over','myntra'))
    show('no services',drop=('svc',)); show('no cleartrip',drop=('clear',)); show('interest avg 10%',int_mode='avg'); show('interest avg 12.3%',{48:.123},int_mode='avg'); show('interest open 12.3%',{48:.123})
    show('WC stays 3000',{50:3000,51:3000,52:3000}); show('no Ekart sale',{57:0}); show('minutes 820 orders',{32:820}); show('minutes growth 3%',{33:.03})
    show('GST absorbed 577',{19:576.5}); show('super.money revenue falls half',adj=lambda q:-146/4*ramp(q,4,4))
    show('fashion loss grows w core',adj=lambda q:-F[9]/4*B[17]*(0 if q<1 else (1.15**(2.5/4) if 0 else 1)*0.0))
    show('core margin 8%',{16:.08}); show('ad flow 40%',{10:.4})
    for p in (.1,.25):
        ab=[2922,*(2922*(1-p),)*3]; show(f'{p:.0%} of SBC paid in cash from FY28',sbc=2922*(1-p),addback=ab)
    show('customer opex from day one',adj=lambda q:0 if q<5 else -135/4*(1-ramp(q,5,6)))
    show('buyback 672 pa',{54:672}); show('leases 700 pa',extra=(-700,)*4)
    print('annual pre-SBC',[round(sum(e[4*y:4*y+4])+2922) for y in range(4)])
    adjol=-.054*145880; print('case adj op loss FY26',adjol,'FY25',-.077*145880/1.18)
    print('on that base: Q4FY29',adjol+(e[11]*4+5891),'Q4FY30',adjol+(e[15]*4+5891))
    f=B; 
    def net(m,dm,t2=800):
        fm=25*1300;ft=.6*fm;ct=ft/t2;return (m*fm+(1-m)*ft)/(dm*25+(1-dm)*ct)
    print('breakeven orders metro-only',net(1,1),'tier2-only',net(0,0),'mix',net(.45,.625))
    mb,me,cx,st,od=minutes(B,F)
    for q in (3,11,15): print(qn[q],'loaded breakeven',net(.45,.625)+1200e7/365/((st[q]+st[q-1])/2)/(.625*25+.375*24.375),'model orders',od[q],'metro store',od[q]*.625/.45)
    # Sheet-level breakeven of actual workbook formula: B21*(...) with metro-only shares
    for m,dm in ((1,1),(0,0)):
        a={**B,31:m,38:0}; ff={**F,25:dm}
        k=lambda o:25*(o*dm-m*1300+.6*1300/800*(o*(1-dm)-(1-m)*800)); print('sheet formula',m,k(1300),k(800))
    print('backcast D/B/U',[2254*a[10]*(1-a[11])+8231*a[16]-a[18] for a in A0.values()])
