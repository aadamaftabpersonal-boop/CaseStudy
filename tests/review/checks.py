import openpyxl,sys
W=openpyxl.load_workbook('Flipkart_turnaround_model.xlsx',data_only=True)
E=W['EBITDA'];C=W['Cash and debt'];M=W['Minutes'];S=W['Seller orders'];K=W['Scorecard'];A=W['Assumptions']
yr=lambda ws,r,c0:sum(ws.cell(r,c).value for c in range(c0,c0+4))
cols={'FY27':3,'FY28':7,'FY29':11,'FY30':15}
GMV0=570900*.55
print('ads % of GMV; GMV grown at 15/18/20%, base,down,up')
for n,(y,c) in enumerate(cols.items(),1):
    print(y,[(nm,round(yr(E,r,c)),[round(100*yr(E,r,c)/(GMV0*(1+g)**(n+.25)),2) for g in(.15,.18,.20)]) for nm,r in(('dn',5),('base',27),('up',49))])
print('FY26 ads/GMV cal25',9597/GMV0)
print('ad+core rev');
for y,c in cols.items():
    e=yr(E,43,c);pre=e+2922;add=yr(E,27,c)+yr(E,28,c)-39375+0
    seller=yr(E,27,c)+yr(E,28,c); fin=-C.cell(62,{'FY27':3,'FY28':4,'FY29':5,'FY30':6}[y]).value
    n=list(cols).index(y)+1
    print(y,'EBITDA',round(e),'pre',round(pre),'seller rev',round(seller),'group rev@12%',round(145880*1.12**n),'margin',round(100*pre/(145880*1.12**n),2),'fin',round(fin),'cover',round(pre/fin,2),'debt/pre',round(23528.5/pre,1))
print('runrate Q4FY30 pre',2804/2353, 23528/2804)
print('Minutes: annualised EBITDA Q4FY29,Q4FY30', M['N23'].value*4,M['R23'].value*4,'crore; AOV',M['B12'].value)
print('Minutes annualised NOV Q4FY30 cr', 1463.6*1616.27*365*M['B12'].value/1e7)
print('metro/tier2 share of BE',1250/1300,613.6/800)
print('Ekart cumulative freight gain p.a. by quarter vs 444:',[(E.cell(26,c).value,round(4*E.cell(34,c).value)) for c in range(7,19)])
print('RANK test',[ (K.cell(r,1).value,repr(K.cell(r,7).value),repr(K.cell(r,8).value)) for r in range(9,15)])
f=openpyxl.load_workbook('Flipkart_turnaround_model.xlsx');print(f['Scorecard']['J12'].value,f['Scorecard']['H12'].value)
# success fee
p=1200*.88;base=S['E32'].value/100
print('small seller profit/extra order before fee',base,'fee@3%',.03*p,'break-even fee',base/p,'seller 100-order profit by fee',{x:round(110*base-10*x*p) for x in(0,.01,.015,.02,.025,.03)},'FK contribution',{x:round(16128.64-10*(.03-x)*p) for x in(.01,.015,.02)})
print('tier2: FK flat',S['G40'].value*100,'growth',S['G31'].value,'large extra order', 45.0625)
print('portfolio 879.5/',[879.5/x for x in(5891,2969,1105.24+2969)])
print('equity/round',11132.5/23500,11132.5/18800,11132.5/21150)
# downside equity to hold debt
d=[C.cell(17,c).value for c in(4,5,6)];fi=[C.cell(8,c).value for c in(4,5,6)]
print('downside equity to hold debt at FY27',-(d[0]+d[1]-fi[1]+fi[0]+d[2]-fi[2]+fi[0]))
print('no-Ekart-sale equity',11132.5+2638.8,'by yr FY29',1569.8+2638.8)
print('reinvest',.3*.5*(4*4279.57-9597),'charge cut 5-8.4% of 29778',.05*29778,.084*29778)
print('Minutes openings at 30-35/mth 3yrs setup less 480',[m*36*2-480 for m in(30,35)])
