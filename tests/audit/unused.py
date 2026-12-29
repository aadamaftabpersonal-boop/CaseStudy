import openpyxl,re
w=openpyxl.load_workbook('Flipkart_turnaround_model.xlsx');allf=[(s.title,str(c.value)) for s in w for r in s.iter_rows() for c in r if str(c.value).startswith('=')]
def used(sh,cell):
    col,row=re.match(r'([A-Z]+)(\d+)',cell).groups()
    return any(re.search((r"'"+sh+r"'" if ' ' in sh else sh)+rf"!\$?{col}\$?{row}(?!\d)",f) for _,f in allf)
for r in range(5,35):
    if not used('Case facts',f'B{r}'): print('unused fact',r,w['Case facts'].cell(r,1).value)
for r in range(6,60):
    for c in 'CDE':
        if w['Assumptions'][f'{c}{r}'].value is not None and not used('Assumptions',f'{c}{r}'): print('unused',c,r,w['Assumptions'].cell(r,1).value)
