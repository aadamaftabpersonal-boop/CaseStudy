import openpyxl,re,sys
from openpyxl.utils import column_index_from_string as ci
F='Flipkart_turnaround_model.xlsx'
f=openpyxl.load_workbook(F);v=openpyxl.load_workbook(F,data_only=True)
pat=re.compile(r"(\$?)([A-Z]{1,2})(\$?)(\d+)(?![\d(])")
def rc(s,c):
    return pat.sub(lambda m:('$'+m[2] if m[1] else f'C[{ci(m[2])-c.column}]')+('$' if m[3] else '')+m[4],s)
for n in sys.argv[1:]:
    ws=f[n];print('=====',n)
    for r in ws.iter_rows():
        prev=None;o=[]
        for c in r:
            if c.value is None: continue
            x=v[n][c.coordinate].value
            if isinstance(x,float): x=round(x,3)
            if str(c.value).startswith('='):
                k=rc(str(c.value),c)
                o.append(f'{c.coordinate} ~ {x}' if k==prev else f'{c.coordinate}:{c.value} => {x}'); prev=k
            else: o.append(f'{c.coordinate}:{c.value}');prev=None
        if o: print(' | '.join(o))
