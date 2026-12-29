import openpyxl,sys
f=openpyxl.load_workbook('Flipkart_turnaround_model.xlsx');v=openpyxl.load_workbook('Flipkart_turnaround_model.xlsx',data_only=True)
for ws in f:
    print('=====',ws.title,ws.dimensions)
    for r in ws.iter_rows():
        o=[]
        for c in r:
            if c.value is None: continue
            x=v[ws.title][c.coordinate].value
            if isinstance(x,float): x=round(x,4)
            o.append(f'{c.coordinate}:{c.value}'+(f' => {x}' if str(c.value).startswith('=') else ''))
        if o: print(' | '.join(o))
print(f.defined_names)
