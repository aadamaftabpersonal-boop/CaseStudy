import sys,pypdf
r=pypdf.PdfReader(sys.argv[1])
for i,p in enumerate(r.pages,1): print('#### PAGE',i); print(p.extract_text())
