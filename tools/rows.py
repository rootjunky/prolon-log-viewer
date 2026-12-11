import sys, importlib.util
spec = importlib.util.spec_from_file_location('x', sys.argv[1]); x = importlib.util.module_from_spec(spec); spec.loader.exec_module(x)
ole = x.OLE(open(sys.argv[2],'rb').read())
sheets, names, sst = x.biff_dump(ole.read('Workbook'))
s = [s for s in sheets if s['name']==sys.argv[3]][0]
rows = {}
for (r,c),v in s['cells'].items(): rows.setdefault(r,{})[c]=v
lo, hi = int(sys.argv[4]), int(sys.argv[5])
for r in sorted(rows):
    if lo<=r+1<=hi:
        print(r+1, ' | '.join(f"{x.colname(c)}={rows[r][c]!r}" for c in sorted(rows[r])))
print('maxrow', max(rows)+1, 'maxcol', x.colname(max(c for r in rows for c in rows[r])))
