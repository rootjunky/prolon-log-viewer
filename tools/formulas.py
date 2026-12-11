"""Decompile BIFF8 formulas (incl. shared formulas) from a sheet. usage: formulas.py inspect.py file.xls sheet"""
import sys, struct, importlib.util
spec = importlib.util.spec_from_file_location('x', sys.argv[1]); x = importlib.util.module_from_spec(spec); spec.loader.exec_module(x)
F = {0:'COUNT',1:'IF',2:'ISNA',3:'ISERROR',4:'SUM',5:'AVERAGE',6:'MIN',7:'MAX',8:'ROW',9:'COLUMN',10:'NA',13:'DOLLAR',15:'SIN',19:'PI',20:'SQRT',24:'ABS',25:'INT',26:'SIGN',27:'ROUND',28:'LOOKUP',29:'INDEX',30:'REPT',31:'MID',32:'LEN',33:'VALUE',34:'TRUE',35:'FALSE',36:'AND',37:'OR',38:'NOT',39:'MOD',48:'TEXT',63:'RAND',64:'MATCH',65:'DATE',66:'TIME',67:'DAY',68:'MONTH',69:'YEAR',71:'HOUR',72:'MINUTE',73:'SECOND',74:'NOW',76:'ROWS',77:'COLUMNS',78:'OFFSET',82:'SEARCH',97:'ATAN2',100:'CHOOSE',101:'HLOOKUP',102:'VLOOKUP',105:'ISREF',109:'LOG',111:'CHAR',112:'LOWER',113:'UPPER',115:'LEFT',116:'RIGHT',117:'EXACT',118:'TRIM',119:'REPLACE',120:'SUBSTITUTE',124:'FIND',125:'CELL',126:'ISERR',127:'ISTEXT',128:'ISNUMBER',129:'ISBLANK',130:'T',131:'N',140:'DATEVALUE',141:'TIMEVALUE',148:'INDIRECT',150:'CALL',162:'CLEAN',169:'COUNTA',183:'PRODUCT',184:'FACT',197:'TRUNC',198:'ISLOGICAL',212:'ROUNDUP',213:'ROUNDDOWN',216:'RANK',219:'ADDRESS',220:'DAYS360',221:'TODAY',227:'MEDIAN',228:'SUMPRODUCT',255:'<udf>',269:'AVEDEV',285:'FLOOR',288:'CEILING',298:'ISEVEN',325:'LARGE',326:'SMALL',336:'CONCATENATE',337:'POWER',342:'RADIANS',343:'DEGREES',344:'SUBTOTAL',345:'SUMIF',346:'COUNTIF',347:'COUNTBLANK',359:'HYPERLINK',}
FA = {}  # fixed-arg counts
for k,v in {2:1,3:1,10:0,8:1,9:1,15:1,19:0,20:1,24:1,25:1,26:1,27:2,30:2,31:3,32:1,33:1,34:0,35:0,38:1,39:2,48:2,63:0,65:3,66:3,67:1,68:1,69:1,71:1,72:1,73:1,74:0,76:1,77:1,97:2,105:1,111:1,112:1,113:1,117:2,118:1,119:4,126:1,127:1,128:1,129:1,130:1,131:1,140:1,141:1,148:1,162:1,184:1,198:1,221:0,285:2,288:2,298:1,325:2,326:2,337:2,342:1,343:1,346:2,347:1}.items(): FA[k]=v
def cn(c): return x.colname(c & 0x3FFF)
def ref(r, c, rel_r, rel_c, base=None):
    if base and (rel_r or rel_c):
        br, bc = base
        if rel_r: r = (br + (r if r < 32768 else r - 65536)) & 0xFFFF
        if rel_c: c = (bc + (c if c < 128 else c - 256)) & 0xFF
    return f"{'' if rel_c else '$'}{x.colname(c)}{'' if rel_r else '$'}{r+1}"
def decomp(b, sheets, names, base=None, shared=None):
    st = []; i = 0
    while i < len(b):
        t = b[i]; i += 1
        tb = t & 0x9F if t >= 0x20 else t
        if t == 0x01:
            r, c = struct.unpack_from('<HH', b, i); i += 4; st.append(f"SHARED@{x.colname(c)}{r+1}"); continue
        if 0x03 <= t <= 0x11:
            op = {3:'+',4:'-',5:'*',6:'/',7:'^',8:'&',9:'<',10:'<=',11:'=',12:'>=',13:'>',14:'<>',15:' ',16:',',17:':'}[t]
            bb = st.pop(); a = st.pop(); st.append(f"{a}{op}{bb}"); continue
        if t == 0x12: st.append('+'+st.pop()); continue
        if t == 0x13: st.append('-'+st.pop()); continue
        if t == 0x14: st.append(st.pop()+'%'); continue
        if t == 0x15: st.append('('+st.pop()+')'); continue
        if t == 0x16: st.append(''); continue
        if t == 0x17:
            n = b[i]; fl = b[i+1]; i += 2
            if fl & 1: s = b[i:i+2*n].decode('utf-16-le'); i += 2*n
            else: s = b[i:i+n].decode('latin-1'); i += n
            st.append('"'+s+'"'); continue
        if t == 0x19:
            fl = b[i]; i += 1
            if fl & 0x04:
                n = struct.unpack_from('<H', b, i)[0]; i += 2 + 2*(n+1)
            else: i += 2
            if fl & 0x10: st.append(f"SUM({st.pop()})")
            continue
        if t == 0x1C: st.append({0:'#NULL!',7:'#DIV/0!',15:'#VALUE!',23:'#REF!',29:'#NAME?',36:'#NUM!',42:'#N/A'}.get(b[i])); i += 1; continue
        if t == 0x1D: st.append('TRUE' if b[i] else 'FALSE'); i += 1; continue
        if t == 0x1E: st.append(str(struct.unpack_from('<H', b, i)[0])); i += 2; continue
        if t == 0x1F: st.append(repr(struct.unpack_from('<d', b, i)[0])); i += 8; continue
        cls = t & 0x1F
        if cls == 0x01 and t >= 0x20:  # ptgFunc
            fi = struct.unpack_from('<H', b, i)[0]; i += 2; n = FA.get(fi, 1)
            args = st[len(st)-n:] if n else []; del st[len(st)-n:]
            st.append(f"{F.get(fi, 'F%d'%fi)}({','.join(args)})"); continue
        if cls == 0x02:
            n = b[i]; fi = struct.unpack_from('<H', b, i+1)[0] & 0x7FFF; i += 3
            args = st[len(st)-n:] if n else []; del st[len(st)-n:]
            st.append(f"{F.get(fi, 'F%d'%fi)}({','.join(args)})"); continue
        if cls == 0x03: st.append(names[struct.unpack_from('<H', b, i)[0]-1]); i += 4; continue
        if cls in (0x04, 0x0C):
            r, c = struct.unpack_from('<HH', b, i); i += 4
            st.append(ref(r, c & 0xFF, c & 0x8000, c & 0x4000, base if cls == 0x0C else None) if cls == 0x0C else ref(r, c & 0xFF, c & 0x8000, c & 0x4000)); continue
        if cls in (0x05, 0x0D):
            r1, r2, c1, c2 = struct.unpack_from('<HHHH', b, i); i += 8
            bb = base if cls == 0x0D else None
            st.append(ref(r1, c1 & 0xFF, c1 & 0x8000, c1 & 0x4000, bb) + ':' + ref(r2, c2 & 0xFF, c2 & 0x8000, c2 & 0x4000, bb)); continue
        if cls == 0x07: st.append('#REF!'); i += 4; continue
        if cls == 0x0A: st.append('#REF!'); i += 4; continue
        if cls == 0x0B: st.append('#REF!'); i += 8; continue
        if cls == 0x1A:
            xi, r, c = struct.unpack_from('<HHH', b, i); i += 6
            st.append(f"[{xi}]!" + ref(r, c & 0xFF, c & 0x8000, c & 0x4000)); continue
        if cls == 0x1B:
            xi, r1, r2, c1, c2 = struct.unpack_from('<HHHHH', b, i); i += 10
            st.append(f"[{xi}]!" + ref(r1, c1 & 0xFF, c1 & 0x8000, c1 & 0x4000) + ':' + ref(r2, c2 & 0xFF, c2 & 0x8000, c2 & 0x4000)); continue
        if cls == 0x19: st.append('#NAMEX'); i += 6; continue
        st.append(f'<ptg {t:#x}>'); break
    return '='+' '.join(st)

ole = x.OLE(open(sys.argv[2], 'rb').read()); wb = ole.read('Workbook')
recs = []; i = 0
while i + 4 <= len(wb):
    rt, ln = struct.unpack_from('<HH', wb, i); recs.append((i, rt, wb[i+4:i+4+ln])); i += 4 + ln
sheets_bof = []; names = []; xti = []
for off, rt, b in recs:
    if rt == 0x85:
        cch = b[6]; fl = b[7]; sheets_bof.append((struct.unpack_from('<I', b)[0], b[8:8+cch*(2 if fl&1 else 1)].decode('utf-16-le' if fl&1 else 'latin-1')))
    if rt == 0x18:
        cch = b[3]; fl = b[14]; names.append(b[15:15+cch*(2 if fl&1 else 1)].decode('utf-16-le' if fl&1 else 'latin-1', 'replace'))
        nf = struct.unpack_from('<H', b, 4)[0]; nm=names[-1]
        print('NAME', nm, decomp(b[15+cch*(2 if fl&1 else 1):15+cch*(2 if fl&1 else 1)+nf], None, names))
want = sys.argv[3]
pos = dict(sheets_bof)
start = [p for p, n in sheets_bof if n == want][0]
k = [n for n, r in enumerate(recs) if r[0] == start][0] + 1
shared = {}
out = []
while recs[k][1] != 0x0A:
    _, rt, b = recs[k]
    if rt == 0x06:
        r, c = struct.unpack_from('<HH', b); fb = b[22:22+struct.unpack_from('<H', b, 20)[0]]
        out.append((r, c, fb))
        if recs[k+1][1] == 0x04BC:
            sb = recs[k+1][2]; r1, r2, c1, c2 = struct.unpack_from('<HHBB', sb)
            ln = struct.unpack_from('<H', sb, 8)[0]; shared[(r1, c1)] = (r1, r2, c1, c2, sb[10:10+ln])
    k += 1
for r, c, fb in out:
    s = decomp(fb, None, names)
    if s.startswith('=SHARED@'):
        cell = s[8:]; key = [kk for kk in shared if f"{x.colname(kk[1])}{kk[0]+1}" == cell]
        if key:
            s = decomp(shared[key[0]][4], None, names, base=(r, c))
    print(f"{x.colname(c)}{r+1}\t{s}")
