#!/usr/bin/env python3
"""Minimal, dependency-free inspector for legacy .xls (OLE/CFB) files.

- Lists OLE streams
- Extracts + decompresses VBA modules (MS-OVBA)
- Dumps sheet names, cell strings/numbers from the BIFF8 Workbook stream
Usage: xls_inspect.py FILE OUTDIR
"""
import struct, sys, os

class OLE:
    def __init__(self, data):
        self.d = data
        h = data[:512]
        assert h[:8] == b'\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1', 'not OLE'
        self.ss = 1 << struct.unpack_from('<H', h, 30)[0]
        self.mss = 1 << struct.unpack_from('<H', h, 32)[0]
        nfat = struct.unpack_from('<I', h, 44)[0]
        self.dir_start = struct.unpack_from('<I', h, 48)[0]
        self.mini_cut = struct.unpack_from('<I', h, 56)[0]
        minifat_start = struct.unpack_from('<I', h, 60)[0]
        difat_start, ndifat = struct.unpack_from('<II', h, 68)
        difat = list(struct.unpack_from('<109I', h, 76))
        s = difat_start
        for _ in range(ndifat):
            sec = self.sector(s)
            n = self.ss // 4
            vals = struct.unpack_from('<%dI' % n, sec)
            difat += vals[:-1]; s = vals[-1]
        difat = [x for x in difat if x < 0xFFFFFFFA][:nfat]
        self.fat = []
        for s in difat:
            self.fat += struct.unpack_from('<%dI' % (self.ss // 4), self.sector(s))
        self.minifat = []
        if minifat_start < 0xFFFFFFFA:
            mf = self.chain(minifat_start)
            self.minifat = list(struct.unpack_from('<%dI' % (len(mf) // 4), mf))
        dirdata = self.chain(self.dir_start)
        self.entries = []
        for i in range(len(dirdata) // 128):
            e = dirdata[i*128:(i+1)*128]
            nl = struct.unpack_from('<H', e, 64)[0]
            name = e[:max(nl-2, 0)].decode('utf-16-le', 'replace')
            typ = e[66]
            left, right, child = struct.unpack_from('<III', e, 68)
            start = struct.unpack_from('<I', e, 116)[0]
            size = struct.unpack_from('<Q', e, 120)[0] & 0xFFFFFFFF
            self.entries.append(dict(name=name, type=typ, left=left, right=right,
                                     child=child, start=start, size=size, idx=i))
        root = self.entries[0]
        self.ministream = self.chain(root['start'])[:root['size']] if root['start'] < 0xFFFFFFFA else b''
        self.paths = {}
        self._walk(root['child'], '')

    def sector(self, n):
        o = 512 + n * self.ss
        return self.d[o:o+self.ss]

    def chain(self, start):
        out = []; s = start; seen = set()
        while s < 0xFFFFFFFA and s not in seen:
            seen.add(s); out.append(self.sector(s)); s = self.fat[s]
        return b''.join(out)

    def minichain(self, start):
        out = []; s = start
        while s < 0xFFFFFFFA:
            out.append(self.ministream[s*self.mss:(s+1)*self.mss]); s = self.minifat[s]
        return b''.join(out)

    def _walk(self, idx, prefix):
        if idx >= 0xFFFFFFFA or idx >= len(self.entries): return
        e = self.entries[idx]
        self._walk(e['left'], prefix); self._walk(e['right'], prefix)
        p = prefix + e['name']
        self.paths[p] = e
        if e['type'] == 1:
            self._walk(e['child'], p + '/')

    def read(self, path):
        e = self.paths[path]
        if e['size'] < self.mini_cut:
            return self.minichain(e['start'])[:e['size']]
        return self.chain(e['start'])[:e['size']]


def ovba_decompress(buf):
    if not buf or buf[0] != 1: return b''
    out = bytearray(); pos = 1
    while pos < len(buf):
        hdr = struct.unpack_from('<H', buf, pos)[0]; pos += 2
        size = (hdr & 0x0FFF) + 3
        compressed = hdr & 0x8000
        end = min(pos + size - 2, len(buf))
        start = len(out)
        if not compressed:
            out += buf[pos:pos+4096]; pos += 4096; continue
        while pos < end:
            flags = buf[pos]; pos += 1
            for bit in range(8):
                if pos >= end: break
                if not (flags >> bit) & 1:
                    out.append(buf[pos]); pos += 1
                else:
                    tok = struct.unpack_from('<H', buf, pos)[0]; pos += 2
                    dpos = len(out) - start
                    bc = max((dpos - 1).bit_length(), 4)
                    lmask = 0xFFFF >> bc
                    off = (tok >> (16 - bc)) + 1
                    ln = (tok & lmask) + 3
                    for _ in range(ln):
                        out.append(out[-off])
        pos = end
    return bytes(out)


def vba_modules(ole):
    base = None
    for p in ole.paths:
        if p.endswith('VBA/dir'):
            base = p[:-3]
    if not base: return {}
    d = ovba_decompress(ole.read(base + 'dir'))
    mods = {}; i = 0; name = None
    while i + 6 <= len(d):
        rid, sz = struct.unpack_from('<HI', d, i)
        if rid == 0x0009: sz = 6  # PROJECTVERSION special
        body = d[i+6:i+6+sz]
        if rid == 0x0019: name = body.decode('latin-1')
        elif rid == 0x0031 and name:
            off = struct.unpack_from('<I', body)[0]
            raw = ole.read(base + name)
            mods[name] = ovba_decompress(raw[off:]).decode('latin-1', 'replace')
        i += 6 + sz
    return mods


def biff_dump(wb):
    """Return list of (sheetname, {(r,c): value}) plus defined names."""
    recs = []; i = 0
    while i + 4 <= len(wb):
        rt, ln = struct.unpack_from('<HH', wb, i)
        recs.append((i, rt, wb[i+4:i+4+ln])); i += 4 + ln
    # merge CONTINUE for SST
    sst = []
    def read_ustr(chunks, ci, p):
        # chunks: list of bytes; returns (str, ci, p)
        if p >= len(chunks[ci]): ci += 1; p = 0
        buf = chunks[ci]
        cch = struct.unpack_from('<H', buf, p)[0]; p += 2
        fl = buf[p]; p += 1
        rich = fl & 8; ext = fl & 4
        nrun = extsz = 0
        if rich: nrun = struct.unpack_from('<H', buf, p)[0]; p += 2
        if ext: extsz = struct.unpack_from('<I', buf, p)[0]; p += 4
        s = ''; wide = fl & 1
        while len(s) < cch:
            if p >= len(chunks[ci]):
                ci += 1; p = 0; wide = chunks[ci][0] & 1; p = 1
            buf = chunks[ci]
            need = cch - len(s)
            if wide:
                avail = (len(buf) - p) // 2; n = min(need, avail)
                s += buf[p:p+2*n].decode('utf-16-le', 'replace'); p += 2*n
            else:
                avail = len(buf) - p; n = min(need, avail)
                s += buf[p:p+n].decode('latin-1'); p += n
        skip = nrun*4 + extsz
        while skip:
            if p >= len(chunks[ci]): ci += 1; p = 0
            n = min(skip, len(chunks[ci]) - p); p += n; skip -= n
        return s, ci, p
    sheets_bof = []; names = []
    for k, (off, rt, body) in enumerate(recs):
        if rt == 0x00FC:
            chunks = [body[8:]]; j = k + 1
            while recs[j][1] == 0x003C: chunks.append(recs[j][2]); j += 1
            total = struct.unpack_from('<I', body, 4)[0]  # unique count
            ci = 0; p = 0
            for _ in range(total):
                try:
                    st, ci, p = read_ustr(chunks, ci, p); sst.append(st)
                except Exception:
                    break
        elif rt == 0x0085:
            pos = struct.unpack_from('<I', body)[0]
            vis = body[4]; typ = body[5]; cch = body[6]; fl = body[7]
            nm = body[8:8+cch*(2 if fl&1 else 1)].decode('utf-16-le' if fl&1 else 'latin-1')
            sheets_bof.append((pos, nm, vis, typ))
        elif rt == 0x0018:
            cch = body[3]; fl = body[14]
            raw = body[15:15+cch*(2 if fl&1 else 1)]
            nm = raw.decode('utf-16-le' if fl&1 else 'latin-1', 'replace')
            names.append(nm)
    out = []
    offidx = {off: n for n, (off, _, _) in enumerate(recs)}
    for pos, nm, vis, typ in sheets_bof:
        cells = {}; formulas = {}
        n = offidx.get(pos)
        if n is None: continue
        n += 1
        while n < len(recs) and recs[n][1] != 0x000A:
            _, rt, b = recs[n]
            if rt == 0x00FD:
                r, c, x, isst = struct.unpack_from('<HHHI', b); cells[(r, c)] = sst[isst] if isst < len(sst) else '?'
            elif rt == 0x0203:
                r, c, x = struct.unpack_from('<HHH', b); cells[(r, c)] = struct.unpack_from('<d', b, 6)[0]
            elif rt == 0x027E:
                r, c, x, rk = struct.unpack_from('<HHHI', b); cells[(r, c)] = rkval(rk)
            elif rt == 0x00BD:
                r, c = struct.unpack_from('<HH', b); k = 4
                while k + 6 <= len(b) - 2:
                    x, rk = struct.unpack_from('<HI', b, k); cells[(r, c)] = rkval(rk); c += 1; k += 6
            elif rt == 0x0006:
                r, c = struct.unpack_from('<HH', b)
                formulas[(r, c)] = b[20:].hex()
                if b[12:14] != b'\xff\xff':
                    cells[(r, c)] = struct.unpack_from('<d', b, 6)[0]
                else:
                    cells.setdefault((r, c), '=<formula>')
            n += 1
        out.append(dict(name=nm, visible=vis, type=typ, cells=cells, formulas=formulas))
    return out, names, sst


def rkval(rk):
    if rk & 2:
        v = rk >> 2
        if v & 0x20000000: v -= 0x40000000
        v = float(v)
    else:
        v = struct.unpack('<d', struct.pack('<Q', (rk & 0xFFFFFFFC) << 32))[0]
    return v / 100 if rk & 1 else v


def colname(c):
    s = ''; c += 1
    while c: c, r = divmod(c - 1, 26); s = chr(65 + r) + s
    return s


if __name__ == '__main__':
    fn, outdir = sys.argv[1], sys.argv[2]
    os.makedirs(outdir, exist_ok=True)
    ole = OLE(open(fn, 'rb').read())
    with open(os.path.join(outdir, 'streams.txt'), 'w') as f:
        for p, e in ole.paths.items():
            f.write(f"{e['size']:>10}  {p}\n")
    mods = vba_modules(ole)
    os.makedirs(os.path.join(outdir, 'vba'), exist_ok=True)
    for m, src in mods.items():
        open(os.path.join(outdir, 'vba', m + '.bas'), 'w').write(src)
    wbname = 'Workbook' if 'Workbook' in ole.paths else 'Book'
    sheets, names, sst = biff_dump(ole.read(wbname))
    with open(os.path.join(outdir, 'sheets.txt'), 'w') as f:
        f.write('Defined names: %s\n\n' % names)
        for s in sheets:
            f.write(f"=== Sheet '{s['name']}' visible={s['visible']} type={s['type']} cells={len(s['cells'])} formulas={len(s['formulas'])}\n")
            for (r, c) in sorted(s['cells'])[:400]:
                f.write(f"  {colname(c)}{r+1}: {s['cells'][(r, c)]!r}\n")
    print('streams:', len(ole.paths), 'modules:', list(mods), 'sheets:', [s['name'] for s in sheets])
