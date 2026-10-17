#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Minimal OLE2 (CFB) + Word 97-2003 (.doc/.wps) plain-text extractor. Offline, read-only."""
import struct, sys


def read_ole(path):
    d = open(path, 'rb').read()
    assert d[:8] == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1', 'not OLE2'
    ssz = 1 << struct.unpack_from('<H', d, 0x1E)[0]
    mssz = 1 << struct.unpack_from('<H', d, 0x20)[0]
    nfat = struct.unpack_from('<I', d, 0x2C)[0]
    dirstart = struct.unpack_from('<I', d, 0x30)[0]
    minicut = struct.unpack_from('<I', d, 0x38)[0]
    mfstart = struct.unpack_from('<I', d, 0x3C)[0]
    nmf = struct.unpack_from('<I', d, 0x40)[0]
    difstart = struct.unpack_from('<I', d, 0x44)[0]
    ndif = struct.unpack_from('<I', d, 0x48)[0]

    def sec(i):
        return d[512 + i * ssz: 512 + (i + 1) * ssz]

    # DIFAT
    difat = list(struct.unpack_from('<109I', d, 0x4C))
    nxt = difstart
    for _ in range(ndif):
        if nxt >= 0xFFFFFFFA:
            break
        s = sec(nxt)
        vals = struct.unpack_from('<%dI' % (ssz // 4), s, 0)
        difat.extend(vals[:-1])
        nxt = vals[-1]
    difat = [x for x in difat[:nfat] if x < 0xFFFFFFFA]

    fat = []
    for fs in difat:
        s = sec(fs)
        fat.extend(struct.unpack_from('<%dI' % (ssz // 4), s, 0))

    def chain(start):
        out, c, guard = [], start, 0
        while c < 0xFFFFFFFA and guard < 10 ** 7:
            out.append(c)
            c = fat[c]
            guard += 1
        return out

    def read_chain(start, size=None):
        b = b''.join(sec(i) for i in chain(start))
        return b[:size] if size else b

    # directory
    dirdata = read_chain(dirstart)
    entries = {}
    root = None
    for off in range(0, len(dirdata), 128):
        e = dirdata[off:off + 128]
        if len(e) < 128:
            break
        nlen = struct.unpack_from('<H', e, 0x40)[0]
        if nlen < 2:
            continue
        name = e[:nlen - 2].decode('utf-16-le', 'ignore')
        typ = e[0x42]
        start = struct.unpack_from('<I', e, 0x74)[0]
        size = struct.unpack_from('<Q', e, 0x78)[0]
        if typ == 5:
            root = (start, size)
        entries[name] = (start, size, typ)

    # mini stream
    ministream = read_chain(root[0]) if root and root[0] < 0xFFFFFFFA else b''
    mfat = []
    if nmf and mfstart < 0xFFFFFFFA:
        mb = read_chain(mfstart)
        mfat = list(struct.unpack_from('<%dI' % (len(mb) // 4), mb, 0))

    def read_stream(name):
        if name not in entries:
            return None
        start, size, typ = entries[name]
        if size < 4096 and name != 'Root Entry':
            out, c, guard = b'', start, 0
            while c < 0xFFFFFFFA and guard < 10 ** 7:
                out += ministream[c * mssz:(c + 1) * mssz]
                c = mfat[c]
                guard += 1
            return out[:size]
        return read_chain(start, size)

    return entries, read_stream


def extract_text(path):
    entries, rs = read_ole(path)
    wd = rs('WordDocument')
    if wd is None:
        return None, entries
    flags = struct.unpack_from('<H', wd, 0x0A)[0]
    tbl_name = '1Table' if (flags >> 9) & 1 else '0Table'
    tbl = rs(tbl_name) or rs('0Table') or rs('1Table')
    fcClx, lcbClx = struct.unpack_from('<II', wd, 0x01A2)
    clx = tbl[fcClx:fcClx + lcbClx]
    # locate Pcdt (0x02)
    i = 0
    plc = None
    while i < len(clx):
        t = clx[i]
        if t == 1:
            cb = struct.unpack_from('<H', clx, i + 1)[0]
            i += 3 + cb
        elif t == 2:
            lcb = struct.unpack_from('<I', clx, i + 1)[0]
            plc = clx[i + 5: i + 5 + lcb]
            break
        else:
            i += 1
    if plc is None:
        return None, entries
    n = (len(plc) - 4) // 12
    cps = list(struct.unpack_from('<%dI' % (n + 1), plc, 0))
    parts = []
    for k in range(n):
        pcd = plc[4 * (n + 1) + 8 * k: 4 * (n + 1) + 8 * k + 8]
        fc = struct.unpack_from('<I', pcd, 2)[0]
        nch = cps[k + 1] - cps[k]
        if fc & 0x40000000:
            real = (fc & ~0x40000000) // 2
            raw = wd[real: real + nch]
            parts.append(raw.decode('cp1252', 'replace'))
        else:
            raw = wd[fc: fc + nch * 2]
            parts.append(raw.decode('utf-16-le', 'replace'))
    return ''.join(parts), entries


if __name__ == '__main__':
    p = sys.argv[1]
    txt, entries = extract_text(p)
    out = sys.argv[2] if len(sys.argv) > 2 else None
    print('STREAMS:', sorted(entries.keys()))
    if txt is None:
        print('NO TEXT')
    else:
        # normalise Word control chars
        t = txt.replace('\r', '\n').replace('\x07', '\t|')
        t = t.replace('\x0b', '\n').replace('\x0c', '\n').replace('\x1e', '-')
        t = t.replace('\x13', '').replace('\x14', '').replace('\x15', '')
        t = t.replace('\x01', '[IMG]').replace('\x08', '').replace('\x02', '')
        if out:
            open(out, 'w', encoding='utf-8').write(t)
            print('WROTE', out, len(t))
        else:
            print(t)
