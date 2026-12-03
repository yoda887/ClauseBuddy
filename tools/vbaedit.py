import os
"""Remove VBA modules from a vbaProject.bin and write a new, spec-valid CFB file.
usage: vbaedit.py in.bin out.bin keep|drop name1,name2,...
"""
import sys, struct, olefile
from oletools.olevba import decompress_stream

# ---------------- MS-OVBA compression ----------------
def compress(data: bytes) -> bytes:
    out = bytearray(b'\x01')
    pos = 0
    n = len(data)
    while pos < n:
        chunk_start = pos
        chunk_end = min(pos + 4096, n)
        body = bytearray()
        while pos < chunk_end:
            flag_idx = len(body); body.append(0); flags = 0
            for bit in range(8):
                if pos >= chunk_end: break
                diff = pos - chunk_start
                bitcount = 4
                while (1 << bitcount) < diff: bitcount += 1
                maxlen = (0xFFFF >> bitcount) + 3
                best_len = 0; best_off = 0
                if diff > 0:
                    lim = min(maxlen, chunk_end - pos)
                    first = data[pos]
                    c = pos - 1
                    while c >= chunk_start:
                        if data[c] == first:
                            l = 1
                            while l < lim and data[c + l] == data[pos + l]: l += 1
                            if l > best_len:
                                best_len = l; best_off = pos - c
                                if l == lim: break
                        c -= 1
                if best_len >= 3:
                    token = ((best_off - 1) << (16 - bitcount)) | (best_len - 3)
                    body += struct.pack('<H', token)
                    flags |= 1 << bit
                    pos += best_len
                else:
                    body.append(data[pos]); pos += 1
            body[flag_idx] = flags
        if len(body) > 4096 and chunk_end - chunk_start == 4096:
            out += struct.pack('<H', 0x3000 | (4096 - 1 + 2 - 2) | 0)  # uncompressed: size 4096+2-3=4095
            out[-2:] = struct.pack('<H', 0x3000 | 4095)
            out += data[chunk_start:chunk_end]
        else:
            out += struct.pack('<H', 0xB000 | (len(body) + 2 - 3))
            out += body
    return bytes(out)

# ---------------- dir stream ----------------
def read_records(d):
    recs = []; i = 0
    while i < len(d):
        rid, size = struct.unpack_from('<HI', d, i)
        hdr = d[i:i + 6]
        if rid == 9: size = 6
        recs.append((rid, bytes(d[i:i + 6 + size]), bytes(d[i + 6:i + 6 + size])))
        i += 6 + size
    return recs

def new_module_group(template, name, cp):
    out = bytearray()
    for r, rr, dd in template:
        if r == 0x19: dd = name.encode(cp)
        elif r == 0x47: dd = name.encode('utf-16le')
        elif r == 0x1A: dd = name.encode(cp)
        elif r == 0x32: dd = name.encode('utf-16le')
        elif r in (0x1C, 0x48): dd = b''
        elif r == 0x31: dd = struct.pack('<I', 0)
        elif r == 0x2C: dd = struct.pack('<H', 0xFFFF)
        else:
            out += rr; continue
        out += struct.pack('<HI', r, len(dd)) + dd
    return bytes(out)

def drop_refs(recs, patterns):
    """Убрать ссылки (References), в данных которых встречается одна из подстрок patterns."""
    out = []; group = []; in_ctl = False; dropped = []
    def flush():
        if not group: return
        blob = b''.join(r[1] for r in group)
        txt = blob.decode('latin1') + blob.decode('utf-16le', 'ignore')
        if any(pt.lower() in txt.lower() for pt in patterns):
            nm = [r[2] for r in group if r[0] == 0x16]
            dropped.append(nm[0].decode('latin1') if nm else '?')
        else:
            out.extend(group)
    refs_done = False
    for rec in recs:
        rid = rec[0]
        if refs_done:
            out.append(rec); continue
        if rid == 0x0F:
            flush(); group = []; refs_done = True; out.append(rec); continue
        if rid == 0x16 and not in_ctl:
            flush(); group = [rec]; continue
        if group:
            group.append(rec)
            if rid == 0x2F: in_ctl = True
            if rid == 0x30: in_ctl = False
        else:
            out.append(rec)
    if dropped: print('refs dropped:', ', '.join(dropped))
    return out

def edit_dir(d, cp, should_drop, replaced=(), added=(), classes=(), class_tpl=None):
    recs = read_records(d)
    if os.environ.get('DROP_REFS'):
        recs = drop_refs(recs, os.environ['DROP_REFS'].split('|'))
    out = bytearray(); dropped = []; kept = []
    i = 0; count_pos = None; std_template = None; cls_template = None
    while i < len(recs):
        rid, raw, data = recs[i]
        if rid == 0x19:
            j = i
            while recs[j][0] != 0x2B: j += 1
            group = recs[i:j + 1]
            name = data.decode(cp)
            info = {'name': name}
            for r, _, dd in group:
                if r == 0x47: info['uname'] = dd.decode('utf-16le')
                if r == 0x1A: info['stream'] = dd.decode(cp)
                if r == 0x21: info['type'] = 'std'
                if r == 0x22: info['type'] = 'other'
            if info.get('type') == 'std' and std_template is None: std_template = group
            if class_tpl and info.get('uname', name) == class_tpl: cls_template = group
            if should_drop(info.get('uname', name)):
                dropped.append(info)
            else:
                kept.append(info)
                for r, rr, _ in group:
                    if r == 0x31 and info.get('uname', name) in replaced:
                        rr = struct.pack('<HII', 0x31, 4, 0)
                    out += rr
            i = j + 1
            continue
        if rid == 0x0F:
            count_pos = len(out)
        if rid == 0x10:
            for nm in added:
                isc = nm in classes
                out += new_module_group(cls_template if isc else std_template, nm, cp)
                kept.append({'name': nm, 'uname': nm, 'stream': nm, 'type': 'other' if isc else 'std', 'new': True})
        out += raw
        i += 1
    struct.pack_into('<H', out, count_pos + 6, len(kept))
    return bytes(out), kept, dropped

# ---------------- PROJECT / PROJECTwm ----------------
def edit_project(raw, cp, names, added=(), classes=()):
    lines = raw.decode(cp).split('\r\n')
    res = []
    last_mod = None
    for idx, ln in enumerate(lines):
        if ln.startswith('Module=') or ln.startswith('Document=') or ln.startswith('Class=') or ln.startswith('BaseClass='): last_mod = idx
    for idx, ln in enumerate(lines):
        key, sep, val = ln.partition('=')
        if sep:
            if key in ('Module', 'Class', 'BaseClass') and val in names: continue
            if key == 'Document' and val.split('/')[0] in names: continue
            if key in names: continue  # [Workspace] entries
        res.append(ln)
    if added:
        pos = max([i for i, l in enumerate(res) if l.split('=')[0] in ('Module', 'Document', 'Class', 'BaseClass')] or [0])
        for k, nm in enumerate(added): res.insert(pos + 1 + k, ('Class=' if nm in classes else 'Module=') + nm)
        ws = res.index('[Workspace]') if '[Workspace]' in res else -1
        if ws >= 0:
            for k, nm in enumerate(added): res.insert(ws + 2 + k, nm + '=0, 0, 0, 0, C')
    return '\r\n'.join(res).encode(cp)

def edit_projectwm(raw, cp, names, added=()):
    out = bytearray(); i = 0
    while i < len(raw):
        if raw[i:i + 2] == b'\x00\x00' and i + 2 == len(raw): break
        j = raw.index(b'\x00', i); mb = raw[i:j]; i = j + 1
        k = i
        while raw[k:k + 2] != b'\x00\x00': k += 2
        uni = raw[i:k]; i = k + 2
        if uni.decode('utf-16le') in names: continue
        out += mb + b'\x00' + uni + b'\x00\x00'
    for nm in added:
        out += nm.encode(cp) + b'\x00' + nm.encode('utf-16le') + b'\x00\x00'
    out += b'\x00\x00'
    return bytes(out)

# ---------------- CFB writer ----------------
ENDOFCHAIN, FREESECT, FATSECT, NOSTREAM = 0xFFFFFFFE, 0xFFFFFFFF, 0xFFFFFFFD, 0xFFFFFFFF

class Node:
    def __init__(s, name, kind, data=b'', clsid=b'\0' * 16):
        s.name, s.kind, s.data, s.clsid, s.children = name, kind, data, clsid, []

def cfb_key(n):
    return (len(n), n.upper())

def write_cfb(root, path):
    entries = []
    def collect(node):
        node.idx = len(entries); entries.append(node)
        for c in node.children: collect(c)
    collect(root)
    for e in entries:
        e.left = e.right = e.child = NOSTREAM; e.color = 1
    def build(nodes, depth, info):
        if not nodes: return NOSTREAM
        m = len(nodes) // 2
        n = nodes[m]; n.depth = depth; info.append(n)
        n.left = build(nodes[:m], depth + 1, info)
        n.right = build(nodes[m + 1:], depth + 1, info)
        return n.idx
    for e in entries:
        if e.children:
            s = sorted(e.children, key=lambda c: cfb_key(c.name))
            info = []
            e.child = build(s, 0, info)
            h = max(x.depth for x in info)
            perfect = len(info) == 2 ** (h + 1) - 1
            for x in info:
                x.color = 0 if (x.depth == h and not perfect and h > 0) else 1
    # mini stream
    mini = bytearray(); minifat = []
    big = []  # (entry, data)
    for e in entries:
        if e.kind != 2: continue
        if len(e.data) < 4096:
            if len(e.data) == 0:
                e.start = ENDOFCHAIN; continue
            nsec = (len(e.data) + 63) // 64
            e.start = len(mini) // 64
            for k in range(nsec):
                minifat.append(e.start + k + 1 if k < nsec - 1 else ENDOFCHAIN)
            mini += e.data + b'\0' * (nsec * 64 - len(e.data))
        else:
            big.append(e)
    sectors = []  # list of bytes (512 each), FAT entries
    fat = []
    def alloc(data):
        if not data: return ENDOFCHAIN
        nsec = (len(data) + 511) // 512
        start = len(sectors)
        for k in range(nsec):
            sectors.append(data[k * 512:(k + 1) * 512].ljust(512, b'\0'))
            fat.append(start + k + 1 if k < nsec - 1 else ENDOFCHAIN)
        return start
    for e in big: e.start = alloc(e.data)
    root.data = bytes(mini); root.start = alloc(root.data) if mini else ENDOFCHAIN
    mf = b''.join(struct.pack('<I', x) for x in minifat)
    if minifat:
        mf += struct.pack('<I', FREESECT) * ((-len(minifat)) % 128)
    minifat_start = alloc(mf) if minifat else ENDOFCHAIN
    nminifat = (len(mf) + 511) // 512
    # directory
    d = bytearray()
    for e in entries:
        nm = e.name.encode('utf-16le')
        assert len(nm) <= 62
        size = len(e.data) if e.kind in (2, 5) else 0
        start = e.start if e.kind in (2, 5) else 0
        if e.kind == 5 and not mini: start, size = ENDOFCHAIN, 0
        d += nm.ljust(64, b'\0') + struct.pack('<HBBIII', len(nm) + 2, e.kind, e.color, e.left, e.right, e.child)
        d += e.clsid + struct.pack('<I', 0) + b'\0' * 16 + struct.pack('<IQ', start, size)
    while len(d) % 512: d += (b'\0' * 64).ljust(64, b'\0') + struct.pack('<HBBIII', 0, 0, 0, NOSTREAM, NOSTREAM, NOSTREAM) + b'\0' * 16 + struct.pack('<I', 0) + b'\0' * 16 + struct.pack('<IQ', 0, 0)
    dir_start = alloc(bytes(d))
    # FAT sectors
    nfat = 0
    while True:
        total = len(sectors) + nfat
        need = (total + 127) // 128
        if need == nfat: break
        nfat = need
    assert nfat <= 109, 'DIFAT not implemented'
    fat_start = len(sectors)
    for k in range(nfat): fat.append(FATSECT)
    fat += [FREESECT] * (nfat * 128 - len(fat))
    fatbytes = b''.join(struct.pack('<I', x) for x in fat)
    for k in range(nfat): sectors.append(fatbytes[k * 512:(k + 1) * 512])
    hdr = bytearray(b'\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1' + b'\0' * 16)
    hdr += struct.pack('<HHHHH', 0x3E, 3, 0xFFFE, 9, 6) + b'\0' * 6
    hdr += struct.pack('<IIIIIIIII', 0, nfat, dir_start, 0, 4096, minifat_start, nminifat, ENDOFCHAIN, 0)
    difat = [fat_start + k for k in range(nfat)] + [FREESECT] * (109 - nfat)
    hdr += b''.join(struct.pack('<I', x) for x in difat)
    assert len(hdr) == 512
    with open(path, 'wb') as f:
        f.write(hdr)
        for s in sectors: f.write(s)

# ---------------- main ----------------
def main(src, dst, mode, names, repl_dir=None):
    import os
    repl = {}
    if repl_dir:
        for fn in os.listdir(repl_dir):
            if fn.endswith('.vba'):
                repl[fn[:-4]] = open(os.path.join(repl_dir, fn), 'rb').read()
    names = set(names.split(','))
    o = olefile.OleFileIO(src)
    d = decompress_stream(bytearray(o.openstream('VBA/dir').read()))
    cp = 1252
    for rid, raw, data in read_records(d):
        if rid == 0x03: cp = struct.unpack('<H', data)[0]; break
    cps = 'cp%d' % cp
    always = {'ThisDocument'}
    if mode == 'keep':
        drop = lambda n: n not in names and n not in always
    else:
        drop = lambda n: n in names
    # модули из repl, которых нет в проекте, добавляются как стандартные
    existing = set()
    for rid, raw, data in read_records(d):
        if rid == 0x47: existing.add(data.decode('utf-16le'))
    added = sorted(set(repl) - existing)
    classes = {n for n in added if b'Attribute VB_Creatable' in repl[n]}
    class_tpl = os.environ.get('CLASS_TEMPLATE', 'ClauseModel')
    newdir, kept, dropped = edit_dir(d, cps, drop, set(repl), added, classes, class_tpl)
    stream_to_mod = {x['stream']: x.get('uname', x['name']) for x in kept}
    missing = set(repl) - set(stream_to_mod.values())
    assert not missing, 'not in project: %s' % missing
    dnames = {x.get('uname', x['name']) for x in dropped}
    dstreams = {x['stream'] for x in dropped}
    # read tree
    root = Node('Root Entry', 5, clsid=bytes.fromhex(o.root.clsid.replace('-', '')) if o.root.clsid else b'\0' * 16)
    nodes = {(): root}
    def get_storage(p):
        if p in nodes: return nodes[p]
        parent = get_storage(p[:-1])
        cl = o.getclsid('/'.join(p))
        n = Node(p[-1], 1, clsid=_clsid(cl))
        parent.children.append(n); nodes[p] = n
        return n
    for p in o.listdir(streams=True, storages=True):
        t = tuple(p)
        if t[0] in dstreams and len(t) >= 1 and o.get_type(t[0]) == olefile.STGTY_STORAGE: continue
        if t[0] == 'VBA' and len(t) == 2 and (t[1] in dstreams or t[1].startswith('__SRP_')): continue
        if o.get_type('/'.join(t)) == olefile.STGTY_STORAGE:
            get_storage(t); continue
        data = o.openstream('/'.join(t)).read()
        if t == ('VBA', 'dir'): data = compress(newdir)
        elif t == ('VBA', '_VBA_PROJECT'): data = b'\xCC\x61\xFF\xFF\x00\x00\x00'
        elif t == ('PROJECT',): data = edit_project(data, cps, dnames, added, classes)
        elif t == ('PROJECTwm',): data = edit_projectwm(data, cps, dnames, added)
        elif len(t) == 2 and t[0] == 'VBA' and stream_to_mod.get(t[1]) in repl:
            data = compress(repl[stream_to_mod[t[1]]])
        parent = get_storage(t[:-1])
        parent.children.append(Node(t[-1], 2, data))
    for nm in added:
        get_storage(('VBA',)).children.append(Node(nm, 2, compress(repl[nm])))
    if added: print('added:', ', '.join(added))
    write_cfb(root, dst)
    print('kept:', ', '.join(x.get('uname', x['name']) for x in kept))
    print('dropped (%d):' % len(dropped), ', '.join(sorted(dnames)))

def _clsid(s):
    if not s: return b'\0' * 16
    import uuid
    return uuid.UUID(s).bytes_le

if __name__ == '__main__':
    main(*sys.argv[1:])
