"""Rename a VBA project inside vbaProject.bin (dir PROJECTNAME record + PROJECT stream Name=).
usage: rename_project.py in.bin out.bin NewName
"""
import sys, struct, olefile
from oletools.olevba import decompress_stream
sys.path.insert(0, __import__('os').path.dirname(__file__))
import vbaedit as V

def main(src, dst, new):
    o = olefile.OleFileIO(src)
    d = bytes(decompress_stream(bytearray(o.openstream('VBA/dir').read())))
    cp = 1252
    for rid, raw, data in V.read_records(d):
        if rid == 0x03: cp = struct.unpack('<H', data)[0]; break
    out = bytearray(); old = None
    for rid, raw, data in V.read_records(d):
        if rid == 0x04 and old is None:
            old = data.decode('cp%d' % cp)
            nb = new.encode('cp%d' % cp)
            out += struct.pack('<HI', 0x04, len(nb)) + nb
        else:
            out += raw
    assert old, 'PROJECTNAME not found'
    root = V.Node('Root Entry', 5, clsid=bytes.fromhex(o.root.clsid.replace('-', '')) if o.root.clsid else b'\0' * 16)
    nodes = {(): root}
    def get_storage(p):
        if p in nodes: return nodes[p]
        parent = get_storage(p[:-1])
        n = V.Node(p[-1], 1, clsid=V._clsid(o.getclsid('/'.join(p))))
        parent.children.append(n); nodes[p] = n
        return n
    for p in o.listdir(streams=True, storages=True):
        t = tuple(p)
        if o.get_type('/'.join(t)) == olefile.STGTY_STORAGE:
            get_storage(t); continue
        data = o.openstream('/'.join(t)).read()
        if t == ('VBA', 'dir'):
            data = V.compress(bytes(out))
        elif t == ('PROJECT',):
            txt = data.decode('cp%d' % cp)
            txt = txt.replace('Name="%s"' % old, 'Name="%s"' % new)
            data = txt.encode('cp%d' % cp)
        get_storage(t[:-1]).children.append(V.Node(t[-1], 2, data))
    V.write_cfb(root, dst)
    print('renamed', old, '->', new)

if __name__ == '__main__':
    main(*sys.argv[1:])
