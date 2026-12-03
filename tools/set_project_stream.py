"""Replace the PROJECT stream of a vbaProject.bin. usage: set_project_stream.py in.bin out.bin project.txt(cp1251)"""
import sys, os, olefile
sys.path.insert(0, os.path.dirname(__file__))
import vbaedit as V
src, dst, txt = sys.argv[1:4]
o = olefile.OleFileIO(src)
root = V.Node('Root Entry', 5, clsid=bytes.fromhex(o.root.clsid.replace('-', '')) if o.root.clsid else b'\0'*16)
nodes = {(): root}
def get_storage(p):
    if p in nodes: return nodes[p]
    parent = get_storage(p[:-1])
    n = V.Node(p[-1], 1, clsid=V._clsid(o.getclsid('/'.join(p))))
    parent.children.append(n); nodes[p] = n; return n
for p in o.listdir(streams=True, storages=True):
    t = tuple(p)
    if o.get_type('/'.join(t)) == olefile.STGTY_STORAGE: get_storage(t); continue
    data = o.openstream('/'.join(t)).read()
    if t == ('PROJECT',): data = open(txt, 'rb').read()
    get_storage(t[:-1]).children.append(V.Node(t[-1], 2, data))
V.write_cfb(root, dst)
