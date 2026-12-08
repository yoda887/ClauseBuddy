"""Build the loader template: build_loader.py core_vba.bin lrepl_dir skeleton_loader.dotm out.dotm"""
import sys, os, re, zipfile, subprocess, olefile
sys.path.insert(0, os.path.dirname(__file__)); import projprot
T = os.path.dirname(os.path.abspath(__file__))
core, lrepl, skel, out = sys.argv[1:5]
LOADER_ID = '{6AE8F883-8AC9-46D9-961D-1B465067CB94}'
def run(*a): subprocess.check_call([sys.executable] + list(a), stdout=subprocess.DEVNULL)
run(T + '/vbaedit.py', core, '/tmp/_l1.bin', 'keep', 'Loader,LoaderEvents', lrepl)
run(T + '/rename_project.py', '/tmp/_l1.bin', '/tmp/_l2.bin', 'ClauseBuddyLoader')
t = olefile.OleFileIO('/tmp/_l2.bin').openstream('PROJECT').read().decode('cp1251')
t = re.sub(r'^ID="\{[^}]+\}"', 'ID="%s"' % LOADER_ID, t, flags=re.M)
t = re.sub(r'^Package=[^\r\n]*\r\n', '', t, flags=re.M)
t, _ = projprot.fix(t)
assert 'Module=Loader' in t and 'Class=LoaderEvents' in t and 'Name="ClauseBuddyLoader"' in t, t
open('/tmp/_lp.txt', 'wb').write(t.encode('cp1251'))
run(T + '/set_project_stream.py', '/tmp/_l2.bin', '/tmp/_l3.bin', '/tmp/_lp.txt')
zin = zipfile.ZipFile(skel); zout = zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED)
UI = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
      '<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui" onLoad="ClauseBuddyLoaderRibbonLoad"><ribbon/></customUI>')
REL = '<Relationship Id="cbLoaderUI" Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" Target="customUI/customUI.xml"/>'
for it in zin.infolist():
    if it.filename == 'customUI/customUI.xml': continue
    data = zin.read(it.filename)
    if it.filename == 'word/vbaProject.bin': data = open('/tmp/_l3.bin', 'rb').read()
    elif it.filename == '_rels/.rels' and b'cbLoaderUI' not in data:
        data = data.replace(b'</Relationships>', REL.encode() + b'</Relationships>')
    zout.writestr(it, data)
zout.writestr('customUI/customUI.xml', UI.encode('utf-8'))
zout.close(); print(t)
