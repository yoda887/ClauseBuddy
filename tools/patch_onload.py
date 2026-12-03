"""Add onLoad="ClauseBuddyRibbonLoad" to the core's customUI. usage: patch_onload.py in.dotm out.dotm"""
import sys, zipfile
src, dst = sys.argv[1:3]
zin = zipfile.ZipFile(src); items = [(it, zin.read(it.filename)) for it in zin.infolist()]; zin.close()
zout = zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED)
for it, data in items:
    if it.filename == 'customUI/customUI.xml' and b'onLoad=' not in data:
        old = b'<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui">'
        assert old in data
        data = data.replace(old, old[:-1] + b' onLoad="ClauseBuddyRibbonLoad">')
    zout.writestr(it, data)
zout.close()
