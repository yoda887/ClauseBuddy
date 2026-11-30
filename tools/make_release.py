# Собирает файлы выпуска GitHub: файлы комплекта + manifest.txt (версия, панель, что нового, SHA-256)
import hashlib, os, shutil, sys
ver, pane, notes, out = sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4]
src = {
 'ClauseBuddy_Core.dotm': ('build/ClauseBuddy_Core.dotm', 'template'),
 'template.html': ('html/template.html', 'page'),
 'edit_temp.html': ('html/edit_temp.html', 'page'),
 'insert_temp.html': ('html/insert_temp.html', 'page'),
 'clause-parser.js': ('html/clause-parser.js', 'page'),
 'ClauseBuddyPane.dll': ('build/ClauseBuddyPane.dll', 'pane'),
 'ClauseBuddyPane.cs': ('pane/ClauseBuddyPane.cs', 'pane'),
 'install_admin.cmd': ('pane/install_admin.cmd', 'pane'),
 'uninstall_admin.cmd': ('pane/uninstall_admin.cmd', 'pane'),
 'README_IT.txt': ('pane/README_IT.txt', 'pane'),
}
if os.path.exists(out): shutil.rmtree(out)
os.makedirs(out)
lines = ['version=' + ver, 'pane=' + pane, 'notes=' + notes.replace('\n', '\\n')]
for name, (path, kind) in src.items():
    data = open(path, 'rb').read()
    open(os.path.join(out, name), 'wb').write(data)
    lines.append('file=%s|%s|%d|%s' % (name, kind, len(data), hashlib.sha256(data).hexdigest()))
open(os.path.join(out, 'manifest.txt'), 'w', encoding='utf-8', newline='\r\n').write('\n'.join(lines) + '\n')
print('\n'.join(lines))
