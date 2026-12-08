# Публикация версии: файлы в dist/vX.Y.Z/ и dist/manifest.txt (версия, панель, что нового, SHA-256).
# Запуск из корня репозитория: python tools/make_release.py 1.3.2 1.2 "Что нового"; затем commit и push.
import hashlib, os, shutil, sys
ver, pane, notes = sys.argv[1], sys.argv[2], sys.argv[3]
out = os.path.join('dist', 'v' + ver)          # файлы версии; dist/manifest.txt - последняя версия
LOADER = '2'   # версия загрузчика (build/ClauseBuddy_Loader.dotm); менять только при изменении загрузчика
# С 1.4.0: ClauseBuddy_Core.dotm - загрузчик (вид template: прежние версии ставят его вместо себя в STARTUP);
# ядро ClauseBuddy_Core_<версия>.dotm - вид page (прежние версии кладут его в папку данных, оттуда его
# забирает загрузчик; новые версии узнают ядро по имени и кладут в папку шаблонов пользователя).
src = {
 'ClauseBuddy_Core.dotm': ('build/ClauseBuddy_Loader.dotm', 'template'),
 'ClauseBuddy_Core_%s.dotm' % ver: ('build/ClauseBuddy_Core.dotm', 'page'),
 'template.html': ('html/template.html', 'page'),
 'edit_temp.html': ('html/edit_temp.html', 'page'),
 'insert_temp.html': ('html/insert_temp.html', 'page'),
 'clause-parser.js': ('html/clause-parser.js', 'page'),
 'ClauseBuddyPane.dll': ('build/ClauseBuddyPane.dll', 'pane'),
 'ClauseBuddyPane.cs': ('pane/ClauseBuddyPane.cs', 'pane'),
 'README_IT.txt': ('pane/README_IT.txt', 'pane'),
}
if os.path.exists(out): shutil.rmtree(out)
os.makedirs(out)
lines = ['version=' + ver, 'pane=' + pane, 'loader=' + LOADER, 'notes=' + notes.replace('\n', '\\n')]
for name, (path, kind) in src.items():
    data = open(path, 'rb').read()
    open(os.path.join(out, name), 'wb').write(data)
    lines.append('file=%s|%s|%d|%s' % (name, kind, len(data), hashlib.sha256(data).hexdigest()))
for m in (os.path.join(out, 'manifest.txt'), os.path.join('dist', 'manifest.txt')):
    open(m, 'w', encoding='utf-8', newline='\r\n').write('\n'.join(lines) + '\n')
print('\n'.join(lines))
