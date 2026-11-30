# ClauseBuddy для Word

Надстройка Word для работы с библиотекой пунктов договоров: поиск, просмотр папок,
вставка пунктов с полями и нумерацией, редактор, проверка договора, синхронизация
с облачной базой Firestore, боковая панель (COM-надстройка).

## Установка и обновления

- Готовые файлы — в [выпусках](https://github.com/yoda887/ClauseBuddy/releases).
- Первая установка: `ClauseBuddy_Core.dotm` в папку автозагрузки Word, страницы
  (`*.html`, `clause-parser.js`) в папку ClauseBuddy, панель — `install_admin.cmd`
  (права администратора, см. `README_IT.txt`).
- Начиная с версии 1.3.1 ClauseBuddy сам проверяет последний выпуск
  (`releases/latest/download/manifest.txt`) и предлагает обновиться; файлы сверяются по SHA-256.

## Состав

| Папка | Что |
|---|---|
| `vba/` | исходные тексты модулей VBA шаблона `ClauseBuddy_Core.dotm` |
| `html/` | страницы библиотеки, редактора и вставки (IE11) |
| `pane/` | исходник панели `ClauseBuddyPane.cs` и установщики |
| `tools/make_release.py` | сборка файлов выпуска и `manifest.txt` |

## manifest.txt

```
version=1.3.1
pane=1.2
notes=Что нового (\n - перенос строки)
file=имя|вид|размер|sha256     (вид: template / page / pane)
```

Ключи API, пароли и `clausebuddy-cloud.ini` в репозиторий не входят.
