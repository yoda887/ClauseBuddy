ClauseBuddy Pane — надстройка Word для панели ClauseBuddy справа
=================================================================

ВЕРСИЯ 1.4 (01.12.2026)
  - Первый щелчок по панели, пока курсор в документе, больше не теряется: окно страницы
    (Internet Explorer_Server) перехватывает WM_MOUSEACTIVATE и не даёт Word "съесть" щелчок;
    клавиатура сразу переходит в панель (раньше набор текста уходил в документ).
  - Exec выполняет скрипт через document.parentWindow (работает и для страниц зоны "Интернет").
  - PageDocument при нескольких окнах Word возвращает страницу активного окна.
  Установка для текущего пользователя (без прав администратора, без RegAsm): обновление ClauseBuddy
  кладёт панель в <папка данных>\install\Pane_<версия> вместе с pane_user.reg; закройте Word и дважды
  щёлкните pane_user.reg. Регистрация - в HKEY_CURRENT_USER\Software\Classes (CLSID и ProgId панели)
  и HKCU\Software\Microsoft\Office\Word\Addins\ClauseBuddy.Pane (LoadBehavior=3). Папку не удалять.
  Прежний установщик install_admin.cmd (RegAsm, Program Files) больше не рассылается обновлением:
  антивирус Avast блокировал его запуск из AppData (IDP.HELU.PSOD12).

ВЕРСИЯ 1.3 (01.12.2026)
  - Команды страниц передаются через window.external.CbCommand (ObjectForScripting), а не только
    переходом на vba:. Нужно для страниц с пометкой зоны "Интернет" (saved from url), иначе кнопки
    в панели не срабатывали. Установка, реестр, сеть - без изменений.

ВЕРСИЯ 1.2 (29.11.2026)
  - Редактор пункта и окно вставки пункта тоже открываются в панели справа (отдельная панель
    для каждого; на время работы панель библиотеки скрывается и возвращается после закрытия).
  - Инструменты (поля договора, проверка, похожие пункты, подключение к базе) открываются в панели.
  - Новые методы для шаблона: OpenPage, ClosePage, PageDocument, PageVisible, ShowTool.
    Команды страниц редактора/вставки идут в макрос ClauseBuddyCore.ClauseBuddy.PanePageCommand.
  - Если Word занят другим макросом, вызов макроса повторяется по таймеру (до ~3 с), а не даёт ошибку.
  Ничего нового в установке, реестре, сети и файлах нет - изменился только код сборки.
  Переустановка: uninstall_admin.cmd (старая версия), затем install_admin.cmd.

ВЕРСИЯ 1.1 (29.11.2026)
  - Исправлено падение Word при запуске с этой надстройкой (версия 1.0): у методов IDTExtensibility2
    параметр custom объявлен как SAFEARRAY(VARIANT) (MarshalAs SafeArray), как в сборке Extensibility.
  - Макросы вызываются с полным именем проекта (ClauseBuddyCore.ClauseBuddy.*); страница панели
    загружается после завершения макроса, открывшего панель (Word не выполняет Application.Run, пока
    работает другой макрос).
  - Новые методы Exec / PageValue: шаблон отвечает странице в панели так же, как окнам.
  Переустановка: uninstall_admin.cmd (старая версия), затем install_admin.cmd.

ЧТО ЭТО
Небольшая COM-надстройка Word (.NET Framework 4, C#, около 570 строк). Она создаёт стандартную
панель задач Word (Custom Task Pane) справа от документа и показывает в ней HTML-страницу ClauseBuddy
(template.html, а с версии 1.2 также edit_temp.html и insert_temp.html) во встроенном элементе WebBrowser.
Вся логика остаётся в шаблоне ClauseBuddy_Core.dotm (VBA). Панель только:
  - вызывает макросы шаблона через Word Application.Run:
    ClauseBuddyCore.ClauseBuddy.PanePageUrl / PaneLibraryJson / PaneCommand / PanePageCommand;
  - даёт шаблону методы COMAddIns("ClauseBuddy.Pane").Object: RefreshAll, Exec (JavaScript на странице панели),
    PageValue (значение поля страницы).
Сетевых обращений нет. Файлов она не пишет (страница загружается из локального кэша, который ведёт шаблон).
Других процессов не запускает.

СОСТАВ ПАКЕТА
  ClauseBuddyPane.cs       исходный код (единственный файл)
  ClauseBuddyPane.dll      сборка из этого исходника (собрана Mono mcs, target .NET 4.x, без подписи)
                           SHA-256: af4cb185faa68d7ff61a59d6a3a61c26a841da8e08ed0fe5a555b7a6c8c06fd1
  install_admin.cmd        установка на компьютер для всех пользователей (от имени администратора)
  uninstall_admin.cmd      удаление
  install.cmd / uninstall.cmd   установка только для текущего пользователя (если разрешён запуск скриптов)

Если вы предпочитаете собрать сборку сами, удалите ClauseBuddyPane.dll из пакета. Тогда install_admin.cmd
соберёт её из ClauseBuddyPane.cs компилятором .NET Framework (csc.exe).
Сборку можно подписать сертификатом организации (signtool) до установки. Это нужно, если включена политика
Office «Требовать подпись надстроек приложений доверенным издателем».

УСТАНОВКА (install_admin.cmd, от имени администратора, Word закрыт)
  1. Копирует ClauseBuddyPane.dll (и .cs) в %ProgramFiles%\ClauseBuddy.
  2. Регистрирует COM-классы: RegAsm /codebase (64- и 32-битный) -> HKLM\Software\Classes:
       ClauseBuddy.Pane         {D08B3022-3BA9-48BC-9DCE-9D6EA74FC80F}  (класс надстройки)
       ClauseBuddy.PaneControl  {AAD10F05-4D2A-4331-A36D-14F61B89E10A}  (содержимое панели, UserControl)
  3. Подключает надстройку к Word для всех пользователей:
       HKLM\Software\Microsoft\Office\Word\Addins\ClauseBuddy.Pane  (обе ветви реестра)
         FriendlyName = "ClauseBuddy Pane", Description, LoadBehavior = 3
  4. Включает режим IE11 для элементов WebBrowser в Word:
       HKLM\SOFTWARE\Microsoft\Internet Explorer\Main\FeatureControl\FEATURE_BROWSER_EMULATION
         WINWORD.EXE = 11001 (обе ветви реестра)

УДАЛЕНИЕ
  uninstall_admin.cmd: RegAsm /unregister, удаление ключа Addins и папки %ProgramFiles%\ClauseBuddy.

ПРОВЕРКА ПОСЛЕ УСТАНОВКИ
  Word -> Файл -> Параметры -> Надстройки -> Управление: Надстройки COM -> «ClauseBuddy Pane» отмечена.
  В ClauseBuddy кнопки «Поиск» и «Просмотр папок» открывают панель справа.
  Без надстройки шаблон работает как раньше (обычные окна), так что откат безопасен.

ТРЕБОВАНИЯ
  Windows 10/11, .NET Framework 4.x (есть в Windows), Microsoft Word 2013 и новее (32 или 64 бита),
  шаблон ClauseBuddy_Core.dotm от 29.11.2026 и новее (со старым шаблоном 1.2 работает как 1.1).
