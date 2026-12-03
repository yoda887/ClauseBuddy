' Module: Utils
' Общие функции ClauseBuddy: настройки, доступ к базе, экранирование, формат текста пунктов.
Option Explicit

Private cacheChecked As Object      ' Scripting.Dictionary: файл -> Timer последней проверки копии
Private insertFormCache As Object    ' окно вставки, которое переиспользуется
Public PaneEditor As Object          ' редактор, открытый в панели справа (ClauseBuddy Pane 1.2+)
Private menuInstalled As Boolean     ' пункт контекстного меню уже поставлен в этом сеансе Word
Private tickScheduled As Boolean     ' фоновая проверка (Application.OnTime) запланирована
Private nextTickAt As Date           ' на когда запланирована
Private tickCount As Long
Private pAppEvents As Object
Private lastAreaTop As Single, lastAreaBottom As Single, lastAreaRight As Single
' Поля документа: результат последнего сбора (CollectFieldSpans)
Private fsN As Long
Private fsKind() As String, fsKey() As String, fsText() As String, fsName() As String
Private fsStart() As Long, fsEnd() As Long

' --- WinAPI: положение окна документа Word (для пристыковки окон ClauseBuddy) ---
Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type
#If VBA7 Then
Private Declare PtrSafe Function FindWindowEx Lib "user32" Alias "FindWindowExA" (ByVal hWndParent As LongPtr, ByVal hWndChildAfter As LongPtr, ByVal lpszClass As String, ByVal lpszWindow As String) As LongPtr
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, lpRect As RECT) As Long
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long
Private Declare PtrSafe Function DwmGetWindowAttribute Lib "dwmapi" (ByVal hwnd As LongPtr, ByVal dwAttribute As Long, pvAttribute As RECT, ByVal cbAttribute As Long) As Long
Private Declare PtrSafe Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hwnd As LongPtr, ByVal dwAttribute As Long, pvAttribute As Long, ByVal cbAttribute As Long) As Long
Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
#Else
Private Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" (ByVal hWndParent As Long, ByVal hWndChildAfter As Long, ByVal lpszClass As String, ByVal lpszWindow As String) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long
Private Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hdc As Long) As Long
Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hdc As Long, ByVal nIndex As Long) As Long
Private Declare Function DwmGetWindowAttribute Lib "dwmapi" (ByVal hwnd As Long, ByVal dwAttribute As Long, pvAttribute As RECT, ByVal cbAttribute As Long) As Long
Private Declare Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hwnd As Long, ByVal dwAttribute As Long, pvAttribute As Long, ByVal cbAttribute As Long) As Long
Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
#End If

' Папка по умолчанию. Реальный путь хранится в реестре (меню: макрос ClauseBuddySettings).
Private Const DEFAULT_DATA_FOLDER As String = "C:\ClauseBuddy"
Private Const REG_APP As String = "ClauseBuddy"
Private Const REG_SECTION As String = "Settings"
Private Const REG_KEY_FOLDER As String = "DataFolder"

Public Const DB_FILE_NAME As String = "clauses.xml"
Public Const TEMPLATE_BROWSE As String = "template.html"
Public Const TEMPLATE_EDIT As String = "edit_temp.html"
Public Const TEMPLATE_INSERT As String = "insert_temp.html"
Public Const PARSER_FILE As String = "clause-parser.js"
Public Const PANE_WIDTH As Long = 460          ' ширина панели справа (пикселей)
Private Const TICK_MACRO As String = "ClauseBuddyCore.Utils.BackgroundTick"   ' фоновая проверка (OnTime)

' Блокировка файла базы на время записи
Private Const LOCK_WAIT_SEC As Single = 5
Private Const LOCK_STALE_SEC As Long = 180
Private pHasLock As Boolean

' Единственный экземпляр репозитория на сеанс Word
Private pRepo As XmlRepository

' ==========================================
' НАСТРОЙКИ И ПУТИ
' ==========================================
Public Function DataFolder() As String
    Dim f As String
    f = GetSetting(REG_APP, REG_SECTION, REG_KEY_FOLDER, DEFAULT_DATA_FOLDER)
    If Right$(f, 1) = "\" Then f = Left$(f, Len(f) - 1)
    DataFolder = f
End Function

' Файл базы: clauses.xml в общей папке или локальная копия облачной базы (CloudSync)
Public Function DbFilePath() As String
    If CloudSync.IsCloud() Then
        DbFilePath = CloudSync.MirrorPath()
    Else
        DbFilePath = DataFolder() & "\" & DB_FILE_NAME
    End If
End Function

Public Function TemplatePath(ByVal fileName As String) As String
    TemplatePath = DataFolder() & "\" & fileName
End Function

' Шаблон для окна: локальная копия в %LOCALAPPDATA%\ClauseBuddy\cache (быстрее, чем читать из сети).
' Копия обновляется, если файл в сетевой папке изменился (проверка не чаще раза в минуту на файл).
' При любой ошибке - путь в сетевой папке, как раньше.
Public Function PageUrl(ByVal fileName As String) As String
    Dim cacheDir As String
    On Error GoTo UseNetwork
    cacheDir = LocalCacheFolder()
    If cacheDir = "" Then GoTo UseNetwork
    If Not SyncCachedFile(fileName, cacheDir) Then GoTo UseNetwork
    SyncCachedFile PARSER_FILE, cacheDir
    PageUrl = cacheDir & "\" & fileName
    Exit Function
UseNetwork:
    PageUrl = TemplatePath(fileName)
End Function

' Страницы заменены (обновление): при следующем открытии сверить копии в кэше заново
Public Sub ResetPageCache()
    Set cacheChecked = Nothing
End Sub

Private Function LocalCacheFolder() As String
    Dim fso As Object, base As String
    On Error GoTo Fail
    base = Environ$("LOCALAPPDATA")
    If base = "" Then base = Environ$("TEMP")
    If base = "" Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(base & "\ClauseBuddy") Then fso.CreateFolder base & "\ClauseBuddy"
    If Not fso.FolderExists(base & "\ClauseBuddy\cache") Then fso.CreateFolder base & "\ClauseBuddy\cache"
    LocalCacheFolder = base & "\ClauseBuddy\cache"
    Exit Function
Fail:
    LocalCacheFolder = ""
End Function

' True - локальная копия актуальна (или только что обновлена)
Private Function SyncCachedFile(ByVal fileName As String, ByVal cacheDir As String) As Boolean
    Dim src As String, dst As String, key As String
    Dim fso As Object
    On Error GoTo Fail
    src = TemplatePath(fileName)
    dst = cacheDir & "\" & fileName
    key = LCase$(fileName)
    If cacheChecked Is Nothing Then Set cacheChecked = CreateObject("Scripting.Dictionary")
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(dst) And cacheChecked.Exists(key) Then
        If Abs(Timer - cacheChecked(key)) < 60 Then SyncCachedFile = True: Exit Function
    End If
    If Not fso.FileExists(src) Then
        SyncCachedFile = fso.FileExists(dst)      ' сеть недоступна - работаем с последней копией
        Exit Function
    End If
    If fso.FileExists(dst) Then
        If FileDateTime(src) = FileDateTime(dst) And FileLen(src) = FileLen(dst) Then
            cacheChecked(key) = Timer
            SyncCachedFile = True
            Exit Function
        End If
    End If
    fso.CopyFile src, dst, True       ' CopyFile сохраняет дату изменения
    cacheChecked(key) = Timer
    SyncCachedFile = True
    Exit Function
Fail:
    SyncCachedFile = False
End Function

' Выбор папки ClauseBuddy (где лежат clauses.xml и HTML-шаблоны)
Public Function ChooseDataFolder() As Boolean
    Dim dlg As Object
    Dim folder As String
    Dim fso As Object

    Set dlg = Application.FileDialog(4) ' msoFileDialogFolderPicker
    dlg.Title = "Папка ClauseBuddy (clauses.xml и HTML-шаблоны)"
    dlg.InitialFileName = DataFolder() & "\"
    If dlg.Show <> -1 Then Exit Function

    folder = dlg.SelectedItems(1)
    If Right$(folder, 1) = "\" Then folder = Left$(folder, Len(folder) - 1)

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(folder & "\" & DB_FILE_NAME) Then
        If MsgBox("В папке нет файла " & DB_FILE_NAME & ":" & vbCrLf & folder & vbCrLf & vbCrLf & _
                  "Всё равно использовать эту папку?", vbYesNo + vbExclamation, "ClauseBuddy") <> vbYes Then Exit Function
    End If

    SaveSetting REG_APP, REG_SECTION, REG_KEY_FOLDER, folder
    ReloadRepository
    ChooseDataFolder = True
End Function

' ==========================================
' РЕПОЗИТОРИЙ (SINGLETON)
' ==========================================
Public Function GetRepository() As XmlRepository
    If pRepo Is Nothing Then Set pRepo = New XmlRepository
    Set GetRepository = pRepo
End Function

' Принудительно перечитать базу с диска
Public Sub ReloadRepository()
    Set pRepo = New XmlRepository
End Sub

' Проверка доступности базы перед открытием форм
Public Function ValidateDatabase() As Boolean
    Dim fso As Object

    ' Пункт "Добавить в ClauseBuddy" в контекстном меню - при первом открытии любого окна
    ' (на случай, если AutoExec не сработал из-за способа подключения шаблона)
    If Not menuInstalled Then InstallContextMenu

    Set fso = CreateObject("Scripting.FileSystemObject")

    ' Облачная база: локальная копия есть всегда (до первой синхронизации - пустая)
    If CloudSync.IsCloud() Then
        CloudSync.EnsureMirror
        StartBackgroundTick
    End If

    If Not fso.FileExists(DbFilePath()) Then
        If MsgBox("Файл базы ClauseBuddy не найден:" & vbCrLf & DbFilePath() & vbCrLf & vbCrLf & _
                  "Указать папку ClauseBuddy?", vbYesNo + vbExclamation, "ClauseBuddy") <> vbYes Then Exit Function
        If Not ChooseDataFolder() Then Exit Function
        If Not fso.FileExists(DbFilePath()) Then Exit Function
    End If

    If Not GetRepository().IsReady() Then ReloadRepository
    If GetRepository().IsReady() Then
        ValidateDatabase = True
    Else
        MsgBox "База данных не загружена:" & vbCrLf & DbFilePath() & vbCrLf & vbCrLf & _
               GetRepository().LoadError, vbCritical, "ClauseBuddy"
    End If
End Function

' Обновить открытые окна просмотра и поиска после изменения базы
Public Sub NotifyDataChanged()
    Dim i As Long
    Dim frm As Object
    Dim js As String
    Dim pane As Object
    On Error Resume Next
    ' Панели справа (надстройка ClauseBuddy Pane)
    Set pane = PaneApi()
    If Not pane Is Nothing Then pane.RefreshAll GetRepository().GetLibraryJson()
    For i = VBA.UserForms.Count - 1 To 0 Step -1
        Set frm = VBA.UserForms(i)
        Select Case TypeName(frm)
            Case "ContractForm_BrowseFolder", "ContractForm_SearchByKeyword"
                If js = "" Then js = EscapeJsString(GetRepository().GetLibraryJson())   ' один раз на все окна
                frm.RefreshView js
        End Select
    Next i
    On Error GoTo 0
    NotifyCloudStatus
End Sub

' Строка состояния облачной базы в окнах библиотеки
Public Sub NotifyCloudStatus()
    LibraryScript "setCloudStatus('" & EscapeJsString(CloudSync.StatusJson()) & "');"
End Sub

' Скрипт на странице отправителя: окно поиска/просмотра (свой WebBrowser) или панель справа.
' Панель: через документ страницы (PageDocument -> parentWindow.execScript). Exec самой панели
' (1.1-1.3) не срабатывает для страниц с пометкой зоны "Интернет" - Windows Forms запрещает доступ к окну.
Public Sub FrmExec(ByVal target As Object, ByVal js As String)
    If target Is Nothing Then Exit Sub
    On Error Resume Next
    If TypeName(target) Like "ContractForm_*" Then
        target.Exec js
    Else
        PaneRun target, js
    End If
    Err.Clear
End Sub

' Выполнить скрипт в видимых панелях библиотеки (поиск / просмотр папок)
Private Sub PaneRun(ByVal api As Object, ByVal js As String)
    Dim kinds As Variant, k As Variant, doc As Object, done As Boolean
    On Error Resume Next
    ' Сначала - через документ видимой страницы (надёжно для страниц зоны "Интернет");
    ' api.Exec панели 1.4 на практике не доходил до видимой панели - только запасной путь
    If Val(api.Version()) >= 1.2 Then
        kinds = Array("search", "browse")
        For Each k In kinds
            If api.PageVisible(CStr(k)) Then
                Set doc = Nothing
                Set doc = api.PageDocument(CStr(k))
                If Not doc Is Nothing Then
                    Err.Clear
                    doc.parentWindow.execScript js, "JavaScript"
                    If Err.Number = 0 Then done = True
                End If
            End If
        Next k
    End If
    Err.Clear
    If Not done Then api.Exec js
    Err.Clear
End Sub

' Скрипт во все открытые библиотеки: панель справа и окна поиска/просмотра
Public Sub LibraryScript(ByVal js As String)
    Dim frm As Object
    On Error Resume Next
    ' панель справа (версия 1.1+)
    Set frm = PaneApi()
    If Not frm Is Nothing Then
        If Val(frm.Version()) >= 1.1 Then PaneRun frm, js
    End If
    Set frm = Nothing
    For Each frm In VBA.UserForms
        Select Case TypeName(frm)
            Case "ContractForm_BrowseFolder", "ContractForm_SearchByKeyword"
                FrmExec frm, js
        End Select
    Next frm
    Err.Clear
End Sub

' ==========================================
' БЛОКИРОВКА И БЕЗОПАСНОЕ СОХРАНЕНИЕ
' ==========================================
Public Function AcquireDbLock() As Boolean
    Dim fso As Object, ts As Object
    Dim lockPath As String
    Dim t0 As Single
    Dim lockAge As Long

    If pHasLock Then AcquireDbLock = True: Exit Function

    Set fso = CreateObject("Scripting.FileSystemObject")
    lockPath = DbFilePath() & ".lock"
    t0 = Timer

    Do
        On Error Resume Next
        Set ts = fso.CreateTextFile(lockPath, False)
        If Err.Number = 0 Then
            ts.WriteLine Environ$("USERNAME") & " " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
            ts.Close
            Err.Clear
            On Error GoTo 0
            pHasLock = True
            AcquireDbLock = True
            Exit Function
        End If
        Err.Clear

        ' Зависшая блокировка (например, Word упал во время записи)
        lockAge = -1
        lockAge = DateDiff("s", fso.GetFile(lockPath).DateLastModified, Now)
        If lockAge > LOCK_STALE_SEC Then fso.DeleteFile lockPath, True
        Err.Clear
        On Error GoTo 0

        DoEvents
    Loop While Abs(Timer - t0) < LOCK_WAIT_SEC
End Function

Public Sub ReleaseDbLock()
    If Not pHasLock Then Exit Sub
    On Error Resume Next
    CreateObject("Scripting.FileSystemObject").DeleteFile DbFilePath() & ".lock", True
    On Error GoTo 0
    pHasLock = False
End Sub

' Пишем во временный файл, проверяем его, делаем резервные копии и только потом заменяем базу
' Сохранение базы с минимумом обращений к сети:
'  1) файл пишется и проверяется локально (папка TEMP);
'  2) в сетевую папку - одна запись (clauses.xml.tmp);
'  3) подмена - переименованиями на сервере (clauses.xml -> .bak, .tmp -> clauses.xml), без копирования данных;
'  4) ежедневная копия в backup\ - только при первом сохранении за день.
Public Sub SaveXmlSafely(ByVal doc As Object)
    Dim fso As Object, chk As Object
    Dim dbPath As String, tmpPath As String, bakPath As String, localTmp As String
    Dim backupDir As String, dailyPath As String, msg As String
    Dim localSize As Long

    Set fso = CreateObject("Scripting.FileSystemObject")
    dbPath = DbFilePath()
    tmpPath = dbPath & ".tmp"
    bakPath = dbPath & ".bak"

    ' 1. Локально: запись и проверка (без сети)
    localTmp = Environ$("TEMP") & "\clausebuddy_save_" & Format$(Now, "yyyymmddhhnnss") & ".xml"
    doc.Save localTmp
    Set chk = CreateObject("MSXML2.DOMDocument.6.0")
    chk.async = False
    If Not chk.Load(localTmp) Then
        msg = chk.parseError.reason
        On Error Resume Next
        fso.DeleteFile localTmp, True
        On Error GoTo 0
        Err.Raise vbObjectError + 601, "SaveXmlSafely", "Сохранённый файл не прошёл проверку: " & msg
    End If
    Set chk = Nothing
    localSize = FileLen(localTmp)

    ' 2. Одна запись в сетевую папку
    fso.CopyFile localTmp, tmpPath, True
    fso.DeleteFile localTmp, True
    If FileLen(tmpPath) <> localSize Then
        Err.Raise vbObjectError + 602, "SaveXmlSafely", "Файл базы записан в сетевую папку не полностью."
    End If

    ' 3. Ежедневная копия (раз в день)
    If fso.FileExists(dbPath) Then
        backupDir = fso.GetParentFolderName(dbPath) & "\backup"
        dailyPath = backupDir & "\clauses_" & Format$(Date, "yyyy-mm-dd") & ".xml"
        If Not fso.FileExists(dailyPath) Then
            If Not fso.FolderExists(backupDir) Then fso.CreateFolder backupDir
            fso.CopyFile dbPath, dailyPath, False
        End If
    End If

    ' 4. Подмена переименованием (быстро и почти атомарно)
    If fso.FileExists(bakPath) Then fso.DeleteFile bakPath, True
    If fso.FileExists(dbPath) Then RenameWithRetry fso, dbPath, bakPath
    On Error GoTo RestoreOld
    RenameWithRetry fso, tmpPath, dbPath
    Exit Sub

RestoreOld:
    msg = Err.Description
    Resume RestoreAfter                ' выйти из режима обработки ошибки
RestoreAfter:
    On Error Resume Next
    If Not fso.FileExists(dbPath) And fso.FileExists(bakPath) Then fso.MoveFile bakPath, dbPath
    On Error GoTo 0
    Err.Raise vbObjectError + 603, "SaveXmlSafely", "Не удалось заменить файл базы: " & msg
End Sub

' Переименование с повтором (файл может быть кратко занят антивирусом или чтением другого пользователя)
Private Sub RenameWithRetry(ByVal fso As Object, ByVal fromPath As String, ByVal toPath As String)
    Dim attempt As Long
    Dim t0 As Single
    For attempt = 1 To 8
        On Error Resume Next
        fso.MoveFile fromPath, toPath
        If Err.Number = 0 Then
            On Error GoTo 0
            Exit Sub
        End If
        Err.Clear
        On Error GoTo 0
        t0 = Timer
        Do While Abs(Timer - t0) < 0.15
            DoEvents
        Loop
    Next attempt
    fso.MoveFile fromPath, toPath      ' последняя попытка - с ошибкой наружу
End Sub

' ==========================================
' ЭКРАНИРОВАНИЕ
' ==========================================
Public Function EscapeHtml(ByVal rawText As String) As String
    Dim temp As String
    temp = Replace(rawText, "&", "&amp;")
    temp = Replace(temp, "<", "&lt;")
    temp = Replace(temp, ">", "&gt;")
    temp = Replace(temp, """", "&quot;")
    temp = Replace(temp, "'", "&#39;")
    EscapeHtml = temp
End Function

' Для строки JavaScript в одинарных или двойных кавычках
Public Function EscapeJsString(ByVal inputStr As String) As String
    Dim s As String
    s = Replace(inputStr, "\", "\\")
    s = Replace(s, "'", "\'")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCrLf, "\n")
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbCr, "\n")
    s = Replace(s, vbTab, "\t")
    s = Replace(s, ChrW$(8232), "\u2028")
    s = Replace(s, ChrW$(8233), "\u2029")
    EscapeJsString = s
End Function

' Строка JavaScript внутри HTML-атрибута onclick="..."
Public Function EscapeJsAttr(ByVal inputStr As String) As String
    EscapeJsAttr = EscapeHtml(EscapeJsString(inputStr))
End Function

' Готовый строковый литерал XPath 1.0 (с кавычками), безопасный для любых символов
Public Function XPathLiteral(ByVal s As String) As String
    If InStr(s, "'") = 0 Then
        XPathLiteral = "'" & s & "'"
    ElseIf InStr(s, """") = 0 Then
        XPathLiteral = """" & s & """"
    Else
        XPathLiteral = "concat('" & Join(Split(s, "'"), "', ""'"", '") & "')"
    End If
End Function

Public Function EscapeJsonString(ByVal text As String) As String
    Dim res As String
    If text = "" Then Exit Function
    res = Replace(text, "\", "\\")
    res = Replace(res, """", "\""")
    res = Replace(res, vbCrLf, "\n")
    res = Replace(res, vbCr, "\n")
    res = Replace(res, vbLf, "\n")
    res = Replace(res, vbTab, "\t")
    EscapeJsonString = res
End Function

' Коллекция ClauseModel -> JSON-массив для HTML-шаблона
Public Function ClausesToJson(ByVal clauses As Collection) As String
    Dim parts() As String
    Dim clause As ClauseModel
    Dim i As Long

    If clauses.Count = 0 Then ClausesToJson = "[]": Exit Function
    ReDim parts(1 To clauses.Count)
    i = 0
    For Each clause In clauses
        i = i + 1
        parts(i) = "{" & _
            """id"":""" & EscapeJsonString(clause.id) & """," & _
            """folderId"":""" & EscapeJsonString(clause.folderId) & """," & _
            """folderPath"":""" & EscapeJsonString(clause.FolderPath) & """," & _
            """name"":""" & EscapeJsonString(clause.Name) & """," & _
            """titleRu"":""" & EscapeJsonString(clause.TitleRu) & """," & _
            """titleEn"":""" & EscapeJsonString(clause.TitleEn) & """," & _
            """contentRu"":""" & EscapeJsonString(clause.ContentRu) & """," & _
            """contentEn"":""" & EscapeJsonString(clause.ContentEn) & """," & _
            """keywords"":""" & EscapeJsonString(clause.Keywords) & """," & _
            """description"":""" & EscapeJsonString(clause.Description) & """," & _
            """attrs"":" & AttrsToJson(clause.AttrsText) & "," & _
            """isFavorite"":""" & IIf(clause.IsFavorite, "1", "0") & """}"
    Next clause
    ClausesToJson = "[" & Join(parts, ",") & "]"
End Function

' "имя<31>значение" строки -> [{"n":"..","v":".."}]
Public Function AttrsToJson(ByVal attrsText As String) As String
    Dim lines() As String, f() As String
    Dim i As Long
    Dim s As String
    If Trim$(attrsText) <> "" Then
        lines = Split(attrsText, vbLf)
        For i = LBound(lines) To UBound(lines)
            f = Split(lines(i), ChrW$(31))
            If UBound(f) >= 1 Then
                s = s & IIf(s = "", "", ",") & "{""n"":""" & EscapeJsonString(f(0)) & """,""v"":""" & EscapeJsonString(f(1)) & """}"
            End If
        Next i
    End If
    AttrsToJson = "[" & s & "]"
End Function

' ==========================================
' ФОРМАТ ТЕКСТА ПУНКТА
' Одна строка = один абзац. Уровень и номер задаются префиксом синтаксиса ClauseBuddy
' (1., 1.1., *, **, а), і.) - его разбирает ClauseParser в HTML-шаблонах.
' ==========================================

' Следующий номер вида "1.", "1.2.", "1.2.3." для уровня level (counters - массив счётчиков 1..N)
Public Function NextOutlineNumber(counters() As Long, ByVal level As Long) As String
    Dim k As Long
    Dim s As String
    If level < 1 Then level = 1
    If level > UBound(counters) Then level = UBound(counters)
    counters(level) = counters(level) + 1
    For k = level + 1 To UBound(counters)
        counters(k) = 0
    Next k
    For k = 1 To level
        If counters(k) = 0 Then counters(k) = 1
        s = s & CStr(counters(k)) & "."
    Next k
    NextOutlineNumber = s
End Function

' XML одного пункта для формы вставки (вместо чтения всей базы с диска)
Public Function BuildPreviewXml(ByVal clause As ClauseModel) As String
    Dim doc As Object, root As Object, node As Object

    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    Set root = doc.createElement("clauses")
    doc.appendChild root

    Set node = doc.createElement("clause")
    node.setAttribute "id", clause.id
    node.setAttribute "name", clause.Name
    root.appendChild node

    AppendTextElement doc, node, "title", clause.TitleRu
    AppendTextElement doc, node, "title-eng", clause.TitleEn
    AppendTextElement doc, node, "content", clause.ContentRu
    AppendTextElement doc, node, "content-eng", clause.ContentEn
    AppendTextElement doc, node, "description", clause.Description
    AppendTextElement doc, node, "comments", clause.Comments
    AppendAttributes doc, node, clause.AttrsText

    BuildPreviewXml = doc.xml
End Function

Private Sub AppendAttributes(ByVal doc As Object, ByVal parent As Object, ByVal attrsText As String)
    Dim lines() As String, f() As String
    Dim i As Long
    Dim el As Object, list As Object
    If Trim$(attrsText) = "" Then Exit Sub
    Set list = doc.createElement("attributes")
    lines = Split(attrsText, vbLf)
    For i = LBound(lines) To UBound(lines)
        f = Split(lines(i), ChrW$(31))
        If UBound(f) >= 1 Then
            Set el = doc.createElement("attr")
            el.setAttribute "name", f(0)
            el.setAttribute "value", f(1)
            el.setAttribute "type", GetRepository().GetAttributeType(f(0))
            list.appendChild el
        End If
    Next i
    parent.appendChild list
End Sub

Private Sub AppendTextElement(ByVal doc As Object, ByVal parent As Object, ByVal tagName As String, ByVal text As String)
    Dim el As Object
    If Trim$(text) = "" Then Exit Sub
    Set el = doc.createElement(tagName)
    el.text = text
    parent.appendChild el
End Sub

' ==========================================
' ДЕРЕВО ПАПОК ДЛЯ TreeView (общая функция для форм)
' ==========================================
Public Sub FillFolderTreeView(ByVal trv As Object, ByVal doc As Object)
    Dim n As Object
    trv.Nodes.Clear
    If doc Is Nothing Then Exit Sub
    If doc.DocumentElement Is Nothing Then Exit Sub
    AddFolderNodes trv, Nothing, doc.DocumentElement
    For Each n In trv.Nodes
        n.Expanded = True
    Next n
End Sub

Private Sub AddFolderNodes(ByVal trv As Object, ByVal parentNode As Object, ByVal xmlNode As Object)
    Dim child As Object, newNode As Object
    Dim nodeId As String, caption As String

    For Each child In xmlNode.childNodes
        If child.NodeType = 1 Then
            If InStr(1, LCase$(child.nodeName), "folder") > 0 Then
                nodeId = ""
                If Not child.getAttributeNode("id") Is Nothing Then nodeId = child.getAttribute("id")
                caption = child.nodeName
                If Not child.getAttributeNode("name") Is Nothing Then caption = child.getAttribute("name")

                Set newNode = Nothing
                On Error Resume Next
                If parentNode Is Nothing Then
                    If nodeId <> "" Then
                        Set newNode = trv.Nodes.Add(, , "node_" & nodeId, caption)
                    Else
                        Set newNode = trv.Nodes.Add(, , , caption)
                    End If
                Else
                    If nodeId <> "" Then
                        Set newNode = trv.Nodes.Add(parentNode, 4, "node_" & nodeId, caption)
                    Else
                        Set newNode = trv.Nodes.Add(parentNode, 4, , caption)
                    End If
                End If
                If Err.Number <> 0 Then Debug.Print "ClauseBuddy: не удалось добавить папку '" & caption & "' (ID " & nodeId & "): " & Err.Description
                Err.Clear
                On Error GoTo 0

                If Not newNode Is Nothing Then
                    newNode.Tag = nodeId
                    AddFolderNodes trv, newNode, child
                End If
            End If
        End If
    Next child
End Sub

' Выделить папку в TreeView по ID (если она есть)
Public Function SelectTreeNodeById(ByVal trv As Object, ByVal folderId As String) As Boolean
    Dim n As Object
    If folderId = "" Then Exit Function
    On Error Resume Next
    Set n = trv.Nodes("node_" & folderId)
    On Error GoTo 0
    If n Is Nothing Then Exit Function
    n.Selected = True
    n.EnsureVisible
    SelectTreeNodeById = True
End Function

' ==========================================
' ОТКРЫТИЕ ФОРМ ВСТАВКИ И РЕДАКТИРОВАНИЯ
' ==========================================
Public Sub InsertClauseIntoWord(ByVal clauseId As String)
    If Trim$(clauseId) = "" Then
        MsgBox "Не передан ID пункта.", vbExclamation, "ClauseBuddy"
        Exit Sub
    End If
    ' Окно вставки создаётся один раз и потом только показывается с новым пунктом
    On Error Resume Next
    If Not insertFormCache Is Nothing Then
        If Not insertFormCache.IsAlive Then Set insertFormCache = Nothing
    End If
    If Err.Number <> 0 Then Set insertFormCache = Nothing
    Err.Clear
    On Error GoTo 0
    ' панель справа (1.2+): вставка открывается в ней; окно - только если панели нет
    If Not insertFormCache Is Nothing Then
        If insertFormCache.InPaneMode() <> (Not (PanePages() Is Nothing)) Then
            On Error Resume Next
            Unload insertFormCache
            Err.Clear
            On Error GoTo 0
            Set insertFormCache = Nothing
        End If
    End If
    If insertFormCache Is Nothing Then
        Set insertFormCache = New ContractForm_InsertClause
        If Not PanePages() Is Nothing Then insertFormCache.UsePane
    End If
    insertFormCache.ShowClause clauseId
End Sub

' Команда страницы вставки в панели (ClauseBuddy.PanePageCommand)
Public Sub InsertPageCommand(ByVal command As String, ByVal argument As String)
    If insertFormCache Is Nothing Then Exit Sub
    insertFormCache.PageCommand command, argument
End Sub

' Панель с поддержкой страниц редактора и вставки (версия 1.2+) или Nothing
Public Function PanePages() As Object
    Static warned As Boolean
    Dim api As Object, ver As String
    Set api = PaneApi()
    If api Is Nothing Then Exit Function
    On Error Resume Next
    ver = CStr(api.Version())
    Err.Clear
    On Error GoTo 0
    If Val(ver) >= 1.2 Then
        Set PanePages = api
    ElseIf Not warned Then
        ' один раз за сеанс: почему редактор и вставка открываются окнами
        warned = True
        MsgBox "В Word загружена панель ClauseBuddy версии " & IIf(ver = "", "1.0", ver) & "." & vbCrLf & _
            "Редактор и вставка открываются в панели начиная с версии 1.2, поэтому сейчас они откроются окном." & vbCrLf & vbCrLf & _
            "Нужно переустановить панель из ClauseBuddy_Pane.zip (uninstall_admin.cmd, затем install_admin.cmd) и перезапустить Word.", _
            vbInformation, "ClauseBuddy"
    End If
End Function

' Редактор: в панели, если она есть. False - открыть окном; cancel - пользователь не закрыл предыдущий пункт
Private Function OpenEditorInPane(ByVal frm As Object, ByRef cancel As Boolean) As Boolean
    If PanePages() Is Nothing Then Exit Function
    If Not PaneEditor Is Nothing Then
        If Not PaneEditor.CloseFromPane() Then cancel = True: Exit Function
    End If
    frm.UsePane
    Set PaneEditor = frm
    OpenEditorInPane = True
End Function

' Команды страницы библиотеки (общие для окон поиска и просмотра)
Public Sub HandleLibraryCommand(ByVal command As String, ByVal argument As String, Optional ByVal sender As Object = Nothing)
    Dim repo As XmlRepository
    Dim nm As String, newId As String
    Dim res As String, parts() As String

    If argument = "" Then Exit Sub
    Set repo = GetRepository()
    Select Case command
        Case "addclause"
            InsertClauseIntoWord argument
        Case "editclause"
            EditClause argument
        Case "deleteclause"
            DeleteClauseWithConfirm argument
        Case "togglefav"
            If repo.ToggleClauseFavorite(argument) Then NotifyDataChanged
        Case "addfolder"
            nm = InputBox("Название новой подпапки в папке '" & repo.GetFolderName(argument) & "':", "Новая папка")
            If Trim$(nm) = "" Then Exit Sub
            newId = repo.AddFolder(argument, nm)
            If newId <> "" Then NotifyDataChanged
        Case "renamefolder"
            nm = InputBox("Новое название папки:", "Переименовать папку", repo.GetFolderName(argument))
            If Trim$(nm) = "" Then Exit Sub
            If repo.RenameFolder(argument, nm) Then NotifyDataChanged
        Case "deletefolder"
            If repo.DeleteFolder(argument) Then NotifyDataChanged
        Case "duplicateclause"
            DuplicateClause argument
        Case "tool"
            If Not sender Is Nothing Then RunTool argument, sender
        Case "fieldapply"
            If Not sender Is Nothing Then
                ApplyDocField sender.PageValue("vbaData")
                RunTool "fields", sender
            End If
        Case "fieldgo"
            If Not sender Is Nothing Then FieldGo sender.PageValue("vbaData")
        Case "fieldclear"
            If Not sender Is Nothing Then
                FieldClear Val(argument)
                RunTool "fields", sender
            End If
        Case "checkgo"
            CheckGo argument
        Case "checkupdate"
            CheckUpdate argument, sender
        Case "checkunlink"
            CheckUnlink argument
            If Not sender Is Nothing Then RunTool "check", sender
        ' ---- облачная база ----
        Case "cloudstatus"
            If Not sender Is Nothing Then FrmExec sender, "setCloudStatus('" & EscapeJsString(CloudSync.StatusJson()) & "');"
        Case "cloudsettings"
            If Not sender Is Nothing Then FrmExec sender, "showCloudSettings('" & EscapeJsString(CloudSync.SettingsJson()) & "');"
        Case "cloudsave"
            If Not sender Is Nothing Then
                res = CloudSync.SaveSettings(sender.PageValue("vbaData"))
                FrmExec sender, "cloudResult('" & EscapeJsString(res) & "','" & EscapeJsString(CloudSync.SettingsJson()) & "');"
            End If
        Case "cloudsync"
            CloudSync.SyncNow True
            If Not sender Is Nothing Then FrmExec sender, "cloudResult('" & EscapeJsString(CloudSync.StatusText()) & "','" & EscapeJsString(CloudSync.SettingsJson()) & "');"
        Case "cloudmigrate"
            If MsgBox("Загрузить папки и пункты из clauses.xml в общей папке в облачную базу?", vbYesNo + vbQuestion, "ClauseBuddy") = vbYes Then
                res = CloudSync.MigrateFromFile()
                If Not sender Is Nothing Then FrmExec sender, "cloudResult('" & EscapeJsString(res) & "','" & EscapeJsString(CloudSync.SettingsJson()) & "');"
            End If
        ' ---- обновления ClauseBuddy ----
        Case "updatestatus"
            If Not sender Is Nothing Then AddonUpdate.SendStatus sender
        Case "updatecheck"
            res = AddonUpdate.CheckNow(True)
            If Not sender Is Nothing Then FrmExec sender, "updateResult('" & EscapeJsString(res) & "','" & EscapeJsString(AddonUpdate.BannerJson(True)) & "');"
        Case "updateinstall"
            If Not sender Is Nothing Then FrmExec sender, "updateBusy('Загрузка обновления…');"
            res = AddonUpdate.ApplyUpdate()
            If Not sender Is Nothing Then FrmExec sender, "updateResult('" & EscapeJsString(res) & "','{""none"":true}');"
        Case "tick"                       ' раз в 5 секунд от панели справа
            BackgroundTick
        Case "updatelater"
            AddonUpdate.Snooze argument
        Case "conflicts"
            If Not sender Is Nothing Then FrmExec sender, "showConflicts('" & EscapeJsString(CloudSync.ConflictsJson()) & "');"
        Case "conflictresolve"
            ' аргумент: kind|id|mine/theirs/copy
            parts = Split(argument, "|")
            If UBound(parts) >= 2 Then CloudSync.ResolveConflict parts(0), parts(1), parts(2)
            If Not sender Is Nothing Then FrmExec sender, "showConflicts('" & EscapeJsString(CloudSync.ConflictsJson()) & "');"
        Case "trash"
            If Not sender Is Nothing Then FrmExec sender, "showTrash('" & EscapeJsString(CloudSync.TrashJson()) & "');"
        Case "trashrestore"
            CloudSync.RestoreFromTrash argument
            If Not sender Is Nothing Then FrmExec sender, "showTrash('" & EscapeJsString(CloudSync.TrashJson()) & "');"
        Case "bulkmove", "bulkdelete", "bulkattr"
            If Not sender Is Nothing Then BulkCommand command, argument, sender.PageValue("vbaData")
        Case "compareclause"
            If Not sender Is Nothing Then CompareWithSelection argument, sender
        Case "moveclause"
            ' аргумент: "ID пункта|ID папки"
            Dim mv() As String
            mv = Split(argument, "|")
            If UBound(mv) >= 1 Then
                If repo.MoveClause(mv(0), mv(1)) Then NotifyDataChanged
            End If
        Case Else
            Debug.Print "ClauseBuddy: неизвестная команда " & command
    End Select
End Sub

' ==========================================
' НОВЫЙ ПУНКТ ИЗ ДОКУМЕНТА
' Выделение (целыми абзацами) передаётся в редактор как WordOpenXML: форматирование, нумерация,
' поля и закладки разбирает страница (ClauseImport в clause-parser.js).
' Без выделения берётся абзац с курсором.
' ==========================================
Public Sub AddClauseFromSelection()
    Dim rng As Range
    Dim p As Paragraph
    Dim xml As String, info As String, t As String
    Dim frm As ContractForm_ClauseEdit

    If Not ValidateDatabase() Then Exit Sub
    On Error GoTo NoDocument
    If Documents.Count > 0 Then
        Set rng = Selection.Range.Duplicate
        If rng.Paragraphs.Count > 0 Then
            rng.Start = rng.Paragraphs(1).Range.Start
            rng.End = rng.Paragraphs(rng.Paragraphs.Count).Range.End
            If Len(Trim$(Replace(Replace(rng.text, vbCr, ""), Chr$(7), ""))) > 0 Then
                xml = rng.WordOpenXML
                For Each p In rng.Paragraphs
                    t = p.Range.text
                    t = Replace(Replace(Replace(Replace(t, vbCr, ""), Chr$(7), ""), vbTab, " "), Chr$(11), " ")
                    t = Replace(t, ChrW$(31), " ")
                    info = info & Left$(Trim$(t), 60) & ChrW$(31) & p.Range.ListFormat.ListString & vbLf
                Next p
            End If
        End If
    End If
NoDocument:
    On Error GoTo 0
    Set frm = New ContractForm_ClauseEdit
    Dim cancelOpen As Boolean
    If OpenEditorInPane(frm, cancelOpen) Then
        frm.InitializeNewFromWord xml, info
        Exit Sub
    End If
    If cancelOpen Then Unload frm: Exit Sub
    frm.InitializeNewFromWord xml, info
    frm.Show vbModeless
End Sub

' ==========================================
' ПАНЕЛЬ СПРАВА (COM-надстройка ClauseBuddy Pane, ставится install.cmd)
' ==========================================
' Объект надстройки или Nothing, если она не установлена / не подключена
Public Function PaneApi() As Object
    Dim addIn As Object, api As Object
    On Error Resume Next
    Set addIn = Application.COMAddIns("ClauseBuddy.Pane")
    If addIn Is Nothing Then Exit Function
    If Not addIn.Connect Then Exit Function
    Set api = addIn.Object
    If api Is Nothing Then Exit Function
    If Not api.IsReady() Then Exit Function
    Set PaneApi = api
    Err.Clear
End Function

' Ширина панели редактора/вставки (пикселей): примерно как прежние окна, но не больше 62% окна Word
Public Function PagePaneWidth(ByVal kind As String) As Long
    Const LOGPIXELSY As Long = 90
#If VBA7 Then
    Dim hdc As LongPtr
#Else
    Dim hdc As Long
#End If
    Dim rc As RECT, dpi As Long, want As Long, maxW As Long
    On Error Resume Next
    hdc = GetDC(0)
    dpi = GetDeviceCaps(hdc, LOGPIXELSY)
    ReleaseDC 0, hdc
    If dpi <= 0 Then dpi = 96
    If kind = "insert" Then want = 1000 Else want = 880
    want = want * dpi \ 96
    If GetWindowRect(ActiveWindow.hwnd, rc) <> 0 Then
        maxW = (rc.Right - rc.Left) * 62 \ 100
        If maxW > 0 And want > maxW Then want = maxW
    End If
    If want < PANE_WIDTH Then want = PANE_WIDTH
    PagePaneWidth = want
    Err.Clear
End Function

' True - открыта панель (иначе вызывающий открывает прежнее окно)
Public Function ShowLibraryPane(ByVal mode As String) As Boolean
    Dim pane As Object
    Set pane = PaneApi()
    If pane Is Nothing Then Exit Function
    On Error Resume Next
    ShowLibraryPane = pane.ShowPane(mode, PANE_WIDTH)
    Err.Clear
End Function

' ==========================================
' ФОНОВАЯ ПРОВЕРКА (раз в секунду, пока открыто хотя бы одно окно ClauseBuddy)
'  - окна поиска/просмотра следуют за рабочей областью Word (размер и положение окна Word);
'  - редактор раз в 3 секунды сохраняет черновик несохранённых правок.
' Через Application.OnTime: выполняется, когда Word свободен, и не срабатывает во время диалогов.
' ==========================================

Public Sub StartBackgroundTick()
    ' запланированный запуск мог не состояться (OnTime при старте Word теряется) - тогда планируем заново
    If tickScheduled And Now < nextTickAt + TimeSerial(0, 0, 5) Then Exit Sub
    ScheduleTick
End Sub

Private Sub ScheduleTick()
    On Error GoTo Fail
    nextTickAt = Now + TimeSerial(0, 0, 1)
    Application.OnTime When:=nextTickAt, Name:=TICK_MACRO
    tickScheduled = True
    Exit Sub
Fail:
    tickScheduled = False
End Sub

Public Sub BackgroundTick()
    Dim frm As Object
    Dim active As Boolean, areaChanged As Boolean
    Dim t As Single, b As Single, r As Single

    tickScheduled = False
    On Error Resume Next
    tickCount = tickCount + 1
    If tickCount = 1 Or tickCount Mod 12 = 0 Then CoreLog "фоновая проверка " & tickCount & ", облако: " & CloudSync.IsCloud() & ", состояние: " & CloudSync.StatusText()

    If Application.WindowState <> wdWindowStateMinimize Then
        If GetWordWorkArea(t, b, r) Then
            areaChanged = (Abs(t - lastAreaTop) > 1 Or Abs(b - lastAreaBottom) > 1 Or Abs(r - lastAreaRight) > 1)
            If areaChanged Then
                lastAreaTop = t
                lastAreaBottom = b
                lastAreaRight = r
            End If
        End If
    End If

    For Each frm In VBA.UserForms
        Select Case TypeName(frm)
            Case "ContractForm_SearchByKeyword", "ContractForm_BrowseFolder"
                active = True
                If areaChanged Then PlaceDocked frm, t, b, r
            Case "ContractForm_ClauseEdit"
                active = True
                If tickCount Mod 3 = 0 Then frm.DraftTick
        End Select
    Next frm
    ' панель справа открыта - тоже нужна фоновая синхронизация (раньше учитывались только окна)
    If Not active Then active = PaneShown()
    ' Облачная база: отправка правок и проверка изменений
    If CloudSync.IsCloud() Then
        CloudSync.Tick
        If CloudSync.WantsTick() Then active = True
    End If
    AddonUpdate.Tick                      ' раз в несколько часов: есть ли новая версия ClauseBuddy
    Err.Clear
    On Error GoTo 0
    If active Then ScheduleTick
End Sub

' Подписка на события Word (ThisDocument) - фоновая проверка без сигнала от панели
Public Sub HookAppEvents()
    On Error Resume Next
    If pAppEvents Is Nothing Then
        Set pAppEvents = New AppEvents
        CoreLog "подписка на события Word" & IIf(Err.Number <> 0, ": ошибка " & Err.Number & " " & Err.Description, "")
    End If
    Err.Clear
End Sub

' Из событий Word: не чаще раза в 5 секунд
Public Sub EventTick()
    Static lastAt As Double
    On Error Resume Next
    If Abs(Timer - lastAt) < 5 Then Exit Sub
    lastAt = Timer
    BackgroundTick
    Err.Clear
End Sub

' Видна ли хоть одна панель ClauseBuddy справа (библиотека, редактор, вставка)
Private Function PaneShown() As Boolean
    Dim api As Object, k As Variant
    On Error Resume Next
    Set api = PaneApi()
    If api Is Nothing Then Exit Function
    If Val(api.Version()) < 1.2 Then Exit Function
    For Each k In Array("search", "browse", "edit", "insert")
        If api.PageVisible(CStr(k)) Then PaneShown = True: Exit Function
    Next k
    Err.Clear
End Function

' Окно справа: от низа ленты до низа окна Word, правый край - по краю Word
Private Sub PlaceDocked(ByVal frm As Object, ByVal areaTop As Single, ByVal areaBottom As Single, ByVal areaRight As Single)
    Dim h As Single
    On Error Resume Next
    h = areaBottom - areaTop
    If h < 300 Then h = 300
    frm.StartUpPosition = 0
    If Abs(frm.Height - h) > 1 Then frm.Height = h
    If Abs(frm.Left - (areaRight - frm.Width)) > 1 Then frm.Left = areaRight - frm.Width
    If Abs(frm.Top - areaTop) > 1 Then frm.Top = areaTop
    FillFormWithBrowser frm
    Err.Clear
End Sub

' ==========================================
' ЧЕРНОВИКИ ПУНКТОВ (%LOCALAPPDATA%\ClauseBuddy\drafts\<ID>.xml)
' Пишутся, пока в редакторе есть несохранённые правки; удаляются после сохранения.
' ==========================================
Private Function DraftPath(ByVal key As String) As String
    Dim fso As Object, base As String, i As Long, ch As String, safe As String
    On Error GoTo Fail
    base = Environ$("LOCALAPPDATA")
    If base = "" Then base = Environ$("TEMP")
    If base = "" Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    base = base & "\ClauseBuddy"
    If Not fso.FolderExists(base) Then fso.CreateFolder base
    base = base & "\drafts"
    If Not fso.FolderExists(base) Then fso.CreateFolder base
    For i = 1 To Len(key)
        ch = Mid$(key, i, 1)
        If ch Like "[A-Za-z0-9_-]" Then safe = safe & ch Else safe = safe & "_"
    Next i
    If safe = "" Then Exit Function
    DraftPath = base & "\" & safe & ".xml"
    Exit Function
Fail:
    DraftPath = ""
End Function

Public Function SaveDraft(ByVal key As String, ByVal c As ClauseModel) As Boolean
    Dim doc As Object, root As Object, list As Object, el As Object
    Dim path As String
    Dim lines() As String, f() As String
    Dim i As Long
    On Error GoTo Fail
    path = DraftPath(key)
    If path = "" Then Exit Function
    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    doc.appendChild doc.createProcessingInstruction("xml", "version=""1.0"" encoding=""UTF-8""")
    Set root = doc.createElement("draft")
    doc.appendChild root
    root.setAttribute "id", key
    DraftField doc, root, "name", c.Name
    DraftField doc, root, "title", c.TitleRu
    DraftField doc, root, "title-eng", c.TitleEn
    DraftField doc, root, "content", c.ContentRu
    DraftField doc, root, "content-eng", c.ContentEn
    DraftField doc, root, "folder", c.folderId
    DraftField doc, root, "favorite", IIf(c.IsFavorite, "1", "0")
    DraftField doc, root, "keywords", c.Keywords
    DraftField doc, root, "description", c.Description
    DraftField doc, root, "comments", c.Comments
    ' атрибуты - элементами (символ-разделитель 31 в XML недопустим)
    Set list = doc.createElement("attrs")
    root.appendChild list
    lines = Split(Replace(c.AttrsText, vbCrLf, vbLf), vbLf)
    For i = LBound(lines) To UBound(lines)
        f = Split(lines(i), ChrW$(31))
        If UBound(f) >= 1 Then
            Set el = doc.createElement("attr")
            el.setAttribute "name", f(0)
            el.setAttribute "value", f(1)
            list.appendChild el
        End If
    Next i
    doc.Save path
    SaveDraft = True
    Exit Function
Fail:
    SaveDraft = False
End Function

Private Sub DraftField(ByVal doc As Object, ByVal root As Object, ByVal nm As String, ByVal value As String)
    Dim el As Object
    Set el = doc.createElement(nm)
    el.text = Replace(Replace(value, vbCrLf, vbLf), vbCr, vbLf)
    root.appendChild el
End Sub

' Черновик или Nothing
Public Function LoadDraft(ByVal key As String) As ClauseModel
    Dim doc As Object, a As Object
    Dim path As String, attrs As String
    Dim c As ClauseModel
    On Error GoTo Fail
    path = DraftPath(key)
    If path = "" Then Exit Function
    If Not CreateObject("Scripting.FileSystemObject").FileExists(path) Then Exit Function
    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    doc.async = False
    If Not doc.Load(path) Then Exit Function
    Set c = New ClauseModel
    c.id = key
    c.Name = DraftText(doc, "name")
    c.TitleRu = DraftText(doc, "title")
    c.TitleEn = DraftText(doc, "title-eng")
    c.ContentRu = DraftText(doc, "content")
    c.ContentEn = DraftText(doc, "content-eng")
    c.folderId = DraftText(doc, "folder")
    c.IsFavorite = (DraftText(doc, "favorite") = "1")
    c.Keywords = DraftText(doc, "keywords")
    c.Description = DraftText(doc, "description")
    c.Comments = DraftText(doc, "comments")
    For Each a In doc.SelectNodes("/draft/attrs/attr")
        attrs = attrs & IIf(attrs = "", "", vbLf) & a.getAttribute("name") & ChrW$(31) & a.getAttribute("value")
    Next a
    c.AttrsText = attrs
    Set LoadDraft = c
    Exit Function
Fail:
    Set LoadDraft = Nothing
End Function

Private Function DraftText(ByVal doc As Object, ByVal nm As String) As String
    Dim n As Object
    Set n = doc.SelectSingleNode("/draft/" & nm)
    If Not n Is Nothing Then DraftText = n.text
End Function

Public Function DraftTime(ByVal key As String) As Date
    On Error Resume Next
    DraftTime = FileDateTime(DraftPath(key))
End Function

Public Sub DeleteDraft(ByVal key As String)
    Dim path As String
    On Error Resume Next
    path = DraftPath(key)
    If path <> "" Then Kill path
    Err.Clear
End Sub

' Отпечаток содержимого пункта (для сравнения черновика с сохранённым и для пропуска повторной записи)
Public Function ClauseSignature(ByVal c As ClauseModel) As String
    Dim us As String
    us = ChrW$(31)
    ClauseSignature = Replace(Replace(c.Name & us & c.TitleRu & us & c.TitleEn & us & c.ContentRu & us & c.ContentEn & us & _
        c.folderId & us & IIf(c.IsFavorite, "1", "0") & us & Trim$(c.Keywords) & us & c.Description & us & c.Comments & us & c.AttrsText, _
        vbCrLf, vbLf), vbCr, vbLf)
End Function

' ==========================================
' РАБОТА С ДОГОВОРОМ: похожие пункты, поля документа, связь пунктов с базой
' Инструменты открываются в окне поиска (ContractForm_SearchByKeyword).
' Пункты и поля, вставленные из ClauseBuddy, отмечены скрытыми закладками:
'   _CBC<метка>  - весь пункт;  переменная документа CBC_<метка> = ID<US>отпечаток<US>язык<US>название<US>текст при вставке
'   _CBF<метка>  - поле [..];   переменная документа CBF_<метка> = имя поля
' ==========================================
Public Sub OpenTool(ByVal tool As String)
    Dim api As Object
    If Not ValidateDatabase() Then Exit Sub
    ' панель справа (1.2+): инструмент открывается в ней
    Set api = PanePages()
    If Not api Is Nothing Then
        On Error Resume Next
        If api.ShowTool("search", PANE_WIDTH, tool) Then Err.Clear: Exit Sub
        Err.Clear
        On Error GoTo 0
    End If
    ContractForm_SearchByKeyword.QueueTool tool
    ContractForm_SearchByKeyword.Show
End Sub

' frm - окно с библиотекой (Exec выполняет JavaScript на странице)
Public Sub RunTool(ByVal tool As String, ByVal frm As Object)
    On Error GoTo Fail
    Select Case LCase$(tool)
        Case "similar"
            ToolSimilar frm
        Case "fields"
            FrmExec frm, "setDocFields('" & EscapeJsString(ScanDocFields()) & "');"
        Case "check"
            FrmExec frm, "setCheckResult('" & EscapeJsString(ScanContract()) & "');"
        Case "cloud"
            FrmExec frm, "showCloudSettings('" & EscapeJsString(CloudSync.SettingsJson()) & "');"
    End Select
    Exit Sub
Fail:
    MsgBox "ClauseBuddy: ошибка инструмента (" & tool & "): " & Err.Description, vbExclamation, "ClauseBuddy"
End Sub

Private Sub ToolSimilar(ByVal frm As Object)
    Dim t As String
    On Error Resume Next
    If Documents.Count > 0 Then
        If Selection.Type = wdSelectionIP Then
            t = Selection.Paragraphs(1).Range.Text
        Else
            t = Selection.Range.Text
        End If
    End If
    On Error GoTo 0
    t = CleanDocText(t)
    If Len(t) > 20000 Then t = Left$(t, 20000)
    If Len(t) < 15 Then
        FrmExec frm, "showToast('Выделите в договоре текст (абзац или несколько) и запустите поиск похожих ещё раз.', 6000);"
        Exit Sub
    End If
    FrmExec frm, "showSimilar('" & EscapeJsString(t) & "');"
End Sub

' Сравнение пункта с текстом, выделенным в договоре: текст выделения передаётся на страницу,
' сравнение и подсветка различий делаются там (compareResult)
Private Sub CompareWithSelection(ByVal clauseId As String, ByVal frm As Object)
    Dim t As String
    On Error Resume Next
    If Documents.Count > 0 Then
        If Selection.Type <> wdSelectionIP Then t = Selection.Range.Text
    End If
    Err.Clear
    On Error GoTo 0
    t = CleanDocText(t)
    If Len(t) > 30000 Then t = Left$(t, 30000)
    If Len(t) < 2 Then
        FrmExec frm, "compareResult('" & EscapeJsString(clauseId) & "', null);"
        Exit Sub
    End If
    FrmExec frm, "compareResult('" & EscapeJsString(clauseId) & "', '" & EscapeJsString(t) & "');"
End Sub

' Текст из документа: служебные символы Word - пробелы, лишние пробелы убраны
Public Function CleanDocText(ByVal s As String) As String
    Dim i As Long
    ' неразрывный дефис Word (код 30) - обычный дефис, мягкий перенос (31) - убираем
    If InStr(s, ChrW$(30)) > 0 Then s = Replace(s, ChrW$(30), "-")
    If InStr(s, ChrW$(31)) > 0 Then s = Replace(s, ChrW$(31), "")
    For i = 1 To 31
        If InStr(s, ChrW$(i)) > 0 Then s = Replace(s, ChrW$(i), " ")
    Next i
    s = Replace(s, ChrW$(160), " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    CleanDocText = Trim$(s)
End Function

Private Function IsMarkName(ByVal nm As String, ByVal prefix As String) As Boolean
    IsMarkName = (Left$(nm, Len(prefix) + 1) = "_" & prefix)
End Function

Public Function GetDocVar(ByVal nm As String) As String
    On Error Resume Next
    GetDocVar = ActiveDocument.Variables(nm).Value
    Err.Clear
End Function

Public Sub SetDocVar(ByVal nm As String, ByVal v As String)
    On Error Resume Next
    ActiveDocument.Variables(nm).Delete
    Err.Clear
    If v <> "" Then ActiveDocument.Variables.Add nm, v
    Err.Clear
End Sub

' Отпечаток текста (для сравнения редакций)
Public Function TextHash(ByVal s As String) As String
    Dim i As Long, c As Long
    Dim h As Double
    s = Replace(s, vbCrLf, vbLf)
    h = 5381
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If c < 0 Then c = c + 65536
        h = h * 33 + c
        h = h - Int(h / 4294967296#) * 4294967296#
    Next i
    TextHash = Format$(h, "0") & "-" & Len(s)
End Function

Public Function ClauseHash(ByVal c As ClauseModel) As String
    ClauseHash = TextHash(c.TitleRu & ChrW$(31) & c.ContentRu & ChrW$(31) & c.TitleEn & ChrW$(31) & c.ContentEn)
End Function

' Запись о вставленном пункте (переменная CBC_<метка>)
Public Function LinkRecord(ByVal c As ClauseModel, ByVal lang As String, ByVal rng As Range) As String
    Dim us As String, txt As String
    us = ChrW$(31)
    txt = MaskedRangeText(rng)
    If Len(txt) > 60000 Then txt = Left$(txt, 60000)
    LinkRecord = c.id & us & ClauseHash(c) & us & lang & us & Replace(c.Name, us, " ") & us & txt
End Function

' Текст фрагмента без полей ClauseBuddy и результатов перекрёстных ссылок (они меняются законно)
Public Function MaskedRangeText(ByVal rng As Range) As String
    Dim st() As Long, en() As Long
    Dim n As Long, i As Long, j As Long, pos As Long, t As Long
    Dim bm As Bookmark, fl As Field
    Dim out As String
    ReDim st(0 To 255): ReDim en(0 To 255)
    On Error Resume Next
    For Each bm In rng.Bookmarks
        If IsMarkName(bm.Name, "CBF") And n <= 255 Then
            st(n) = bm.Range.Start: en(n) = bm.Range.End: n = n + 1
        End If
    Next bm
    For Each fl In rng.Fields
        If fl.Type = wdFieldRef And n <= 255 Then
            st(n) = fl.Result.Start: en(n) = fl.Result.End: n = n + 1
        End If
    Next fl
    ' по возрастанию начала
    For i = 1 To n - 1
        For j = i To 1 Step -1
            If st(j) >= st(j - 1) Then Exit For
            t = st(j): st(j) = st(j - 1): st(j - 1) = t
            t = en(j): en(j) = en(j - 1): en(j - 1) = t
        Next j
    Next i
    pos = rng.Start
    For i = 0 To n - 1
        If st(i) >= pos Then
            out = out & rng.Document.Range(pos, st(i)).Text & " [] "
            pos = en(i)
        ElseIf en(i) > pos Then
            pos = en(i)
        End If
    Next i
    If pos < rng.End Then out = out & rng.Document.Range(pos, rng.End).Text
    Err.Clear
    MaskedRangeText = CleanDocText(out)
End Function

' ---------- Поля документа ----------
Private Sub AddFieldSpan(ByVal kind As String, ByVal key As String, ByVal txt As String, ByVal s As Long, ByVal e As Long, ByVal nm As String)
    If fsN > UBound(fsKind) Then
        ReDim Preserve fsKind(0 To fsN * 2): ReDim Preserve fsKey(0 To fsN * 2): ReDim Preserve fsText(0 To fsN * 2)
        ReDim Preserve fsName(0 To fsN * 2): ReDim Preserve fsStart(0 To fsN * 2): ReDim Preserve fsEnd(0 To fsN * 2)
    End If
    fsKind(fsN) = kind: fsKey(fsN) = key: fsText(fsN) = txt
    fsStart(fsN) = s: fsEnd(fsN) = e: fsName(fsN) = nm
    fsN = fsN + 1
End Sub

' Все поля: в закладках _CBF (с именем поля) и жёлтая подсветка без закладок (по тексту)
Private Sub CollectFieldSpans()
    Dim doc As Document
    Dim bm As Bookmark
    Dim r As Range
    Dim sh As Boolean, overl As Boolean
    Dim key As String, txt As String
    Dim i As Long, nb As Long, guard As Long, lastEnd As Long

    fsN = 0
    ReDim fsKind(0 To 63): ReDim fsKey(0 To 63): ReDim fsText(0 To 63)
    ReDim fsName(0 To 63): ReDim fsStart(0 To 63): ReDim fsEnd(0 To 63)
    If Documents.Count = 0 Then Exit Sub
    Set doc = ActiveDocument
    sh = doc.Bookmarks.ShowHidden
    doc.Bookmarks.ShowHidden = True

    For Each bm In doc.Bookmarks
        If IsMarkName(bm.Name, "CBF") Then
            key = GetDocVar("CBF_" & Mid$(bm.Name, 5))
            txt = CleanDocText(bm.Range.Text)
            If key <> "" Then AddFieldSpan "bm", key, txt, bm.Range.Start, bm.Range.End, bm.Name
        End If
    Next bm
    nb = fsN

    Set r = doc.Content
    With r.Find
        .ClearFormatting
        .Text = ""
        .Replacement.Text = ""
        .Highlight = True
        .Format = True
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
    End With
    lastEnd = -1
    Do While r.Find.Execute
        guard = guard + 1
        If guard > 5000 Or r.End <= lastEnd Then Exit Do
        lastEnd = r.End
        If r.HighlightColorIndex = wdYellow Then
            overl = False
            For i = 0 To nb - 1
                If r.Start < fsEnd(i) And r.End > fsStart(i) Then
                    overl = True
                    Exit For
                End If
            Next i
            If Not overl Then
                txt = CleanDocText(r.Text)
                If txt <> "" Then AddFieldSpan "text", txt, txt, r.Start, r.End, ""
            End If
        End If
        r.Collapse wdCollapseEnd
    Loop
    doc.Bookmarks.ShowHidden = sh
End Sub

Private Function ScanDocFields() As String
    Dim gIdx As Object, gVars() As Object
    Dim gKind() As String, gKey() As String, gVal() As String
    Dim gCount() As Long, gStart() As Long, order() As Long
    Dim n As Long, i As Long, j As Long, k As Long, t As Long
    Dim g As String, json As String

    If Documents.Count = 0 Then
        ScanDocFields = "{""nodoc"":true,""fields"":[]}"
        Exit Function
    End If
    CollectFieldSpans
    Set gIdx = CreateObject("Scripting.Dictionary")
    ReDim gKind(0 To fsN): ReDim gKey(0 To fsN): ReDim gVal(0 To fsN)
    ReDim gCount(0 To fsN): ReDim gStart(0 To fsN): ReDim gVars(0 To fsN)
    For i = 0 To fsN - 1
        g = fsKind(i) & ChrW$(31) & fsKey(i)
        If Not gIdx.Exists(g) Then
            gIdx.Add g, n
            gKind(n) = fsKind(i): gKey(n) = fsKey(i): gVal(n) = fsText(i)
            gStart(n) = fsStart(i)
            Set gVars(n) = CreateObject("Scripting.Dictionary")
            n = n + 1
        End If
        k = gIdx(g)
        gCount(k) = gCount(k) + 1
        If fsStart(i) < gStart(k) Then gStart(k) = fsStart(i): gVal(k) = fsText(i)
        gVars(k)(fsText(i)) = 1
    Next i
    ' по порядку в документе
    ReDim order(0 To n)
    For i = 0 To n - 1
        order(i) = i
    Next i
    For i = 1 To n - 1
        For j = i To 1 Step -1
            If gStart(order(j)) >= gStart(order(j - 1)) Then Exit For
            t = order(j): order(j) = order(j - 1): order(j - 1) = t
        Next j
    Next i
    For i = 0 To n - 1
        k = order(i)
        json = json & IIf(i = 0, "", ",") & "{""kind"":""" & gKind(k) & """,""key"":""" & EscapeJsonString(gKey(k)) & _
               """,""value"":""" & EscapeJsonString(gVal(k)) & """,""count"":" & gCount(k) & ",""variants"":" & gVars(k).Count & "}"
    Next i
    ScanDocFields = "{""fields"":[" & json & "]}"
End Function

' data: вид<US>ключ<US>значение<US>пусто(1/0)
Private Sub ApplyDocField(ByVal data As String)
    Dim f() As String
    Dim kind As String, key As String, v As String
    Dim idx() As Long
    Dim n As Long, i As Long, j As Long, t As Long, hl As Long
    Dim r As Range
    f = Split(data, ChrW$(31))
    If UBound(f) < 3 Then Exit Sub
    kind = f(0): key = f(1): v = f(2)
    If v = "" Or Documents.Count = 0 Then Exit Sub
    CollectFieldSpans
    ReDim idx(0 To fsN)
    For i = 0 To fsN - 1
        If fsKind(i) = kind And fsKey(i) = key Then idx(n) = i: n = n + 1
    Next i
    If n = 0 Then Exit Sub
    ' с конца документа - позиции ещё не обработанных мест не сдвигаются
    For i = 1 To n - 1
        For j = i To 1 Step -1
            If fsStart(idx(j)) <= fsStart(idx(j - 1)) Then Exit For
            t = idx(j): idx(j) = idx(j - 1): idx(j - 1) = t
        Next j
    Next i
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "ClauseBuddy: поле " & Left$(key, 40)
    Err.Clear
    On Error GoTo Done
    For i = 0 To n - 1
        Set r = ActiveDocument.Range(fsStart(idx(i)), fsEnd(idx(i)))
        hl = r.HighlightColorIndex
        r.Text = v
        If hl = wdUndefined Or hl = 9999999 Then hl = wdYellow
        r.HighlightColorIndex = hl
        If fsName(idx(i)) <> "" Then ActiveDocument.Bookmarks.Add fsName(idx(i)), r
    Next i
    If kind = "bm" Then SetDocFieldValue key, IIf(f(3) = "1", "", v)
Done:
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
    Err.Clear
End Sub

' Значение поля в памяти документа (его подставит окно вставки в следующих пунктах)
Private Sub SetDocFieldValue(ByVal key As String, ByVal v As String)
    Const VAR_NAME As String = "ClauseBuddyFields"
    Dim lines() As String, f() As String
    Dim i As Long
    Dim result As String
    lines = Split(Replace(GetDocVar(VAR_NAME), vbCrLf, vbLf), vbLf)
    For i = LBound(lines) To UBound(lines)
        f = Split(lines(i), ChrW$(31))
        If UBound(f) >= 1 Then
            If f(0) <> key Then result = result & IIf(result = "", "", vbLf) & lines(i)
        End If
    Next i
    If v <> "" Then result = result & IIf(result = "", "", vbLf) & key & ChrW$(31) & v
    SetDocVar VAR_NAME, result
End Sub

' data: вид<US>ключ - выделить первое место в документе
Private Sub FieldGo(ByVal data As String)
    Dim f() As String
    Dim i As Long, best As Long
    f = Split(data, ChrW$(31))
    If UBound(f) < 1 Or Documents.Count = 0 Then Exit Sub
    CollectFieldSpans
    best = -1
    For i = 0 To fsN - 1
        If fsKind(i) = f(0) And fsKey(i) = f(1) Then
            If best < 0 Then
                best = i
            ElseIf fsStart(i) < fsStart(best) Then
                best = i
            End If
        End If
    Next i
    If best < 0 Then Exit Sub
    On Error Resume Next
    ActiveDocument.Range(fsStart(best), fsEnd(best)).Select
    ActiveWindow.ScrollIntoView Selection.Range, True
    Err.Clear
End Sub

' Снять жёлтую подсветку полей (перед отправкой договора)
Private Sub FieldClear(ByVal emptyCount As Long)
    Dim i As Long, nb As Long, nf As Long
    Dim alsoFree As Boolean
    Dim ans As VbMsgBoxResult
    If Documents.Count = 0 Then Exit Sub
    CollectFieldSpans
    For i = 0 To fsN - 1
        If fsKind(i) = "bm" Then nb = nb + 1 Else nf = nf + 1
    Next i
    If nb + nf = 0 Then Exit Sub
    If emptyCount > 0 Then
        If MsgBox("В договоре есть незаполненные поля: " & emptyCount & "." & vbCrLf & "Всё равно снять подсветку?", _
                  vbYesNo + vbExclamation + vbDefaultButton2, "ClauseBuddy") <> vbYes Then Exit Sub
    End If
    If nf > 0 Then
        ans = MsgBox("Снять также жёлтую подсветку, не связанную с полями ClauseBuddy (мест: " & nf & ")?" & vbCrLf & vbCrLf & _
                     "Это могут быть поля пунктов, вставленных до обновления, или ваши собственные пометки.", _
                     vbYesNoCancel + vbQuestion + vbDefaultButton2, "ClauseBuddy")
        If ans = vbCancel Then Exit Sub
        alsoFree = (ans = vbYes)
    End If
    If nb = 0 And Not alsoFree Then Exit Sub
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "ClauseBuddy: снять подсветку полей"
    For i = 0 To fsN - 1
        If fsKind(i) = "bm" Or alsoFree Then ActiveDocument.Range(fsStart(i), fsEnd(i)).HighlightColorIndex = wdNoHighlight
    Next i
    Application.UndoRecord.EndCustomRecord
    Err.Clear
End Sub

' ---------- Проверка договора ----------
Private Function ScanContract() As String
    Dim doc As Document
    Dim bm As Bookmark
    Dim repo As XmlRepository
    Dim c As ClauseModel
    Dim sh As Boolean, edited As Boolean, outdated As Boolean, deleted As Boolean
    Dim rec As String, cur As String, json As String, seq As String, nm As String
    Dim f() As String
    Dim items() As String, starts() As Long
    Dim n As Long, i As Long, j As Long, t As Long
    Dim tmp As String

    If Documents.Count = 0 Then
        ScanContract = "{""nodoc"":true,""items"":[]}"
        Exit Function
    End If
    Set doc = ActiveDocument
    Set repo = GetRepository()
    sh = doc.Bookmarks.ShowHidden
    doc.Bookmarks.ShowHidden = True
    ReDim items(0 To 63): ReDim starts(0 To 63)

    For Each bm In doc.Bookmarks
        If IsMarkName(bm.Name, "CBC") Then
            seq = Mid$(bm.Name, 5)
            rec = GetDocVar("CBC_" & seq)
            f = Split(rec, ChrW$(31))
            If UBound(f) >= 4 Then
                cur = MaskedRangeText(bm.Range)
                edited = (cur <> f(4))
                Set c = repo.GetClauseById(f(0))
                deleted = (c Is Nothing)
                outdated = False
                nm = f(3)
                If Not deleted Then
                    outdated = (ClauseHash(c) <> f(1))
                    nm = c.Name
                End If
                If n > UBound(items) Then
                    ReDim Preserve items(0 To n * 2): ReDim Preserve starts(0 To n * 2)
                End If
                items(n) = "{""seq"":""" & EscapeJsonString(seq) & """,""id"":""" & EscapeJsonString(f(0)) & """,""name"":""" & EscapeJsonString(nm) & _
                           """,""lang"":""" & EscapeJsonString(f(2)) & """,""edited"":" & IIf(edited, "true", "false") & ",""outdated"":" & IIf(outdated, "true", "false") & _
                           ",""deleted"":" & IIf(deleted, "true", "false") & ",""stored"":""" & EscapeJsonString(f(4)) & """,""current"":""" & EscapeJsonString(cur) & """}"
                starts(n) = bm.Range.Start
                n = n + 1
            End If
        End If
    Next bm

    ' записи, у которых закладка исчезла (пункт или поле удалены из договора)
    On Error Resume Next
    For i = doc.Variables.Count To 1 Step -1
        nm = doc.Variables(i).Name
        If Left$(nm, 4) = "CBC_" Or Left$(nm, 4) = "CBF_" Then
            If Not doc.Bookmarks.Exists("_" & Left$(nm, 3) & Mid$(nm, 5)) Then doc.Variables(i).Delete
        End If
    Next i
    Err.Clear
    On Error GoTo 0
    doc.Bookmarks.ShowHidden = sh

    ' по порядку в документе
    For i = 1 To n - 1
        For j = i To 1 Step -1
            If starts(j) >= starts(j - 1) Then Exit For
            t = starts(j): starts(j) = starts(j - 1): starts(j - 1) = t
            tmp = items(j): items(j) = items(j - 1): items(j - 1) = tmp
        Next j
    Next i
    For i = 0 To n - 1
        json = json & IIf(i = 0, "", ",") & items(i)
    Next i
    ScanContract = "{""items"":[" & json & "]}"
End Function

Private Function ClauseMarkRange(ByVal seq As String) As Range
    Dim sh As Boolean
    On Error Resume Next
    If Documents.Count = 0 Then Exit Function
    sh = ActiveDocument.Bookmarks.ShowHidden
    ActiveDocument.Bookmarks.ShowHidden = True
    If ActiveDocument.Bookmarks.Exists("_CBC" & seq) Then Set ClauseMarkRange = ActiveDocument.Bookmarks("_CBC" & seq).Range
    ActiveDocument.Bookmarks.ShowHidden = sh
    Err.Clear
End Function

Private Sub CheckGo(ByVal seq As String)
    Dim r As Range
    Set r = ClauseMarkRange(seq)
    If r Is Nothing Then Exit Sub
    On Error Resume Next
    r.Select
    ActiveWindow.ScrollIntoView Selection.Range, True
    Err.Clear
End Sub

' Пункт выделяется в договоре и открывается окно вставки: вставка заменит выделение редакцией из базы
Private Sub CheckUpdate(ByVal seq As String, ByVal sender As Object)
    Dim r As Range
    Dim f() As String
    Set r = ClauseMarkRange(seq)
    If r Is Nothing Then Exit Sub
    f = Split(GetDocVar("CBC_" & seq), ChrW$(31))
    If UBound(f) < 0 Then Exit Sub
    r.Select
    On Error Resume Next
    ActiveWindow.ScrollIntoView Selection.Range, True
    If Not sender Is Nothing Then FrmExec sender, "showToast('Пункт выделен в договоре. Нажмите «Вставить» в окне вставки - выделенный текст будет заменён редакцией из базы.', 8000);"
    Err.Clear
    On Error GoTo 0
    InsertClauseIntoWord f(0)
End Sub

Private Sub CheckUnlink(ByVal seq As String)
    Dim sh As Boolean
    On Error Resume Next
    sh = ActiveDocument.Bookmarks.ShowHidden
    ActiveDocument.Bookmarks.ShowHidden = True
    If ActiveDocument.Bookmarks.Exists("_CBC" & seq) Then ActiveDocument.Bookmarks("_CBC" & seq).Delete
    ActiveDocument.Bookmarks.ShowHidden = sh
    SetDocVar "CBC_" & seq, ""
    Err.Clear
End Sub

' ---------- Групповые операции с карточками ----------
Private Sub BulkCommand(ByVal command As String, ByVal argument As String, ByVal data As String)
    Dim repo As XmlRepository
    Dim f() As String
    Dim cnt As Long
    Set repo = GetRepository()
    Select Case command
        Case "bulkmove"
            If data = "" Then Exit Sub
            If repo.MoveClauses(data, argument) > 0 Then NotifyDataChanged
        Case "bulkdelete"
            If data = "" Then Exit Sub
            cnt = UBound(Split(data, ",")) + 1
            If MsgBox("Удалить выбранные пункты из базы (" & cnt & ")?" & vbCrLf & "Действие нельзя отменить (копия базы остаётся в папке backup).", _
                      vbYesNo + vbExclamation + vbDefaultButton2, "ClauseBuddy") <> vbYes Then Exit Sub
            If repo.DeleteClauses(data) > 0 Then NotifyDataChanged
        Case "bulkattr"
            f = Split(data, ChrW$(31))
            If UBound(f) < 2 Then Exit Sub
            If repo.SetAttributeBulk(f(0), f(1), f(2), (argument = "remove")) > 0 Then NotifyDataChanged
    End Select
End Sub

' Пункт "Добавить в ClauseBuddy" в контекстном меню текста Word (временный, ставится при загрузке надстройки)
Public Sub InstallContextMenu()
    Const TAG_ADD As String = "ClauseBuddyAdd"
    Const TAG_SIM As String = "ClauseBuddySimilar"
    Dim names As Variant
    Dim i As Long
    Dim cb As Object, ctl As Object
    On Error Resume Next
    CustomizationContext = ThisDocument           ' не трогать Normal.dotm
    names = Array("Text", "Lists", "Table Text", "Headings", "Linked Text", "Linked Headings")
    For i = LBound(names) To UBound(names)
        Set cb = Nothing
        Set cb = Application.CommandBars(names(i))
        If Not cb Is Nothing Then
            Do
                Set ctl = Nothing
                Set ctl = cb.FindControl(Tag:=TAG_ADD)
                If ctl Is Nothing Then Exit Do
                ctl.Delete
            Loop
            Set ctl = cb.Controls.Add(Type:=1, Before:=1, Temporary:=True)    ' 1 = msoControlButton
            ctl.Caption = "Добавить в ClauseBuddy"
            ctl.Tag = TAG_ADD
            ctl.OnAction = "ClauseBuddy.OpenClauseAddForm"
            Set ctl = Nothing
            Do
                Set ctl = Nothing
                Set ctl = cb.FindControl(Tag:=TAG_SIM)
                If ctl Is Nothing Then Exit Do
                ctl.Delete
            Loop
            Set ctl = cb.Controls.Add(Type:=1, Before:=2, Temporary:=True)
            ctl.Caption = "Найти похожие в ClauseBuddy"
            ctl.Tag = TAG_SIM
            ctl.OnAction = "ClauseBuddy.FindSimilarInClauseBuddy"
            Set ctl = Nothing
        End If
    Next i
    ThisDocument.Saved = True
    menuInstalled = True
    Err.Clear
End Sub

' Недавние папки (куда сохранялись пункты) - ID через запятую, последние первыми; хранятся в реестре пользователя
Public Function RecentFolders() As String
    RecentFolders = GetSetting(REG_APP, REG_SECTION, "RecentFolders", "")
End Function

Public Sub AddRecentFolder(ByVal folderId As String)
    Dim parts() As String, result As String
    Dim i As Long, n As Long
    If Trim$(folderId) = "" Then Exit Sub
    result = folderId
    n = 1
    parts = Split(RecentFolders(), ",")
    For i = LBound(parts) To UBound(parts)
        If parts(i) <> "" And parts(i) <> folderId And n < 8 Then
            result = result & "," & parts(i)
            n = n + 1
        End If
    Next i
    On Error Resume Next
    SaveSetting REG_APP, REG_SECTION, "RecentFolders", result
    Err.Clear
End Sub

' Копия пункта с новым ID - сразу после оригинала; копия открывается в редакторе
Public Sub DuplicateClause(ByVal clauseId As String)
    Dim newId As String
    newId = GetRepository().DuplicateClause(clauseId)
    If newId = "" Then Exit Sub
    NotifyDataChanged
    EditClause newId
End Sub

' Удаление пункта из карточки (с подтверждением)
Public Sub DeleteClauseWithConfirm(ByVal clauseId As String)
    Dim clause As ClauseModel
    Set clause = GetRepository().GetClauseById(clauseId)
    If clause Is Nothing Then Exit Sub
    If MsgBox("Удалить пункт '" & clause.Name & "' из базы?" & vbCrLf & _
              "Отменить удаление будет нельзя (останется только в резервной копии).", _
              vbYesNo + vbExclamation + vbDefaultButton2, "Удаление пункта") <> vbYes Then Exit Sub
    If GetRepository().DeleteClause(clauseId) Then NotifyDataChanged
End Sub

Public Sub EditClause(ByVal clauseId As String)
    Dim frm As ContractForm_ClauseEdit
    If Trim$(clauseId) = "" Then Exit Sub
    Set frm = New ContractForm_ClauseEdit
    Dim cancelOpen As Boolean
    If OpenEditorInPane(frm, cancelOpen) Then
        frm.InitializeForm clauseId
        Exit Sub
    End If
    If cancelOpen Then Unload frm: Exit Sub
    frm.InitializeForm clauseId
    frm.Show vbModeless
End Sub

' ==========================================
' ФАЙЛЫ И ФОРМАТИРОВАНИЕ В WORD
' ==========================================
' HTML-шаблон с подставленным clause-parser.js.
' Нужно для шаблонов, которые пишутся в браузер через document.write (about:blank не видит соседние файлы).
Public Function ReadTemplateWithParser(ByVal fileName As String) As String
    Const PARSER_TAG As String = "<script type=""text/javascript"" src=""clause-parser.js""></script>"
    Dim html As String, js As String

    html = ReadTextFileContent(TemplatePath(fileName), "UTF-8")
    If html = "" Then Exit Function

    If InStr(1, html, PARSER_TAG, vbTextCompare) > 0 Then
        js = ReadTextFileContent(TemplatePath(PARSER_FILE), "UTF-8")
        If js = "" Then Exit Function
        html = Replace(html, PARSER_TAG, "<script type=""text/javascript"">" & vbLf & js & vbLf & "</script>", , , vbTextCompare)
    End If
    ReadTemplateWithParser = html
End Function

' Ставит форму к правому краю окна Word: по высоте - от низа ленты (верх рабочей области) до низа окна Word.
' Высокие элементы, доходящие до низа формы (браузер, дерево), растягиваются, мелкие у нижнего края - сдвигаются.
Public Sub DockFormRight(ByVal frm As Object)
    Const MIN_HEIGHT As Single = 300
    Dim areaTop As Single, areaBottom As Single, areaRight As Single
    Dim oldInside As Single, delta As Single, gap As Single, newHeight As Single
    Dim ctl As Object

    On Error GoTo Fail
    If Application.WindowState = wdWindowStateMinimize Then Exit Sub

    If Not GetWordWorkArea(areaTop, areaBottom, areaRight) Then
        ' Запасной вариант без WinAPI: всё окно Word
        areaTop = Application.Top + 7
        areaBottom = Application.Top + Application.Height - 7
        areaRight = Application.Left + Application.Width - 7
    End If

    newHeight = areaBottom - areaTop
    If newHeight < MIN_HEIGHT Then newHeight = MIN_HEIGHT

    frm.StartUpPosition = 0
    oldInside = frm.InsideHeight
    frm.Height = newHeight
    delta = frm.InsideHeight - oldInside

    If delta <> 0 Then
        For Each ctl In frm.Controls
            gap = oldInside - (ctl.Top + ctl.Height)
            If gap < 24 Then
                If ctl.Height > 60 Then
                    If ctl.Height + delta > 50 Then ctl.Height = ctl.Height + delta
                Else
                    ctl.Top = ctl.Top + delta
                End If
            End If
        Next ctl
    End If

    frm.Left = areaRight - frm.Width
    frm.Top = areaTop
    Exit Sub
Fail:
    Debug.Print "ClauseBuddy DockFormRight: " & Err.Description
End Sub

' Немного шире, чем в конструкторе форм (не шире 90% окна Word)
Public Sub WidenForm(ByVal frm As Object, ByVal factor As Single)
    Dim w As Single
    On Error Resume Next
    w = frm.Width * factor
    If Application.Width > 200 And w > Application.Width * 0.9 Then w = Application.Width * 0.9
    If w > frm.Width Then frm.Width = w
    Err.Clear
End Sub

' Режим IE11 для веб-элементов в Word (HKCU, без прав администратора; действует после перезапуска Word).
' Страховка на случай, если X-UA-Compatible в шаблоне не сработает.
Public Sub EnsureBrowserEmulation()
    Const KEY As String = "HKCU\Software\Microsoft\Internet Explorer\Main\FeatureControl\FEATURE_BROWSER_EMULATION\WINWORD.EXE"
    Dim sh As Object, cur As Variant
    On Error Resume Next
    Set sh = CreateObject("WScript.Shell")
    cur = Empty
    cur = sh.RegRead(KEY)
    If CLng(cur) <> 11001 Then
        Err.Clear
        sh.RegWrite KEY, 11001, "REG_DWORD"
    End If
    Err.Clear
End Sub

' Веб-элемент на всю форму: остальные элементы скрыты, рамка IE (2 px) уходит за края формы
Public Sub FillFormWithBrowser(ByVal frm As Object)
    Const EDGE As Single = 2
    Dim ctl As Object
    On Error Resume Next
    For Each ctl In frm.Controls
        If ctl.Name <> "WebBrowser1" Then ctl.Visible = False
    Next ctl
    With frm.Controls("WebBrowser1")
        .Left = -EDGE
        .Top = -EDGE
        .Width = frm.InsideWidth + 2 * EDGE
        .Height = frm.InsideHeight + 2 * EDGE
    End With
    Err.Clear
End Sub

' Скруглённые углы окна формы (Windows 11; в Windows 10 вызов ничего не меняет)
Public Sub RoundFormCorners(ByVal frm As Object)
    Const DWMWA_WINDOW_CORNER_PREFERENCE As Long = 33
    Const DWMWCP_ROUND As Long = 2
#If VBA7 Then
    Dim h As LongPtr
#Else
    Dim h As Long
#End If
    Dim pref As Long
    On Error Resume Next
    h = FindWindow("ThunderDFrame", frm.Caption)
    If h = 0 Then Exit Sub
    pref = DWMWCP_ROUND
    DwmSetWindowAttribute h, DWMWA_WINDOW_CORNER_PREFERENCE, pref, LenB(pref)
    Err.Clear
End Sub

' Экранные координаты (в пунктах): верх области документа (под лентой), низ и правый край окна Word
Private Function GetWordWorkArea(ByRef areaTop As Single, ByRef areaBottom As Single, ByRef areaRight As Single) As Boolean
    Const LOGPIXELSY As Long = 90
    Const DWMWA_EXTENDED_FRAME_BOUNDS As Long = 9
#If VBA7 Then
    Dim hMain As LongPtr, hChild As LongPtr, hDoc As LongPtr, hdc As LongPtr
#Else
    Dim hMain As Long, hChild As Long, hDoc As Long, hdc As Long
#End If
    Dim rcMain As RECT, rcDoc As RECT
    Dim dpi As Long, k As Single, border As Long

    On Error GoTo Fail
    hMain = ActiveWindow.hwnd
    If hMain = 0 Then Exit Function

    ' Окно документа: OpusApp > _WwF > _WwB > _WwG
    hChild = FindWindowEx(hMain, 0, "_WwF", vbNullString)
    If hChild <> 0 Then hChild = FindWindowEx(hChild, 0, "_WwB", vbNullString)
    If hChild <> 0 Then hDoc = FindWindowEx(hChild, 0, "_WwG", vbNullString)
    If hDoc = 0 Then Exit Function
    If GetWindowRect(hDoc, rcDoc) = 0 Then Exit Function

    hdc = GetDC(0)
    dpi = GetDeviceCaps(hdc, LOGPIXELSY)
    ReleaseDC 0, hdc
    If dpi <= 0 Then dpi = 96
    k = 72! / dpi

    ' Видимые границы окна (без невидимой рамки Windows 10/11)
    If DwmGetWindowAttribute(hMain, DWMWA_EXTENDED_FRAME_BOUNDS, rcMain, LenB(rcMain)) <> 0 Then
        If GetWindowRect(hMain, rcMain) = 0 Then Exit Function
        border = 7 * dpi \ 96
        rcMain.Right = rcMain.Right - border
        rcMain.Bottom = rcMain.Bottom - border
    End If

    areaTop = rcDoc.Top * k
    areaBottom = rcMain.Bottom * k
    areaRight = rcMain.Right * k
    GetWordWorkArea = (areaBottom - areaTop > 50)
    Exit Function
Fail:
    GetWordWorkArea = False
End Function

Public Function ReadTextFileContent(ByVal filePath As String, ByVal fileEncoding As String) As String
    Dim streamObj As Object
    Const adTypeText As Long = 2
    Const adReadAll As Long = -1

    On Error GoTo ErrorHandler
    If Not CreateObject("Scripting.FileSystemObject").FileExists(filePath) Then
        Err.Raise vbObjectError + 513, "ReadTextFileContent", "Файл не найден: " & filePath
    End If

    Set streamObj = CreateObject("ADODB.Stream")
    streamObj.Type = adTypeText
    streamObj.Charset = fileEncoding
    streamObj.Open
    streamObj.LoadFromFile filePath
    ReadTextFileContent = streamObj.ReadText(adReadAll)
    streamObj.Close
    Exit Function

ErrorHandler:
    ReadTextFileContent = ""
    MsgBox "Ошибка при чтении файла:" & vbCrLf & filePath & vbCrLf & Err.Description, vbCritical, "ClauseBuddy"
    If Not streamObj Is Nothing Then
        If streamObj.State = 1 Then streamObj.Close
    End If
End Function

' Превращает оставшиеся теги <b>, <i>, <u> в форматирование Word
Public Sub FormatHTMLTagsInRange(ByVal rng As Range)
    ApplyTagFormatting rng, "b", True, False, False
    ApplyTagFormatting rng, "i", False, True, False
    ApplyTagFormatting rng, "u", False, False, True
End Sub

Private Sub ApplyTagFormatting(ByVal rng As Range, ByVal tag As String, ByVal isBold As Boolean, ByVal isItalic As Boolean, ByVal isUnderline As Boolean)
    With rng.Duplicate.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .text = "\<" & tag & "\>(*)\<\/" & tag & "\>"
        .Replacement.text = "\1"
        .Forward = True
        .Wrap = wdFindStop
        .Format = True
        .MatchWildcards = True
        If isBold Then .Replacement.Font.Bold = True
        If isItalic Then .Replacement.Font.Italic = True
        If isUnderline Then .Replacement.Font.Underline = wdUnderlineSingle
        .Execute Replace:=wdReplaceAll
    End With
End Sub

' Журнал ClauseBuddy: %LOCALAPPDATA%\ClauseBuddy\core.log (для диагностики фоновой синхронизации)
Public Sub CoreLog(ByVal s As String)
    Dim d As String, f As Integer
    On Error Resume Next
    d = Environ$("LOCALAPPDATA") & "\ClauseBuddy"
    If Dir$(d, vbDirectory) = "" Then MkDir d
    If FileLen(d & "\core.log") > 200000 Then Kill d & "\core.log"
    Err.Clear
    f = FreeFile
    Open d & "\core.log" For Append As #f
    Print #f, Format$(Now, "yyyy-mm-dd hh:nn:ss") & "  " & s
    Close #f
    Err.Clear
End Sub
