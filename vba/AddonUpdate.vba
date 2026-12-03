' Module: AddonUpdate
' Обновление ClauseBuddy на всех компьютерах из репозитория GitHub GH_REPO (публичный):
'   dist/manifest.txt   - описание последней версии;
'   dist/vX.Y.Z/<файл>  - файлы этой версии (папка версии не меняется после публикации).
' manifest.txt:
'   version=1.3.1
'   pane=1.2
'   notes=Что нового (\n - перенос строки)
'   loader=1                          (версия загрузчика)
'   file=имя|вид|размер|sha256        (вид: template / page / pane)
' С 1.4.0 ClauseBuddy состоит из загрузчика (ClauseBuddy_Core.dotm в STARTUP, проект ClauseBuddyLoader,
' меняется редко) и ядра ClauseBuddy_Core_<версия>.dotm (этот проект) в папке шаблонов пользователя.
' Ядро в manifest.txt помечено как page (прежние версии кладут его в папку данных, загрузчик забирает
' оттуда при первом запуске); вид template - это загрузчик.
' Файлы читаются с raw.githubusercontent.com (без API GitHub - нет ограничения на число запросов).
'
' Проверка: через 30 с после запуска Word, при открытии библиотеки и раз в CHECK_HOURS часов.
' Обновление (только по кнопке пользователя): файлы скачиваются и сверяются по SHA-256 из manifest.txt;
'   страницы (HTML/JS) заменяются сразу; новое ядро - новым файлом рядом с текущим, подключается при
'   следующем запуске Word (без скриптов и ожидания закрытия Word). Только новый загрузчик ставится
'   по-старому: apply.cmd ждёт закрытия Word этого пользователя. Панель - install\Pane_<версия> + pane_user.reg.
Option Explicit

Public Const ADDON_VERSION As String = "1.4.0"     ' версия этого шаблона (= manifest.txt выпуска)
Public Const GH_REPO As String = "yoda887/ClauseBuddy"

Private Const CHECK_HOURS As Long = 6
Private Const REG_APP As String = "ClauseBuddy"
Private Const REG_UPD As String = "Update"
Private Const STARTUP_MACRO As String = "ClauseBuddyCore.AddonUpdate.StartupCheck"

#If VBA7 Then
Private Declare PtrSafe Function BCryptOpenAlgorithmProvider Lib "bcrypt.dll" (ByRef phAlgorithm As LongPtr, ByVal pszAlgId As LongPtr, ByVal pszImplementation As LongPtr, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function BCryptCloseAlgorithmProvider Lib "bcrypt.dll" (ByVal hAlgorithm As LongPtr, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function BCryptCreateHash Lib "bcrypt.dll" (ByVal hAlgorithm As LongPtr, ByRef phHash As LongPtr, ByVal pbHashObject As LongPtr, ByVal cbHashObject As Long, ByVal pbSecret As LongPtr, ByVal cbSecret As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function BCryptHashData Lib "bcrypt.dll" (ByVal hHash As LongPtr, ByVal pbInput As LongPtr, ByVal cbInput As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function BCryptFinishHash Lib "bcrypt.dll" (ByVal hHash As LongPtr, ByVal pbOutput As LongPtr, ByVal cbOutput As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function BCryptDestroyHash Lib "bcrypt.dll" (ByVal hHash As LongPtr) As Long
#Else
Private Declare Function BCryptOpenAlgorithmProvider Lib "bcrypt.dll" (ByRef phAlgorithm As Long, ByVal pszAlgId As Long, ByVal pszImplementation As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptCloseAlgorithmProvider Lib "bcrypt.dll" (ByVal hAlgorithm As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptCreateHash Lib "bcrypt.dll" (ByVal hAlgorithm As Long, ByRef phHash As Long, ByVal pbHashObject As Long, ByVal cbHashObject As Long, ByVal pbSecret As Long, ByVal cbSecret As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptHashData Lib "bcrypt.dll" (ByVal hHash As Long, ByVal pbInput As Long, ByVal cbInput As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptFinishHash Lib "bcrypt.dll" (ByVal hHash As Long, ByVal pbOutput As Long, ByVal cbOutput As Long, ByVal dwFlags As Long) As Long
Private Declare Function BCryptDestroyHash Lib "bcrypt.dll" (ByVal hHash As Long) As Long
#End If

Private lastCheck As Date
Private haveAvail As Boolean     ' прочитан manifest.txt последней версии
Private avVer As String, avPane As String, avNotes As String, avLoader As String
Private avFiles As Collection    ' Array(имя, вид, размер, sha256)
Private lastStep As String       ' для сообщения об ошибке: на каком шаге
Private busy As Boolean

' ==========================================
' ВЕРСИИ
' ==========================================
' <0 - a старше b, 0 - равны, >0 - a новее b
Public Function CompareVersions(ByVal a As String, ByVal b As String) As Long
    Dim pa() As String, pb() As String, i As Long, n As Long, x As Long, y As Long
    pa = Split(Trim$(a) & ".0.0.0", ".")
    pb = Split(Trim$(b) & ".0.0.0", ".")
    n = 3
    For i = 0 To n
        x = Val(pa(i)): y = Val(pb(i))
        If x <> y Then CompareVersions = IIf(x > y, 1, -1): Exit Function
    Next i
End Function

Private Function PaneVersion() As String
    Dim api As Object
    On Error Resume Next
    Set api = Utils.PaneApi()
    If Not api Is Nothing Then PaneVersion = CStr(api.Version())
    If PaneVersion = "" And Not api Is Nothing Then PaneVersion = "1.0"
    Err.Clear
End Function

Private Function NeedTemplate() As Boolean
    If Not haveAvail Then Exit Function
    NeedTemplate = (CompareVersions(avVer, ADDON_VERSION) > 0)
End Function

' ---- загрузчик (ClauseBuddyLoader в STARTUP) ----
' Версия установленного загрузчика ("" - его нет: ядро запущено по-старому, прямо из STARTUP)
Public Function LoaderVersion() As String
    If Not ViaLoader() Then Exit Function
    LoaderVersion = GetSetting("ClauseBuddy", "Loader", "Version", "")
End Function

' Ядро подключено загрузчиком (лежит не в STARTUP, а в папке ядер)
Private Function ViaLoader() As Boolean
    On Error Resume Next
    ViaLoader = (LCase$(ThisDocument.Path) <> LCase$(Application.StartupPath)) And IsCoreFile(ThisDocument.Name)
    Err.Clear
End Function

' Файл, который заменяет новый загрузчик: сам загрузчик или (без него) это ядро в STARTUP
Private Function LoaderFile() As String
    Dim p As String
    On Error Resume Next
    If ViaLoader() Then p = GetSetting("ClauseBuddy", "Loader", "Path", "")
    If p = "" And ViaLoader() Then p = Application.StartupPath & "\ClauseBuddy_Core.dotm"
    If p = "" Then p = ThisDocument.FullName
    LoaderFile = p
    Err.Clear
End Function

' Папка файлов ядра ClauseBuddy_Core_<версия>.dotm
Public Function CoreDir() As String
    Dim p As String
    On Error Resume Next
    If ViaLoader() Then p = ThisDocument.Path
    If p = "" Then p = GetSetting("ClauseBuddy", "Loader", "CoreDir", "")
    If p = "" Then p = Application.Options.DefaultFilePath(2)     ' wdUserTemplatesPath
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    CoreDir = p
    Err.Clear
End Function

Private Function IsCoreFile(ByVal fileName As String) As Boolean
    IsCoreFile = (LCase$(fileName) Like "clausebuddy_core_*.dotm")
End Function

' Новый загрузчик нужен, если его нет (переход со старой схемы) или вышла его новая версия
Private Function NeedLoader() As Boolean
    Dim cur As String
    If Not haveAvail Then Exit Function
    cur = LoaderVersion()
    If cur = "" Then NeedLoader = True: Exit Function
    If avLoader <> "" Then NeedLoader = (CompareVersions(cur, avLoader) < 0)
End Function

' Панель обновляется, только если она установлена и старше нужной
Private Function NeedPane() As Boolean
    Dim cur As String
    If Not haveAvail Then Exit Function
    If avPane = "" Then Exit Function
    cur = PaneVersion()
    If cur = "" Then Exit Function
    NeedPane = (CompareVersions(cur, avPane) < 0)
End Function

Private Function Snoozed(ByVal ver As String) As Boolean
    Dim s As String, p As Long
    s = GetSetting(REG_APP, REG_UPD, "Snooze", "")
    p = InStr(s, "|")
    If p = 0 Then Exit Function
    If Left$(s, p - 1) <> ver Then Exit Function
    Snoozed = (Now < CDate(Val(Mid$(s, p + 1))))
End Function

Public Sub Snooze(ByVal ver As String)
    SaveSetting REG_APP, REG_UPD, "Snooze", ver & "|" & Replace(CStr(CDbl(Now + 1)), ",", ".")
End Sub

Private Function OfferKey() As String
    If Not haveAvail Then Exit Function
    OfferKey = avVer & "/" & avPane
End Function

' ==========================================
' ПРОВЕРКА
' ==========================================
' Сразу после запуска Word (из AutoExec): через 30 с, когда Word уже открылся
Public Sub ScheduleStartupCheck()
    On Error Resume Next
    Application.OnTime When:=Now + TimeSerial(0, 0, 30), Name:=STARTUP_MACRO
End Sub

Public Sub StartupCheck()
    On Error GoTo Done
    ResumePending
    CheckNow False
    If NeedTemplate() Or NeedPane() Then
        If Snoozed(OfferKey()) Then Exit Sub
        If MsgBox(OfferText() & vbCrLf & vbCrLf & "Обновить сейчас?" & vbCrLf & _
                  "(«Нет» - напомнить завтра; обновить можно и позже: Инструменты > Обновления ClauseBuddy)", _
                  vbYesNo + vbInformation, "ClauseBuddy - доступно обновление") = vbYes Then
            MsgBox ApplyUpdate(), vbInformation, "ClauseBuddy"
        Else
            Snooze OfferKey()
        End If
    End If
Done:
End Sub

' Из фоновой проверки и при открытии библиотеки: не чаще раза в CHECK_HOURS часов
Public Sub Tick()
    If busy Then Exit Sub
    If lastCheck <> 0 And DateDiff("n", lastCheck, Now) < CHECK_HOURS * 60 Then Exit Sub
    CheckNow False
    If (NeedTemplate() Or NeedPane()) And Not Snoozed(OfferKey()) Then Utils.LibraryScript "showUpdate('" & Utils.EscapeJsString(BannerJson(False)) & "');"
End Sub

' Читает meta/addon. Возвращает текст для пользователя
Public Function CheckNow(ByVal interactive As Boolean) As String
    Dim st As Long, data() As Byte, txt As String, lines() As String, i As Long, p() As String
    Dim files As Collection, k As String, v As String, eq As Long
    lastCheck = Now
    If Not HttpGet(BaseUrl() & "manifest.txt", st, data) Then
        CheckNow = "Не удалось проверить обновления: нет связи с github.com"
        Exit Function
    End If
    If st = 404 Then
        haveAvail = False
        CheckNow = "Опубликованных версий пока нет. Установлена версия " & ADDON_VERSION & "."
        Exit Function
    End If
    If st <> 200 Then CheckNow = "Не удалось проверить обновления (HTTP " & st & ").": Exit Function
    txt = Replace(CloudSync.Utf8Text(data), vbCr, "")
    If Left$(txt, 1) = ChrW(&HFEFF) Then txt = Mid$(txt, 2)
    Dim nVer As String, nPane As String, nNotes As String, nLoader As String
    Set files = New Collection
    lines = Split(txt, vbLf)
    For i = 0 To UBound(lines)
        eq = InStr(lines(i), "=")
        If eq > 0 Then
            k = LCase$(Trim$(Left$(lines(i), eq - 1)))
            v = Trim$(Mid$(lines(i), eq + 1))
            Select Case k
                Case "version": nVer = v
                Case "pane": nPane = v
                Case "loader": nLoader = v
                Case "notes": nNotes = Replace(v, "\n", vbLf)
                Case "file"
                    p = Split(v, "|")
                    If UBound(p) >= 3 Then files.Add Array(p(0), p(1), CLng(Val(p(2))), LCase$(p(3)))
            End Select
        End If
    Next i
    If nVer = "" Then
        CheckNow = "manifest.txt последнего выпуска повреждён (нет версии)."
        Exit Function
    End If
    avVer = nVer: avPane = nPane: avNotes = nNotes: avLoader = nLoader
    Set avFiles = files
    haveAvail = True
    If NeedTemplate() Or NeedPane() Then
        CheckNow = OfferText()
    Else
        CheckNow = "Установлена последняя версия ClauseBuddy: " & ADDON_VERSION & _
                   IIf(PaneVersion() <> "", ", панель " & PaneVersion(), "") & "."
    End If
End Function

Private Function BaseUrl() As String
    BaseUrl = "https://raw.githubusercontent.com/" & GH_REPO & "/main/dist/"
End Function

' GET; False - нет связи
Private Function HttpGet(ByVal url As String, ByRef status As Long, ByRef data() As Byte) As Boolean
    Dim x As Object
    On Error GoTo NoNet
    Set x = CreateObject("MSXML2.XMLHTTP.6.0")       ' настройки прокси Windows (как у браузера)
    x.Open "GET", url, False
    x.setRequestHeader "Cache-Control", "no-cache"
    x.setRequestHeader "If-Modified-Since", "Sat, 01 Jan 2000 00:00:00 GMT"
    x.send
    status = x.status
    If status = 200 Then data = x.responseBody
    HttpGet = (status <> 0 And status < 12000)
    Exit Function
NoNet:
    status = 0
End Function

Private Function OfferText() As String
    Dim s As String
    If NeedTemplate() Then
        s = "Доступна новая версия ClauseBuddy: " & avVer & " (у вас " & ADDON_VERSION & ")."
    Else
        s = "Нужно обновить панель ClauseBuddy: " & PaneVersion() & " -> " & avPane & "."
    End If
    If NeedTemplate() And NeedPane() Then s = s & vbCrLf & "Панель тоже обновится: " & PaneVersion() & " -> " & avPane & "."
    If avNotes <> "" Then s = s & vbCrLf & vbCrLf & "Что нового:" & vbCrLf & avNotes
    OfferText = s
End Function

' Для полосы в библиотеке
Public Function BannerJson(ByVal includeCurrent As Boolean) As String
    Dim s As String
    If Not haveAvail Or Not (NeedTemplate() Or NeedPane()) Then
        BannerJson = "{""none"":true,""current"":" & CloudSync.JsonQuote(ADDON_VERSION) & "}"
        Exit Function
    End If
    s = "{""version"":" & CloudSync.JsonQuote(avVer) & _
        ",""current"":" & CloudSync.JsonQuote(ADDON_VERSION) & _
        ",""template"":" & IIf(NeedTemplate(), "true", "false") & _
        ",""pane"":" & IIf(NeedPane(), "true", "false") & _
        ",""paneFrom"":" & CloudSync.JsonQuote(PaneVersion()) & _
        ",""paneTo"":" & CloudSync.JsonQuote(avPane) & _
        ",""key"":" & CloudSync.JsonQuote(OfferKey()) & _
        ",""notes"":" & CloudSync.JsonQuote(avNotes) & "}"
    BannerJson = s
End Function

' Библиотека открылась: показать полосу, если есть непросмотренное обновление
Public Sub SendStatus(ByVal sender As Object)
    On Error Resume Next
    If lastCheck = 0 Or DateDiff("n", lastCheck, Now) >= CHECK_HOURS * 60 Then
        CheckNow False
    End If
    If (NeedTemplate() Or NeedPane()) And Not Snoozed(OfferKey()) Then
        Utils.FrmExec sender, "showUpdate('" & Utils.EscapeJsString(BannerJson(False)) & "');"
    End If
End Sub

' ==========================================
' УСТАНОВКА ОБНОВЛЕНИЯ
' ==========================================
Private Function UpdateDir() As String
    Dim fso As Object, base As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    base = Environ$("LOCALAPPDATA")
    If base = "" Then base = Environ$("TEMP")
    If Not fso.FolderExists(base & "\ClauseBuddy") Then fso.CreateFolder base & "\ClauseBuddy"
    If Not fso.FolderExists(base & "\ClauseBuddy\update") Then fso.CreateFolder base & "\ClauseBuddy\update"
    UpdateDir = base & "\ClauseBuddy\update"
End Function

Public Function ApplyUpdate() As String
    Dim fso As Object, f As Variant, data() As Byte, upd As String, stage As String, paneDir As String
    Dim wantT As Boolean, wantP As Boolean, msg As String, pagesOk As Long, pagesErr As String
    Dim staged As Collection, item As Variant, dest As String, haveTemplate As Boolean, havePane As Boolean
    Dim e As String, fileList As Collection, wantL As Boolean, haveCore As Boolean, coreName As String, coreOk As Boolean, coreErr As String

    If busy Then ApplyUpdate = "Обновление уже выполняется.": Exit Function
    busy = True
    On Error GoTo Failed
    lastStep = "проверка версии"
    Set fso = CreateObject("Scripting.FileSystemObject")
    msg = CheckNow(False)
    If Not haveAvail Then ApplyUpdate = msg: GoTo Finish
    wantT = NeedTemplate()
    wantP = NeedPane()
    wantL = wantT And NeedLoader()
    If Not wantT And Not wantP Then ApplyUpdate = msg: GoTo Finish

    lastStep = "папка обновления"
    upd = UpdateDir()
    stage = upd & "\stage"
    ' панель - в папку данных ClauseBuddy (видимую), не в скрытую папку обновлений:
    ' автоматический запуск установщика из AppData антивирус (Avast) принимал за угрозу
    paneDir = Utils.DataFolder() & "\install\Pane_" & avPane
    If fso.FolderExists(stage) Then fso.DeleteFolder stage, True
    fso.CreateFolder stage
    If wantP Then
        If Not fso.FolderExists(Utils.DataFolder() & "\install") Then fso.CreateFolder Utils.DataFolder() & "\install"
        If Not fso.FolderExists(paneDir) Then fso.CreateFolder paneDir
    End If

    ' 1. Скачать и проверить всё нужное (пока ничего не заменяем)
    Set staged = New Collection
    Application.StatusBar = "ClauseBuddy: загрузка обновления " & avVer & "…"
    Set fileList = avFiles
    For Each f In fileList
        If (f(1) = "page" And wantT) Or (f(1) = "template" And wantL) Or (f(1) = "pane" And wantP) Then
            lastStep = "загрузка " & f(0)
            Application.StatusBar = "ClauseBuddy: загрузка " & f(0) & "…"
            e = Download(f, data)
            If e <> "" Then ApplyUpdate = "Обновление не установлено: " & e: GoTo Finish
            If f(1) = "pane" Then
                WriteBytes paneDir & "\" & f(0), data
                havePane = True
            Else
                WriteBytes stage & "\" & f(0), data
                staged.Add f
                If f(1) = "template" Then haveTemplate = True
                If IsCoreFile(f(0)) Then haveCore = True: coreName = f(0)
            End If
        End If
    Next f
    If wantT And Not haveCore Then ApplyUpdate = "Обновление не установлено: в выпуске нет файла ClauseBuddy_Core_" & avVer & ".dotm.": GoTo Finish
    If wantL And Not haveTemplate Then ApplyUpdate = "Обновление не установлено: в выпуске нет загрузчика ClauseBuddy_Core.dotm.": GoTo Finish
    If wantP And Not fso.FileExists(paneDir & "\ClauseBuddyPane.dll") Then wantP = False
    If wantP Then
        lastStep = "файл регистрации панели"
        WritePaneReg paneDir
    End If

    ' 2. Страницы - сразу в папку ClauseBuddy
    lastStep = "замена страниц"
    For Each item In staged
        If item(1) = "page" And Not IsCoreFile(item(0)) Then
            dest = Utils.TemplatePath(item(0))
            On Error Resume Next
            fso.CopyFile stage & "\" & item(0), dest, True
            If Err.Number <> 0 Then
                pagesErr = pagesErr & vbCrLf & "  " & item(0) & ": " & Err.Description
            Else
                pagesOk = pagesOk + 1
            End If
            Err.Clear
            On Error GoTo Failed
        End If
    Next item
    Utils.ResetPageCache

    ' 3. Ядро - новым файлом рядом с текущим: Word подключит его при следующем запуске
    lastStep = "файл новой версии"
    If wantT Then
        dest = CoreDir() & "\" & coreName
        On Error Resume Next
        If Len(Dir$(dest, vbNormal Or vbHidden)) > 0 Then SetAttr dest, vbNormal
        Err.Clear
        fso.CopyFile stage & "\" & coreName, dest, True
        If Err.Number <> 0 Then
            coreErr = Err.Description
        Else
            SetAttr dest, vbHidden          ' не показывать среди личных шаблонов в "Создать"
            coreOk = True
        End If
        Err.Clear
        On Error GoTo Failed
    End If

    ' 4. Загрузчик (редко: переход со старой схемы или его новая версия) - после закрытия Word
    If wantL Then
        lastStep = "подготовка загрузчика"
        fso.CopyFile stage & "\ClauseBuddy_Core.dotm", upd & "\ClauseBuddy_Core.dotm", True
        CloudSync.WriteTextUtf8 upd & "\pending.txt", "loader=" & IIf(avLoader = "", "1", avLoader) & vbCrLf & LoaderFile()
        lastStep = "скрипт установки"
        WriteApplyScript upd, LoaderFile()
        lastStep = "запуск скрипта"
        On Error Resume Next
        Shell "cmd.exe /c """ & upd & "\apply.cmd""", vbHide
        Err.Clear
        On Error GoTo Failed
    End If

    msg = "Обновление " & avVer & " загружено и проверено."
    If pagesOk > 0 Then msg = msg & vbCrLf & "Страницы ClauseBuddy обновлены (" & pagesOk & ")."
    If pagesErr <> "" Then msg = msg & vbCrLf & "Не удалось заменить страницы (нет прав на папку " & Utils.DataFolder() & "?):" & pagesErr
    If wantT And coreOk And Not wantL Then msg = msg & vbCrLf & vbCrLf & "Перезапустите Word - откроется версия " & avVer & "."
    If wantT And coreOk And wantL Then msg = msg & vbCrLf & vbCrLf & "Закройте Word: при следующем запуске будет версия " & avVer & "." & vbCrLf & _
        "(Один раз ставится загрузчик ClauseBuddy. Если Word открыт на удалённом рабочем столе или запуск скриптов запрещён, " & _
        "закройте Word и замените вручную " & LoaderFile() & " файлом " & upd & "\ClauseBuddy_Core.dotm.)"
    If wantT And Not coreOk Then msg = msg & vbCrLf & vbCrLf & "Не удалось сохранить новую версию в папку " & CoreDir() & ": " & coreErr
    If wantP Then
        msg = msg & vbCrLf & vbCrLf & "Новая панель " & avPane & " скачана в папку:" & vbCrLf & "  " & paneDir & vbCrLf & _
              "Закройте Word и дважды щёлкните в этой папке файл pane_user.reg (права администратора не нужны). " & _
              "Папку после этого не удаляйте - Word загружает панель из неё."
        On Error Resume Next
        Shell "explorer.exe """ & paneDir & """", vbNormalFocus
        On Error GoTo Failed
    End If
    ApplyUpdate = msg
    Snooze OfferKey()                 ' не напоминать до перезапуска
    GoTo Finish
Failed:
    ApplyUpdate = "Ошибка обновления (" & lastStep & ", код " & Err.Number & "): " & Err.Description
Finish:
    Application.StatusBar = ""
    busy = False
End Function

' Файл регистрации панели только для текущего пользователя (HKCU, без прав администратора)
Private Sub WritePaneReg(ByVal paneDir As String)
    Dim asm As String, cb As String, s As String, i As Long, guid As Variant, cls As Variant, prog As Variant
    Dim base As String, vals As String, st As Object
    asm = "ClauseBuddyPane, Version=" & avPane & ".0.0, Culture=neutral, PublicKeyToken=null"
    cb = "file:///" & Replace(paneDir, "\", "/") & "/ClauseBuddyPane.dll"
    guid = Array("{D08B3022-3BA9-48BC-9DCE-9D6EA74FC80F}", "{AAD10F05-4D2A-4331-A36D-14F61B89E10A}")
    cls = Array("ClauseBuddyPane.Connect", "ClauseBuddyPane.PaneControl")
    prog = Array("ClauseBuddy.Pane", "ClauseBuddy.PaneControl")
    s = "Windows Registry Editor Version 5.00" & vbCrLf & vbCrLf & _
        "; ClauseBuddy Pane " & avPane & " - регистрация для текущего пользователя (без прав администратора)" & vbCrLf & vbCrLf
    For i = 0 To 1
        base = "[HKEY_CURRENT_USER\Software\Classes\CLSID\" & guid(i)
        vals = """Class""=""" & cls(i) & """" & vbCrLf & _
               """Assembly""=""" & asm & """" & vbCrLf & _
               """RuntimeVersion""=""v4.0.30319""" & vbCrLf & _
               """CodeBase""=""" & cb & """" & vbCrLf
        s = s & base & "]" & vbCrLf & "@=""" & cls(i) & """" & vbCrLf & vbCrLf & _
            base & "\ProgId]" & vbCrLf & "@=""" & prog(i) & """" & vbCrLf & vbCrLf & _
            base & "\InprocServer32]" & vbCrLf & "@=""mscoree.dll""" & vbCrLf & """ThreadingModel""=""Both""" & vbCrLf & vals & vbCrLf & _
            base & "\InprocServer32\" & avPane & ".0.0]" & vbCrLf & vals & vbCrLf & _
            "[HKEY_CURRENT_USER\Software\Classes\" & prog(i) & "]" & vbCrLf & "@=""" & cls(i) & """" & vbCrLf & vbCrLf & _
            "[HKEY_CURRENT_USER\Software\Classes\" & prog(i) & "\CLSID]" & vbCrLf & "@=""" & guid(i) & """" & vbCrLf & vbCrLf
    Next i
    ' Word отключает надстройку после неудачной загрузки - вернуть "загружать при запуске"
    s = s & "[HKEY_CURRENT_USER\Software\Microsoft\Office\Word\Addins\ClauseBuddy.Pane]" & vbCrLf & _
        """FriendlyName""=""ClauseBuddy Pane""" & vbCrLf & """LoadBehavior""=dword:00000003" & vbCrLf
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "unicode": st.Open
    st.WriteText s
    st.SaveToFile paneDir & "\pane_user.reg", 2
    st.Close
End Sub

' f = Array(имя, вид, размер, sha256). "" - успешно
Private Function Download(ByVal f As Variant, ByRef data() As Byte) As String
    Dim st As Long
    If Not HttpGet(BaseUrl() & "v" & avVer & "/" & f(0), st, data) Then
        Download = f(0) & ": нет связи с github.com": Exit Function
    End If
    If st <> 200 Then Download = f(0) & ": HTTP " & st: Exit Function
    If ByteCount(data) <> f(2) Then Download = f(0) & ": размер не совпадает": Exit Function
    If Sha256Hex(data) <> f(3) Then Download = f(0) & ": контрольная сумма SHA-256 не совпадает": Exit Function
End Function

' Ждёт закрытия Word, ставит шаблон, затем запускает установку панели с правами администратора
' Ждёт, пока закроется Word ЭТОГО пользователя (на сервере у других свои Word), и ставит загрузчик
Private Sub WriteApplyScript(ByVal upd As String, ByVal dst As String)
    Dim s As String, src As String
    src = upd & "\ClauseBuddy_Core.dotm"
    s = "@echo off" & vbCrLf & "chcp 65001 >nul" & vbCrLf & _
        "set ""LOG=" & upd & "\apply.log""" & vbCrLf & _
        "echo %date% %time% ждём закрытия Word >> ""%LOG%""" & vbCrLf & _
        "set /a n=0" & vbCrLf & _
        ":wait" & vbCrLf & _
        "tasklist /FI ""IMAGENAME eq WINWORD.EXE"" /FI ""USERNAME eq %USERDOMAIN%\%USERNAME%"" 2>nul | find /I ""WINWORD.EXE"" >nul" & vbCrLf & _
        "if errorlevel 1 goto go" & vbCrLf & _
        "set /a n+=1" & vbCrLf & _
        "if %n% GEQ 8640 exit /b 1" & vbCrLf & _
        "ping -n 6 127.0.0.1 >nul" & vbCrLf & _
        "goto wait" & vbCrLf & _
        ":go" & vbCrLf & _
        "ping -n 3 127.0.0.1 >nul" & vbCrLf & _
        "if exist """ & src & """ (" & vbCrLf & _
        "  copy /Y """ & src & """ """ & dst & """ >nul" & vbCrLf & _
        "  if errorlevel 1 (echo загрузчик не заменён: нет доступа к """ & dst & """ >> ""%LOG%"") else (del """ & src & """ & del """ & upd & "\pending.txt"" & echo загрузчик установлен >> ""%LOG%"")" & vbCrLf & _
        ")" & vbCrLf
    CloudSync.WriteTextUtf8 upd & "\apply.cmd", s
End Sub

' Скачанный шаблон ещё не поставлен (Word не закрывали или нет доступа): напомнить и снова ждать
' Скачанный загрузчик ещё не поставлен (Word не закрывали или нет доступа): напомнить и снова ждать
Private Sub ResumePending()
    Dim fso As Object, upd As String, txt As String, ver As String, dst As String, parts() As String
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    upd = UpdateDir()
    If Not fso.FileExists(upd & "\pending.txt") Then Exit Sub
    txt = Replace(CloudSync.ReadTextUtf8(upd & "\pending.txt"), vbCr, "")
    parts = Split(txt & vbLf & vbLf, vbLf)
    ver = Trim$(parts(0))
    If LCase$(Left$(ver, 7)) = "loader=" Then
        ' загрузчик: уже стоит нужной версии - убрать метку
        If LoaderVersion() <> "" And CompareVersions(LoaderVersion(), Mid$(ver, 8)) >= 0 Then
            Kill upd & "\pending.txt"
            Kill upd & "\ClauseBuddy_Core.dotm"
            Exit Sub
        End If
        dst = Trim$(parts(1))
        If dst = "" Then dst = LoaderFile()
    Else
        ' метка прежних версий (замена всего шаблона)
        If CompareVersions(ver, ADDON_VERSION) <= 0 Or LoaderVersion() <> "" Then
            Kill upd & "\pending.txt"
            Kill upd & "\ClauseBuddy_Core.dotm"
            Exit Sub
        End If
        dst = LoaderFile()
    End If
    If Not fso.FileExists(upd & "\ClauseBuddy_Core.dotm") Then Kill upd & "\pending.txt": Exit Sub
    WriteApplyScript upd, dst
    Shell "cmd.exe /c """ & upd & "\apply.cmd""", vbHide
    MsgBox "Обновление ClauseBuddy загружено, но загрузчик ещё не заменён." & vbCrLf & _
           "Закройте Word полностью - он установится автоматически." & vbCrLf & vbCrLf & _
           "Если Word открыт на удалённом рабочем столе, запуск скриптов запрещён или сообщение повторяется, " & _
           "закройте Word и замените вручную файл" & vbCrLf & dst & vbCrLf & "файлом " & upd & "\ClauseBuddy_Core.dotm (журнал: apply.log).", vbExclamation, "ClauseBuddy"
End Sub

' ==========================================
' ФАЙЛЫ И SHA-256 (Windows CNG, bcrypt.dll)
' ==========================================
Private Function ByteCount(ByRef b() As Byte) As Long
    On Error Resume Next
    ByteCount = UBound(b) - LBound(b) + 1
    If Err.Number <> 0 Then ByteCount = 0
    Err.Clear
End Function

Private Sub WriteBytes(ByVal path As String, ByRef b() As Byte)
    Dim f As Integer
    On Error Resume Next
    Kill path
    On Error GoTo 0
    f = FreeFile
    Open path For Binary Access Write As #f
    If ByteCount(b) > 0 Then Put #f, , b
    Close #f
End Sub

Public Function Sha256Hex(ByRef b() As Byte) As String
#If VBA7 Then
    Dim hAlg As LongPtr, hHash As LongPtr
#Else
    Dim hAlg As Long, hHash As Long
#End If
    Dim alg As String, out(0 To 31) As Byte, i As Long, s As String, n As Long
    alg = "SHA256"
    If BCryptOpenAlgorithmProvider(hAlg, StrPtr(alg), 0, 0) <> 0 Then Exit Function
    If BCryptCreateHash(hAlg, hHash, 0, 0, 0, 0, 0) = 0 Then
        n = ByteCount(b)
        If n > 0 Then BCryptHashData hHash, VarPtr(b(LBound(b))), n, 0
        If BCryptFinishHash(hHash, VarPtr(out(0)), 32, 0) = 0 Then
            For i = 0 To 31
                s = s & Right$("0" & LCase$(Hex$(out(i))), 2)
            Next i
        End If
        BCryptDestroyHash hHash
    End If
    BCryptCloseAlgorithmProvider hAlg, 0
    Sha256Hex = s
End Function
