Attribute VB_Name = "Loader"
' Module: Loader
' ClauseBuddy - загрузчик. Этот небольшой шаблон лежит в папке автозагрузки Word (STARTUP) и почти
' никогда не меняется. Сам ClauseBuddy (ядро) хранится рядом с шаблонами пользователя в файлах
' с версией в имени: ClauseBuddy_Core_<версия>.dotm. При запуске Word загрузчик подключает самую
' новую версию ядра. Обновление = новый файл ядра, без замены файлов, которые держит Word,
' без внешних скриптов и без ожидания закрытия Word (подходит для удалённого рабочего стола).
' Откат: удалить файл новой версии - при следующем запуске подключится предыдущая.
Option Explicit

Public Const LOADER_VERSION As String = "2"
Private Const CORE_PREFIX As String = "ClauseBuddy_Core_"
Private Const CORE_PROJECT As String = "ClauseBuddyCore"
Private Const KEEP_OLD As Long = 1                  ' сколько предыдущих версий ядра хранить

Private loadedCore As String         ' ядро подключено и его макросы выполнились
Private pendingCore As String        ' ядро подключено при запуске Word, макросы ещё недоступны
Private startupTried As Boolean
Private retrying As Boolean
Private retries As Long
Private evts As Object               ' LoaderEvents: события Word для повторной попытки

' При запуске Word подключённое ядро получает макросы и ленту не сразу, а когда Word закончит запуск.
' Поэтому ядро подключается при запуске и остаётся подключённым; его автозапуск выполняет лента ядра
' (onLoad), а загрузчик дополнительно пробует его при первых действиях в Word.
Public Sub AutoExec()
    StartupLoad "AutoExec"
End Sub

Public Sub ClauseBuddyLoaderRibbonLoad(ribbon As Object)
    StartupLoad "лента"
End Sub

Private Sub StartupLoad(ByVal who As String)
    Publish
    WriteLog who & ": Word " & Application.Version & ", загрузчик " & LOADER_VERSION & " " & ThisDocument.FullName
    If loadedCore <> "" Or pendingCore <> "" Or startupTried Then Exit Sub
    startupTried = True
    LoadCore True
    If loadedCore = "" Then
        On Error Resume Next
        Set evts = New LoaderEvents
        WriteLog "повтор при первых действиях в Word" & IIf(Err.Number <> 0, ": ошибка подписки " & Err.Number & " " & Err.Description, "")
        Err.Clear
    End If
End Sub

' Подключить вручную (из окна Immediate проекта ClauseBuddyLoader: Loader.LoadNow)
Public Sub LoadNow()
    If loadedCore <> "" Then Exit Sub
    WriteLog "подключение вручную"
    If pendingCore <> "" Then
        If RunCore(pendingCore, True) Then Exit Sub
    End If
    LoadCore False
End Sub

' Из LoaderEvents: первые действия в Word после запуска
Public Sub RetryLoad()
    If loadedCore <> "" Or retrying Or retries >= 20 Then Exit Sub
    retrying = True
    retries = retries + 1
    If pendingCore <> "" Then
        If Not RunCore(pendingCore, retries Mod 5 = 0) Then
            If retries = 1 Then WriteLog "ядро ещё не готово - жду"
        End If
    Else
        WriteLog "повторная попытка " & retries
        LoadCore True
    End If
    retrying = False
End Sub

' Запустить автозапуск подключённого ядра; reinstall - сначала переподключить надстройку
Private Function RunCore(ByVal path As String, ByVal reinstall As Boolean) As Boolean
    Dim a As Object
    On Error Resume Next
    If reinstall Then
        Set a = FindAddIn(path)
        If Not a Is Nothing Then a.Installed = False: Err.Clear: a.Installed = True
        Err.Clear
    End If
    Application.Run CORE_PROJECT & ".ClauseBuddy.AutoExec"     ' ядро само следит, чтобы не выполниться дважды
    If Err.Number <> 0 Then Err.Clear: Exit Function
    loadedCore = path
    pendingCore = ""
    RunCore = True
    WriteLog "ядро запущено: " & path & IIf(reinstall, " (после переподключения)", "")
End Function

Private Function FindAddIn(ByVal path As String) As Object
    Dim a As Object
    On Error Resume Next
    For Each a In Application.AddIns
        If LCase$(a.Path & "\" & a.Name) = LCase$(path) Then Set FindAddIn = a: Exit Function
    Next a
End Function

' Сведения для ядра: Application.Run не всегда возвращает значения функций, поэтому через реестр
Private Sub Publish()
    On Error Resume Next
    SaveSetting "ClauseBuddy", "Loader", "Version", LOADER_VERSION
    SaveSetting "ClauseBuddy", "Loader", "Path", ThisDocument.FullName
    SaveSetting "ClauseBuddy", "Loader", "CoreDir", CoreDir()
    Err.Clear
End Sub

' Журнал: %LOCALAPPDATA%\ClauseBuddy\loader.log
Private Sub WriteLog(ByVal s As String)
    Dim d As String, f As Integer
    On Error Resume Next
    d = Environ$("LOCALAPPDATA") & "\ClauseBuddy"
    If Dir$(d, vbDirectory) = "" Then MkDir d
    If FileLen(d & "\loader.log") > 200000 Then Kill d & "\loader.log"
    Err.Clear
    f = FreeFile
    Open d & "\loader.log" For Append As #f
    Print #f, Format$(Now, "yyyy-mm-dd hh:nn:ss") & "  " & s
    Close #f
    Err.Clear
End Sub

Public Function LoaderVersion() As String
    LoaderVersion = LOADER_VERSION
End Function

' Путь к этому файлу-загрузчику (его заменяет обновление, если вышел новый загрузчик)
Public Function LoaderPath() As String
    LoaderPath = ThisDocument.FullName
End Function

' Папка ядер: %APPDATA%\Microsoft\Templates - надёжное расположение Word по умолчанию.
' (Папка шаблонов из настроек Word может указывать, например, в OneDrive\Documents - туда не кладём.)
Public Function CoreDir() As String
    CoreDir = Environ$("APPDATA") & "\Microsoft\Templates"
End Function

' Папка ядер загрузчика 1 (папка шаблонов из настроек Word), если отличается от CoreDir
Private Function LegacyDir() As String
    Dim p As String
    On Error Resume Next
    p = Application.Options.DefaultFilePath(2)      ' wdUserTemplatesPath
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    If LCase$(p) <> LCase$(CoreDir()) Then LegacyDir = p
    Err.Clear
End Function

' Полный путь подключённого ядра ("" - не подключено)
Public Function CorePath() As String
    CorePath = loadedCore
End Function

Private Sub LoadCore(ByVal quiet As Boolean)
    Dim dirp As String, names As Collection, i As Long, ok As Boolean
    On Error Resume Next
    dirp = CoreDir()
    Bootstrap dirp
    Set names = SortedCores(dirp)                   ' от новой к старой
    WriteLog "папка ядер " & dirp & ": найдено " & names.Count
    If names.Count = 0 Then
        If quiet Then Exit Sub
        MsgBox "ClauseBuddy: не найден файл ClauseBuddy (" & CORE_PREFIX & "<версия>.dotm) в папке" & vbCrLf & _
               dirp & vbCrLf & vbCrLf & "Скопируйте его туда и перезапустите Word.", vbExclamation, "ClauseBuddy"
        Exit Sub
    End If
    For i = 1 To names.Count
        If TryLoad(dirp & "\" & names(i)) Then ok = True: Exit For
        If pendingCore <> "" Then ok = True: Exit For   ' подключено, макросы появятся после запуска Word
    Next i
    If Not ok Then
        If quiet Then Exit Sub
        MsgBox "ClauseBuddy: не удалось подключить ни одну версию из папки" & vbCrLf & dirp, vbExclamation, "ClauseBuddy"
        Exit Sub
    End If
    ForgetOthers names(i)
    Cleanup dirp, names, i
    RemoveLegacy
End Sub

' Убрать ядра, которые загрузчик 1 положил в папку шаблонов из настроек Word (только файлы ClauseBuddy)
Private Sub RemoveLegacy()
    Dim d As String, f As String, lst As New Collection, x As Variant
    On Error Resume Next
    d = LegacyDir()
    If d = "" Then Exit Sub
    f = Dir$(d & "\" & CORE_PREFIX & "*.dotm", vbNormal Or vbHidden)
    Do While f <> ""
        If VersionOf(f) <> "" Then lst.Add f
        f = Dir$
    Loop
    For Each x In lst
        SetAttr d & "\" & x, vbNormal
        Kill d & "\" & x
        WriteLog "удалено старое расположение ядра: " & d & "\" & x
    Next x
    Err.Clear
End Sub

' Подключить шаблон ядра как глобальную надстройку и запустить его автозапуск.
' True - ядро работает; False и pendingCore = path - подключено, но макросы ещё недоступны (запуск Word).
Private Function TryLoad(ByVal path As String) As Boolean
    Dim a As Object
    On Error Resume Next
    Set a = FindAddIn(path)
    If a Is Nothing Then
        Err.Clear
        Set a = Application.AddIns.Add(FileName:=path, Install:=True)
    ElseIf Not a.Installed Then
        a.Installed = True
    End If
    If Err.Number <> 0 Then WriteLog "AddIns.Add " & path & ": ошибка " & Err.Number & " " & Err.Description: Err.Clear: Exit Function
    If a Is Nothing Then WriteLog "AddIns.Add " & path & ": нет объекта": Exit Function
    If Not a.Installed Then WriteLog "AddIns.Add " & path & ": не установлен": Exit Function
    Err.Clear
    If RunCore(path, False) Then TryLoad = True: Exit Function
    pendingCore = path
    WriteLog "подключено " & path & ", макросы ядра появятся после запуска Word"
End Function

' Убрать из списка надстроек Word прежние версии ядра (иначе список растёт с каждым обновлением)
Private Sub ForgetOthers(ByVal keepName As String)
    Dim a As Object, drop As New Collection, x As Variant
    On Error Resume Next
    For Each a In Application.AddIns
        If LCase$(a.Name) Like LCase$(CORE_PREFIX) & "*.dotm" And LCase$(a.Name) <> LCase$(keepName) Then drop.Add a
    Next a
    For Each x In drop
        x.Installed = False
        x.Delete
    Next x
    Err.Clear
End Sub

' Хранить подключённую версию и KEEP_OLD предыдущих, остальные удалить
Private Sub Cleanup(ByVal dirp As String, ByVal names As Collection, ByVal usedIdx As Long)
    Dim i As Long
    On Error Resume Next
    For i = usedIdx + KEEP_OLD + 1 To names.Count
        SetAttr dirp & "\" & names(i), vbNormal
        Kill dirp & "\" & names(i)
    Next i
    Err.Clear
End Sub

' Первая установка (переход со старой схемы): ядро, скачанное прежним обновлением в папку данных
' ClauseBuddy или в папку обновлений, переносится в папку ядер
Private Sub Bootstrap(ByVal dirp As String)
    Dim srcs As Variant, s As Variant, f As String, n As String
    On Error Resume Next
    If Dir$(dirp & "\" & CORE_PREFIX & "*.dotm", vbNormal Or vbHidden) <> "" Then Exit Sub
    srcs = Array(LegacyDir(), GetSetting("ClauseBuddy", "Settings", "DataFolder", "C:\ClauseBuddy"), _
                 Environ$("LOCALAPPDATA") & "\ClauseBuddy\update", _
                 Environ$("LOCALAPPDATA") & "\ClauseBuddy\update\stage")
    For Each s In srcs
        If Right$(s, 1) = "\" Then s = Left$(s, Len(s) - 1)
        f = ""
        If s <> "" Then f = Dir$(s & "\" & CORE_PREFIX & "*.dotm", vbNormal Or vbHidden)
        Do While f <> ""
            If VersionOf(f) <> "" Then
                n = dirp & "\" & f
                FileCopy s & "\" & f, n
                SetAttr n, vbHidden
            End If
            f = Dir$
        Loop
    Next s
    Err.Clear
End Sub

' Файлы ядра в папке, от самой новой версии к самой старой
Private Function SortedCores(ByVal dirp As String) As Collection
    Dim res As New Collection, f As String, v As String, i As Long, placed As Boolean
    f = Dir$(dirp & "\" & CORE_PREFIX & "*.dotm", vbNormal Or vbHidden Or vbReadOnly)
    Do While f <> ""
        v = VersionOf(f)
        If v <> "" Then
            placed = False
            For i = 1 To res.Count
                If CompareVersions(v, VersionOf(res(i))) > 0 Then res.Add f, Before:=i: placed = True: Exit For
            Next i
            If Not placed Then res.Add f
        End If
        f = Dir$
    Loop
    Set SortedCores = res
End Function

' "ClauseBuddy_Core_1.4.0.dotm" -> "1.4.0" ("" - имя не того вида)
Public Function VersionOf(ByVal fileName As String) As String
    Dim v As String, i As Long, c As String
    If LCase$(Left$(fileName, Len(CORE_PREFIX))) <> LCase$(CORE_PREFIX) Then Exit Function
    If LCase$(Right$(fileName, 5)) <> ".dotm" Then Exit Function
    v = Mid$(fileName, Len(CORE_PREFIX) + 1, Len(fileName) - Len(CORE_PREFIX) - 5)
    If v = "" Then Exit Function
    For i = 1 To Len(v)
        c = Mid$(v, i, 1)
        If Not (c Like "#" Or c = ".") Then Exit Function
    Next i
    VersionOf = v
End Function

Private Function CompareVersions(ByVal a As String, ByVal b As String) As Long
    Dim pa() As String, pb() As String, i As Long, x As Long, y As Long
    pa = Split(a, "."): pb = Split(b, ".")
    For i = 0 To 3
        x = 0: y = 0
        If i <= UBound(pa) Then x = Val(pa(i))
        If i <= UBound(pb) Then y = Val(pb(i))
        If x <> y Then CompareVersions = IIf(x > y, 1, -1): Exit Function
    Next i
End Function
