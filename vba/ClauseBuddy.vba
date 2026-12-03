' Module: ClauseBuddy
' Точки входа (макросы для кнопок ленты / панели быстрого доступа)
Option Explicit

' Новый пункт из выделенного текста (или абзаца с курсором) - в редакторе ClauseBuddy
Public Sub OpenClauseAddForm()
    Utils.AddClauseFromSelection
End Sub

' ---------- Работа с договором (можно вынести кнопками на ленту / панель быстрого доступа) ----------
' Пункты базы, похожие на выделенный в договоре текст (также в контекстном меню)
Public Sub FindSimilarInClauseBuddy()
    Utils.OpenTool "similar"
End Sub

' Все поля [..] договора: заполнить разом, снять подсветку
Public Sub OpenDocumentFields()
    Utils.OpenTool "fields"
End Sub

' Пункты договора из базы: изменены ли, есть ли новая редакция
Public Sub CheckContractClauses()
    Utils.OpenTool "check"
End Sub

' Выполняется Word при загрузке надстройки: пункт "Добавить в ClauseBuddy" в контекстном меню
' Лента ClauseBuddy загружена - надёжная точка запуска: автозапуск (AutoExec) ядра, подключённого
' загрузчиком при старте Word, может не выполниться
Public Sub ClauseBuddyRibbonLoad(ribbon As Object)
    AutoExec
End Sub

Public Sub AutoExec()
    Static done As Boolean                ' загрузчик вызывает явно; Word может вызвать и сам
    If done Then Exit Sub
    done = True
    Utils.HookAppEvents
    Utils.InstallContextMenu
    AddonUpdate.ScheduleStartupCheck      ' проверка обновлений через 30 с после запуска
End Sub

Public Sub OpenClauseSearchForm()
    If Not Utils.ValidateDatabase() Then Exit Sub
    ' Панель справа (надстройка ClauseBuddy Pane), иначе - прежнее окно
    If Utils.ShowLibraryPane("search") Then Exit Sub
    ContractForm_SearchByKeyword.Show
End Sub

Public Sub OpenClauseBrowseFolderForm()
    If Not Utils.ValidateDatabase() Then Exit Sub
    If Utils.ShowLibraryPane("browse") Then Exit Sub
    ' Без панели: как раньше - панель тезауруса освобождает место справа от документа
    Application.CommandBars.ExecuteMso "Thesaurus"
    ContractForm_BrowseFolder.Show
End Sub

' Кнопки вкладки ClauseBuddy на ленте (customUI в шаблоне): одна процедура для всех кнопок
Public Sub ClauseBuddyRibbonClick(control As Object)
    Select Case control.Id
        Case "cbSearch": OpenClauseSearchForm
        Case "cbBrowse": OpenClauseBrowseFolderForm
        Case "cbAdd": OpenClauseAddForm
        Case "cbSimilar": FindSimilarInClauseBuddy
        Case "cbCheck": CheckContractClauses
        Case "cbFields": OpenDocumentFields
        Case "cbConnect": Utils.OpenTool "cloud"
        Case "cbFolder": ClauseBuddySettings
    End Select
End Sub

' Выбор папки ClauseBuddy (clauses.xml и HTML-шаблоны). Путь хранится в реестре пользователя.
Public Sub ClauseBuddySettings()
    MsgBox "Текущая папка ClauseBuddy:" & vbCrLf & Utils.DataFolder(), vbInformation, "ClauseBuddy"
    If Utils.ChooseDataFolder() Then
        MsgBox "Папка сохранена:" & vbCrLf & Utils.DataFolder(), vbInformation, "ClauseBuddy"
    End If
End Sub

' ==========================================
' Для панели ClauseBuddy Pane (вызываются из надстройки через Application.Run)
' ==========================================
Public Function PanePageUrl() As String
    PanePageUrl = Utils.PageUrl(Utils.TEMPLATE_BROWSE)
End Function

Public Function PaneLibraryJson() As String
    If Not Utils.GetRepository().IsReady() Then Exit Function
    Utils.StartBackgroundTick             ' синхронизация с базой и проверка обновлений, пока открыта панель
    Utils.HookAppEvents
    PaneLibraryJson = Utils.GetRepository().GetLibraryJson()
End Function

' Команды страниц редактора и вставки в панели (ClauseBuddy Pane 1.2+): kind = edit / insert
Public Sub PanePageCommand(ByVal kind As String, ByVal command As String, ByVal argument As String)
    Select Case LCase$(kind)
        Case "edit"
            If Not Utils.PaneEditor Is Nothing Then Utils.PaneEditor.PageCommand LCase$(command), argument
        Case "insert"
            Utils.InsertPageCommand LCase$(command), argument
    End Select
End Sub

Public Sub PaneCommand(ByVal command As String, ByVal argument As String)
    Dim api As Object
    ' Панель 1.1+ принимает ответ (Exec/PageValue) - передаём её как окно-отправителя
    Set api = Utils.PaneApi()
    If Not api Is Nothing Then
        On Error Resume Next
        If Val(api.Version()) < 1.1 Then Set api = Nothing
        On Error GoTo 0
    End If
    Utils.HandleLibraryCommand LCase$(command), argument, api
    Utils.StartBackgroundTick
End Sub
