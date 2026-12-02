' UserForm: ContractForm_ClauseEdit
' Редактирование пункта (edit_temp.html)
Option Explicit

Public clauseId As String

' Новый пункт из выделения в документе (Utils.AddClauseFromSelection)
Private isNew As Boolean
Private importXml As String
Private importInfo As String
Private pageReady As Boolean
Private lastDraftSig As String       ' что уже записано в черновик
Private inPane As Boolean            ' страница показана в панели справа (ClauseBuddy Pane 1.2+), форма скрыта

' ==========================================
' 1. ИНИЦИАЛИЗАЦИЯ
' ==========================================
' Открыть в панели справа вместо окна (вызывается до InitializeForm)
' Встроенный браузер формы - по имени, без раннего связывания: на компьютере, где элемент
' WebBrowser (Shell.Explorer) не загружается, ссылка Me.WebBrowser1 давала ошибку компиляции
' всего модуля ("Method or data member not found") и ломала и панель справа
Private Function Wb() As Object
    On Error Resume Next
    Set Wb = Me.Controls("WebBrowser1").Object
    If Wb Is Nothing Then Set Wb = Me.Controls("WebBrowser1")
    Err.Clear
End Function

Public Sub UsePane()
    inPane = True
End Sub

' Страница редактора: в панели или в окне формы
Private Function PageDoc() As Object
    On Error Resume Next
    If inPane Then
        Set PageDoc = Utils.PaneApi().PageDocument("edit")
    Else
        Set PageDoc = Wb().Document
    End If
    Err.Clear
End Function

Public Sub InitializeForm(ByVal id As String)
    If inPane Then
        Utils.StartBackgroundTick
        clauseId = id
        pageReady = False
        Utils.PaneApi().OpenPage "edit", Utils.PageUrl(Utils.TEMPLATE_EDIT), "ClauseBuddy - пункт", Utils.PagePaneWidth("edit")
        Exit Sub
    End If
    Utils.WidenForm Me, 1.1
    Me.Caption = "ClauseBuddy"
    Utils.FillFormWithBrowser Me
    Utils.StartBackgroundTick          ' черновики несохранённых правок
    clauseId = id
    On Error Resume Next
    Wb().Navigate Utils.PageUrl(Utils.TEMPLATE_EDIT)
    If Err.Number <> 0 Then
        MsgBox "Не удалось загрузить шаблон редактора: " & Utils.TemplatePath(Utils.TEMPLATE_EDIT), vbCritical, "ClauseBuddy"
    End If
    On Error GoTo 0
End Sub

Public Sub InitializeNewFromWord(ByVal wordXml As String, ByVal paraInfo As String)
    isNew = True
    importXml = wordXml
    importInfo = paraInfo
    InitializeForm ""
End Sub

Private Sub UserForm_Activate()
    Utils.FillFormWithBrowser Me
    Utils.RoundFormCorners Me
End Sub

Private Sub UserForm_Resize()
    Utils.FillFormWithBrowser Me
End Sub


' ==========================================
' 2. ЗАПОЛНЕНИЕ ФОРМЫ ПОСЛЕ ЗАГРУЗКИ ШАБЛОНА
' ==========================================
Private Sub WebBrowser1_DocumentComplete(ByVal pDisp As Object, URL As Variant)
    If Not pDisp Is Wb().Application Then Exit Sub
    OnPageReady
End Sub

' Страница загружена (в окне - из DocumentComplete, в панели - команда pageready)
Public Sub OnPageReady()
    Dim repo As XmlRepository
    Dim myClause As ClauseModel

    If pageReady Then Exit Sub
    pageReady = True

    Set repo = Utils.GetRepository()
    If Not repo.IsReady() Then Exit Sub

    If isNew Then
        Set myClause = New ClauseModel
        myClause.folderId = LastUsedFolder(repo)      ' новый пункт - в папку, куда сохраняли последний раз
    Else
        Set myClause = repo.GetClauseById(clauseId)
    End If
    If myClause Is Nothing Then
        MsgBox "Пункт не найден в базе (возможно, его удалили).", vbExclamation, "ClauseBuddy"
        CloseEditor
        Exit Sub
    End If

    FillPage myClause

    ' Новый пункт: текст из документа переводится в синтаксис ClauseBuddy на странице
    If isNew Then
        RunScript "setNewMode();"
        If importXml <> "" Then
            RunScript "importFromWord('" & Utils.EscapeJsString(importXml) & "','" & Utils.EscapeJsString(importInfo) & "');"
        End If
        importXml = ""
    End If

    ' Показать английские поля, если есть текст; перерисовать подложку и высоту полей
    RunScript "initEnglishFields();"
    RunScript "refreshEditors();"

    ' Черновик, оставшийся после случайного закрытия или сбоя Word
    If Not isNew Then OfferDraft myClause
End Sub

Private Function LastUsedFolder(ByVal repo As XmlRepository) As String
    Dim parts() As String
    Dim i As Long
    parts = Split(Utils.RecentFolders(), ",")
    For i = LBound(parts) To UBound(parts)
        If parts(i) <> "" Then
            If repo.GetFolderName(parts(i)) <> "" Then LastUsedFolder = parts(i): Exit Function
        End If
    Next i
End Function

' Значения пункта -> поля страницы
Private Sub FillPage(ByVal m As ClauseModel)
    Dim repo As XmlRepository
    Dim doc As Object

    Set repo = Utils.GetRepository()
    Set doc = PageDoc()

    ' Папки: путь, недавние папки, выбор
    SetFolders m.folderId

    ' Поля
    doc.getElementById("clauseNameUK").Value = m.Name
    doc.getElementById("titleRu").Value = m.TitleRu
    doc.getElementById("contentRu").Value = m.ContentRu
    doc.getElementById("titleEn").Value = m.TitleEn
    doc.getElementById("contentEn").Value = m.ContentEn
    RunScript "setFavoriteState('" & IIf(m.IsFavorite, "1", "0") & "');"

    ' Augment clause и атрибуты
    doc.getElementById("keywords").Value = m.Keywords
    doc.getElementById("description").Value = m.Description
    doc.getElementById("comments").Value = m.Comments
    RunScript "initAugment();"
    RunScript "setAttributeDefs('" & Utils.EscapeJsString(repo.GetAttributeDefsJson()) & "');"
    RunScript "setAttributes('" & Utils.EscapeJsString(m.AttrsText) & "');"
End Sub

' Есть черновик с несохранёнными правками - предложить восстановить
Private Sub OfferDraft(ByVal saved As ClauseModel)
    Dim d As ClauseModel
    Set d = Utils.LoadDraft(clauseId)
    If d Is Nothing Then Exit Sub
    If Utils.ClauseSignature(d) = Utils.ClauseSignature(saved) Then
        Utils.DeleteDraft clauseId           ' совпадает с сохранённым - не нужен
        Exit Sub
    End If
    If MsgBox("Найден несохранённый черновик этого пункта (" & Format$(Utils.DraftTime(clauseId), "dd.mm.yyyy hh:nn") & ")." & vbCrLf & _
              "Восстановить его?" & vbCrLf & vbCrLf & _
              "Нет - открыть пункт в сохранённом виде (черновик будет удалён).", _
              vbYesNo + vbQuestion, "ClauseBuddy") = vbYes Then
        ' папку из черновика могли удалить - тогда оставляем сохранённую
        If Utils.GetRepository().GetFolderName(d.folderId) = "" Then d.folderId = saved.folderId
        FillPage d
        RunScript "draftRestored();"
        lastDraftSig = Utils.ClauseSignature(d)
    Else
        Utils.DeleteDraft clauseId
    End If
End Sub

' Вызывается фоновой проверкой (Utils.BackgroundTick) раз в 3 секунды
Public Sub DraftTick()
    Dim m As ClauseModel
    Dim sig As String
    On Error Resume Next
    If isNew Or Not pageReady Then Exit Sub
    If Not IsDirty() Then Exit Sub
    Set m = ModelFromPage()
    If m Is Nothing Then Exit Sub
    sig = Utils.ClauseSignature(m)
    If sig = lastDraftSig Then Exit Sub
    If Utils.SaveDraft(clauseId, m) Then lastDraftSig = sig
End Sub

' Поля страницы -> модель пункта (без проверок)
Private Function ModelFromPage() As ClauseModel
    Dim doc As Object
    Dim m As ClauseModel
    On Error GoTo Fail
    Set doc = PageDoc()
    Set m = New ClauseModel
    m.id = clauseId
    m.Name = doc.getElementById("clauseNameUK").Value
    m.IsFavorite = (doc.getElementById("isFavorite").Value = "1")
    m.TitleRu = doc.getElementById("titleRu").Value
    m.TitleEn = doc.getElementById("titleEn").Value
    m.ContentRu = doc.getElementById("contentRu").Value
    m.ContentEn = doc.getElementById("contentEn").Value
    m.folderId = doc.getElementById("selectedFolderId").Value
    m.Keywords = Trim$(doc.getElementById("keywords").Value)
    m.Description = doc.getElementById("description").Value
    m.Comments = doc.getElementById("comments").Value
    m.AttrsText = doc.getElementById("attrsValue").Value
    Set ModelFromPage = m
    Exit Function
Fail:
    Set ModelFromPage = Nothing
End Function

' Список папок (с числом пунктов), выбранная папка и недавние папки -> раздел Location
Private Sub SetFolders(ByVal selectedId As String)
    RunScript "setFolders('" & Utils.EscapeJsString(Utils.GetRepository().GetFoldersJson()) & "','" & _
        Utils.EscapeJsString(selectedId) & "','" & Utils.EscapeJsString(Utils.RecentFolders()) & "');"
End Sub

Private Function SelectedFolderOnPage() As String
    On Error Resume Next
    SelectedFolderOnPage = PageDoc().getElementById("selectedFolderId").Value
    Err.Clear
End Function

Private Sub RunScript(ByVal js As String)
    On Error Resume Next
    Dim doc As Object, msg As String, v As Variant
    Set doc = PageDoc()
    If doc Is Nothing Then Exit Sub
    ' ошибка внутри страницы - текстом в журнал (Immediate), а не "Ошибка 80020101"
    doc.parentWindow.execScript "try{" & js & vbLf & "}catch(e){document.body.setAttribute('data-cberr',String(e&&e.message||e))}", "JavaScript"
    If Err.Number <> 0 Then
        msg = Err.Description
    Else
        v = doc.body.getAttribute("data-cberr")
        If Not IsNull(v) Then msg = CStr(v)
        If Len(msg) > 0 Then doc.body.removeAttribute "data-cberr"
    End If
    If Len(msg) > 0 Then Debug.Print "ClauseBuddy JS (" & Left$(js, 80) & "): " & msg
    Err.Clear
End Sub

' ==========================================
' 3. КОМАНДЫ ИЗ HTML (vba:save, vba:cancel, ...)
' ==========================================
Private Sub WebBrowser1_BeforeNavigate2(ByVal pDisp As Object, URL As Variant, Flags As Variant, _
    TargetFrameName As Variant, PostData As Variant, Headers As Variant, Cancel As Boolean)

    Dim urlString As String, command As String

    urlString = CStr(URL)
    If LCase$(Left$(urlString, 4)) <> "vba:" Then Exit Sub
    Cancel = True

    command = LCase$(Mid$(urlString, 5))
    If InStr(command, ":") > 0 Then command = Left$(command, InStr(command, ":") - 1)
    PageCommand command, ""
End Sub

' Команды страницы (из окна или из панели через ClauseBuddy.PanePageCommand)
Public Sub PageCommand(ByVal command As String, ByVal argument As String)
    Dim targetFolderId As String, newFolderName As String, newId As String
    Dim repo As XmlRepository

    command = LCase$(command)
    If command = "pageready" Then OnPageReady: Exit Sub
    Set repo = Utils.GetRepository()

    Select Case command
        Case "save"
            If SaveFromHtml() Then CloseEditor

        Case "cancel"
            If ConfirmClose() Then CloseEditor

        Case "delete"
            If isNew Then Exit Sub
            If MsgBox("Удалить пункт '" & PageDoc().getElementById("clauseNameUK").Value & "' из базы?" & vbCrLf & _
                      "Отменить удаление будет нельзя (останется только в резервной копии).", _
                      vbYesNo + vbExclamation + vbDefaultButton2, "Удаление пункта") <> vbYes Then Exit Sub
            If repo.DeleteClause(clauseId) Then
                Utils.DeleteDraft clauseId
                Utils.NotifyDataChanged
                CloseEditor
            End If

        Case "adddef"
            Dim defName As String, defType As String
            defName = Trim$(PageDoc().getElementById("newAttrName").Value)
            defType = PageDoc().getElementById("newAttrType").Value
            If defName = "" Then Exit Sub
            If repo.AddAttributeDef(defName, defType) Then
                RunScript "attrDefCreated('" & Utils.EscapeJsString(repo.GetAttributeDefsJson()) & "');"
                Utils.NotifyDataChanged
            End If

        Case "addchildfolder"
            targetFolderId = PageDoc().getElementById("actionFolderId").Value
            newFolderName = InputBox("Название новой подпапки в папке '" & repo.GetFolderName(targetFolderId) & "':", "Новая папка", "Новая папка")
            If Trim$(newFolderName) = "" Then Exit Sub
            newId = repo.AddFolder(targetFolderId, newFolderName)
            If newId <> "" Then
                SetFolders newId                  ' новая папка сразу выбрана для пункта
                RunScript "updateDirty();"
                Utils.NotifyDataChanged
            End If

        Case "renamefolder"
            targetFolderId = PageDoc().getElementById("actionFolderId").Value
            newFolderName = InputBox("Новое название папки:", "Переименовать папку", repo.GetFolderName(targetFolderId))
            If Trim$(newFolderName) = "" Then Exit Sub
            If repo.RenameFolder(targetFolderId, newFolderName) Then
                SetFolders SelectedFolderOnPage()
                Utils.NotifyDataChanged
            End If

        Case "deletefolder"
            targetFolderId = PageDoc().getElementById("actionFolderId").Value
            If repo.DeleteFolder(targetFolderId) Then
                ' Если удалили папку текущего пункта - пункт тоже удалён
                If Not isNew Then
                    If repo.GetClauseById(clauseId) Is Nothing Then
                        MsgBox "Пункт был в удалённой папке и удалён вместе с ней.", vbInformation, "ClauseBuddy"
                        Utils.NotifyDataChanged
                        CloseEditor
                        Exit Sub
                    End If
                End If
                SetFolders SelectedFolderOnPage()     ' если выбранной папки больше нет - путь станет "Выберите папку"
                RunScript "updateDirty();"
                Utils.NotifyDataChanged
            End If

        Case Else
            Debug.Print "ClauseBuddy: неизвестная команда формы редактирования: " & command
    End Select
End Sub

' ==========================================
' 4. ЗАКРЫТИЕ И СОХРАНЕНИЕ
' ==========================================
' Закрыть редактор (в панели - вернуть библиотеку)
Private Sub CloseEditor()
    If inPane Then
        On Error Resume Next
        Utils.PaneApi().ClosePage "edit"
        If Utils.PaneEditor Is Me Then Set Utils.PaneEditor = Nothing
        Err.Clear
        On Error GoTo 0
    End If
    Unload Me
End Sub

' Открывается другой пункт в панели: этот закрыть (с вопросом о несохранённых изменениях)
Public Function CloseFromPane() As Boolean
    If Not pageReady Then
        CloseEditor
        CloseFromPane = True
    ElseIf ConfirmClose() Then
        CloseEditor
        CloseFromPane = True
    End If
End Function

' Крестик окна: спросить о несохранённых изменениях
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        If Not ConfirmClose() Then Cancel = True
    End If
End Sub

' True - можно закрывать (сохранено, изменений нет или пользователь отказался от них)
Private Function ConfirmClose() As Boolean
    Dim answer As VbMsgBoxResult
    If Not IsDirty() Then
        ConfirmClose = True
        Exit Function
    End If
    answer = MsgBox(IIf(isNew, "Добавить новый пункт в базу?", "Сохранить изменения в пункте?"), vbYesNoCancel + vbQuestion, "ClauseBuddy")
    Select Case answer
        Case vbYes: ConfirmClose = SaveFromHtml()
        Case vbNo: ConfirmClose = True
        Case Else: ConfirmClose = False
    End Select
End Function

Private Function IsDirty() As Boolean
    If isNew Then IsDirty = True: Exit Function       ' новый пункт ещё не в базе
    On Error Resume Next
    IsDirty = (PageDoc().getElementById("isDirty").Value = "1")
End Function

Private Function SaveFromHtml() As Boolean
    Dim repo As XmlRepository
    Dim myClause As ClauseModel
    Dim doc As Object

    Set repo = Utils.GetRepository()
    If Not repo.IsReady() Then Exit Function
    Set doc = PageDoc()

    If Trim$(doc.getElementById("clauseNameUK").Value) = "" Then
        MsgBox "Укажите название пункта (поле Name).", vbExclamation, "ClauseBuddy"
        doc.getElementById("clauseNameUK").focus
        Exit Function
    End If

    Set myClause = ModelFromPage()
    If myClause Is Nothing Then Exit Function

    If isNew Then
        Dim similar As String
        If myClause.folderId = "" Then
            MsgBox "Выберите папку для нового пункта (раздел Location).", vbExclamation, "ClauseBuddy"
            Exit Function
        End If
        ' Проверка дубликатов
        similar = repo.FindSimilarClauses(myClause.ContentRu & " " & myClause.ContentEn)
        If similar <> "" Then
            If MsgBox("В базе уже есть очень похожие пункты:" & vbCrLf & vbCrLf & similar & vbCrLf & _
                      "Всё равно добавить новый пункт?", vbYesNo + vbQuestion + vbDefaultButton2, "ClauseBuddy") <> vbYes Then Exit Function
        End If
        If repo.AddClause(myClause) Then
            Utils.AddRecentFolder myClause.folderId
            clauseId = myClause.id
            isNew = False
            Utils.NotifyDataChanged
            SaveFromHtml = True
        End If
        Exit Function
    End If

    If repo.SaveClause(myClause) Then
        Utils.AddRecentFolder myClause.folderId
        Utils.DeleteDraft clauseId        ' сохранено - черновик больше не нужен
        lastDraftSig = ""
        Utils.NotifyDataChanged
        SaveFromHtml = True
    End If
End Function
