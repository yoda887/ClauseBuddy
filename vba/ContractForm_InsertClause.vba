' UserForm: ContractForm_InsertClause
' Предпросмотр и вставка пункта в документ (insert_temp.html)
Option Explicit

' Оформление абзаца в месте вставки (для "Подстроить стиль")
Private hsOk As Boolean
Private hsFontName As String
Private hsFontSize As Single
Private hsColor As Long
Private hsBefore As Single, hsAfter As Single
Private hsLineRule As Long, hsLine As Single
Private hsAlign As Long

Public ClauseIdToLoad As String

' Переменная документа со значениями полей [..]
Private Const FIELDS_VAR As String = "ClauseBuddyFields"

' Метаданные текущей вставки (заполняются в InsertPayloadIntoDocument)
Private pBm() As String, pKind() As String, pType() As String, pRaw() As String
Private pDisp() As String            ' номер абзаца в договоре (рассчитан окном с учётом уровня)
Private pLevel() As Long, pCont() As Boolean, pUsed() As Boolean
Private rBm() As String, rTarget() As String
Private nP As Long, nR As Long
' Связь с базой: закладка всего пункта, закладки полей, язык вставки
Private cBm As String, insLang As String
Private fBm() As String, fKey() As String
Private nF As Long
Private insertedRange As Range
Private pageReady As Boolean
Private docParaIndex As Object   ' номер -> Array(абзац до вставки, абзац после); строится один раз на вставку
Private inPane As Boolean        ' страница в панели справа (ClauseBuddy Pane 1.2+), форма скрыта
Private navigated As Boolean     ' окно: страница уже загружается

' Встроенный браузер формы - по имени, без раннего связывания: на компьютере, где элемент
' WebBrowser (Shell.Explorer) не загружается, ссылка Me.WebBrowser1 давала ошибку компиляции
' всего модуля ("Method or data member not found") и ломала и панель справа
Private Function Wb() As Object
    On Error Resume Next
    Set Wb = Me.Controls("WebBrowser1").Object
    If Wb Is Nothing Then Set Wb = Me.Controls("WebBrowser1")
    Err.Clear
End Function

Private Sub UserForm_Initialize()
    Utils.WidenForm Me, 1.1
    Utils.FillFormWithBrowser Me
    Me.Caption = "Вставка пункта"
End Sub

' Страница загружается при первом показе: в окне формы или в панели
Private Sub NavigateWindow()
    If navigated Then Exit Sub
    navigated = True
    On Error Resume Next
    Wb().Navigate Utils.PageUrl(Utils.TEMPLATE_INSERT)
    If Err.Number <> 0 Then
        MsgBox "Не удалось загрузить шаблон: " & Utils.TemplatePath(Utils.TEMPLATE_INSERT) & vbCrLf & Err.Description, vbCritical, "ClauseBuddy"
    End If
    On Error GoTo 0
End Sub

Public Sub UsePane()
    inPane = True
End Sub

Public Function InPaneMode() As Boolean
    InPaneMode = inPane
End Function

Private Function PageDoc() As Object
    On Error Resume Next
    If inPane Then
        Set PageDoc = Utils.PaneApi().PageDocument("insert")
    Else
        Set PageDoc = Wb().Document
    End If
    Err.Clear
End Function

Private Sub UserForm_Activate()
    Utils.FillFormWithBrowser Me
    Utils.RoundFormCorners Me
End Sub

Private Sub UserForm_Resize()
    Utils.FillFormWithBrowser Me
End Sub


Private Sub WebBrowser1_DocumentComplete(ByVal pDisp As Object, URL As Variant)
    If Not pDisp Is Wb().Application Then Exit Sub
    OnPageReady
End Sub

Public Sub OnPageReady()
    pageReady = True
    If inPane Then RunScript "if (window.setPaneMode) setPaneMode();"
    If Trim$(Me.ClauseIdToLoad) <> "" Then LoadClauseIntoBrowser Me.ClauseIdToLoad
End Sub

' Окно переиспользуется (Utils.InsertClauseIntoWord): страница загружена один раз, меняется только пункт
Public Function IsAlive() As Boolean
    IsAlive = True
End Function

Public Sub ShowClause(ByVal clauseId As String)
    Dim doc As Object
    Me.ClauseIdToLoad = clauseId
    If inPane Then
        Utils.PaneApi().OpenPage "insert", Utils.PageUrl(Utils.TEMPLATE_INSERT), "ClauseBuddy - вставка", Utils.PagePaneWidth("insert")
        ' страница уже была загружена в панели - сразу новый пункт; иначе придёт pageready
        Set doc = PageDoc()
        pageReady = False
        If Not doc Is Nothing Then
            On Error Resume Next
            If doc.readyState = "complete" And Not doc.getElementById("previewArea") Is Nothing Then pageReady = True
            Err.Clear
            On Error GoTo 0
        End If
        If pageReady Then LoadClauseIntoBrowser clauseId
        Exit Sub
    End If
    NavigateWindow
    If pageReady Then LoadClauseIntoBrowser clauseId
    If Not Me.Visible Then Me.Show vbModeless
End Sub

' Крестик окна только прячет его (следующая вставка откроется мгновенно)
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If
End Sub

' Передаём в шаблон только нужный пункт (из памяти, без повторного чтения базы с диска)
Private Sub LoadClauseIntoBrowser(ByVal clauseId As String)
    Dim clause As ClauseModel
    Set clause = Utils.GetRepository().GetClauseById(clauseId)
    If clause Is Nothing Then
        MsgBox "Пункт с ID " & clauseId & " не найден в базе.", vbExclamation, "ClauseBuddy"
        Exit Sub
    End If
    ' Сначала значения полей, уже заполненных в этом документе, и место вставки, затем сам пункт (одна отрисовка)
    RunScript "setSavedValues('" & Utils.EscapeJsString(GetDocFieldValues()) & "', true);"
    SendHostInfo
    RunScript "loadData('" & Utils.EscapeJsString(Utils.BuildPreviewXml(clause)) & "', '" & Utils.EscapeJsString(clauseId) & "');"
End Sub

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

' Команды из HTML: vba:notifyinsert
Private Sub WebBrowser1_BeforeNavigate2(ByVal pDisp As Object, URL As Variant, Flags As Variant, _
    TargetFrameName As Variant, PostData As Variant, Headers As Variant, Cancel As Boolean)

    Dim command As String
    command = LCase$(CStr(URL))
    If Left$(command, 4) <> "vba:" Then Exit Sub
    Cancel = True

    command = Trim$(Mid$(command, 5))
    If InStr(command, ":") > 0 Then command = Left$(command, InStr(command, ":") - 1)
    PageCommand command, ""
End Sub

' Команды страницы (из окна или из панели через ClauseBuddy.PanePageCommand)
Public Sub PageCommand(ByVal command As String, ByVal argument As String)
    Select Case LCase$(command)
        Case "pageready"
            OnPageReady
        Case "closepane"
            On Error Resume Next
            Utils.PaneApi().ClosePage "insert"
            Err.Clear
        Case "notifyinsert"
            InsertPayloadIntoDocument
        Case "hostinfo"
            ' окно снова получило фокус - курсор в документе мог переместиться
            SendHostInfo
        Case Else
            Debug.Print "ClauseBuddy: неизвестная команда формы вставки: " & command
    End Select
End Sub

' ==========================================
' ВСТАВКА ПУНКТА В ДОКУМЕНТ
' JS кладёт WordprocessingML в vbaPayload и описание абзацев/ссылок в vbaMeta.
' Каждый абзац и каждая ссылка [ref:] размечены скрытыми закладками _CB<token>P<n> / _CB<token>R<n>.
' ==========================================
Private Sub InsertPayloadIntoDocument()
    Dim payload As String, meta As String, pkg As String
    Dim startPos As Long
    Dim lines() As String, f() As String
    Dim i As Long, n As Long
    Dim listMode As Boolean, hasTitle As Boolean
    Dim hostTpl As ListTemplate
    Dim baseLevel As Long
    Dim showHidden As Boolean
    Dim unresolved As String
    Dim fieldValues As String
    Dim guessStyle As Boolean
    Dim chosenLevel As Long

    On Error Resume Next
    payload = PageDoc().getElementById("vbaPayload").Value
    meta = PageDoc().getElementById("vbaMeta").Value
    fieldValues = PageDoc().getElementById("vbaValues").Value
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        MsgBox "Не удалось получить текст из окна предпросмотра.", vbExclamation, "ClauseBuddy"
        Exit Sub
    End If
    On Error GoTo 0

    If Trim$(payload) = "" Then
        MsgBox "Нечего вставлять: предпросмотр пуст или не удалось сформировать текст.", vbExclamation, "ClauseBuddy"
        Exit Sub
    End If

    ' --- Разбор метаданных ---
    meta = Replace(meta, vbCrLf, vbLf)
    lines = Split(meta, vbLf)
    n = UBound(lines) + 1
    ReDim pBm(0 To n), pKind(0 To n), pType(0 To n), pRaw(0 To n), pDisp(0 To n)
    ReDim pLevel(0 To n), pCont(0 To n), pUsed(0 To n)
    ReDim rBm(0 To n), rTarget(0 To n)
    ReDim fBm(0 To n), fKey(0 To n)
    nP = 0: nR = 0: nF = 0
    cBm = "": insLang = "uk"
    For i = 0 To UBound(lines)
        If Len(lines(i)) > 0 Then
            f = Split(lines(i), ChrW$(31))
            Select Case f(0)
                Case "M"
                    If UBound(f) >= 2 Then
                        listMode = (f(1) = "1")
                        hasTitle = (f(2) = "1")
                        If UBound(f) >= 4 Then guessStyle = (f(4) = "1")
                        If UBound(f) >= 5 Then insLang = f(5)
                        If UBound(f) >= 6 Then chosenLevel = Val(f(6))
                    End If
                Case "P"
                    If UBound(f) >= 6 Then
                        pBm(nP) = f(1): pKind(nP) = f(2): pLevel(nP) = Val(f(3))
                        pType(nP) = f(4): pRaw(nP) = f(5): pCont(nP) = (f(6) = "1")
                        If UBound(f) >= 7 Then pDisp(nP) = f(7) Else pDisp(nP) = ""
                        nP = nP + 1
                    End If
                Case "R"
                    If UBound(f) >= 2 Then
                        rBm(nR) = f(1): rTarget(nR) = f(2)
                        nR = nR + 1
                    End If
                Case "C"
                    If UBound(f) >= 1 Then cBm = f(1)
                Case "F"
                    If UBound(f) >= 2 Then
                        fBm(nF) = f(1): fKey(nF) = f(2)
                        nF = nF + 1
                    End If
            End Select
        End If
    Next i

    ' --- Список, который продолжаем (до вставки: смотрим на абзац с курсором и выше) ---
    If listMode Then FindHostList hostTpl, baseLevel
    ' Уровень в договоре, выбранный в окне (или определённый им автоматически)
    If chosenLevel >= 1 And chosenLevel <= 9 Then baseLevel = chosenLevel
    If guessStyle Then CaptureHostStyle Else hsOk = False

    pkg = "<pkg:package xmlns:pkg='http://schemas.microsoft.com/office/2006/xmlPackage'>" & _
          "<pkg:part pkg:name='/_rels/.rels' pkg:contentType='application/vnd.openxmlformats-package.relationships+xml' pkg:padding='512'><pkg:xmlData>" & _
          "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>" & _
          "<Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' Target='word/document.xml'/>" & _
          "</Relationships></pkg:xmlData></pkg:part>" & _
          "<pkg:part pkg:name='/word/document.xml' pkg:contentType='application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'><pkg:xmlData>" & _
          "<w:document xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'><w:body>" & _
          payload & _
          "</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>"

    ' Вся вставка - одно действие для Ctrl+Z
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord "Вставка пункта ClauseBuddy"
    Err.Clear
    On Error GoTo 0
    Application.ScreenUpdating = False

    startPos = Selection.Start
    On Error Resume Next
    Selection.InsertXML pkg
    If Err.Number <> 0 Then
        MsgBox "Ошибка вставки текста: " & Err.Description & vbCrLf & _
               "Убедитесь, что документ доступен для редактирования.", vbCritical, "ClauseBuddy"
        Err.Clear
        GoTo Finish
    End If
    On Error GoTo 0

    Set insertedRange = ActiveDocument.Range(Start:=startPos, End:=Selection.End)
    Utils.FormatHTMLTagsInRange insertedRange
    If guessStyle Then ApplyHostStyle insertedRange, hasTitle

    showHidden = ActiveDocument.Bookmarks.ShowHidden
    ActiveDocument.Bookmarks.ShowHidden = True

    On Error GoTo StepFailed
    If listMode Then
        If hostTpl Is Nothing Then
            Set hostTpl = CreateClauseListTemplate()
            If chosenLevel >= 1 And chosenLevel <= 9 Then baseLevel = chosenLevel Else baseLevel = 1
        End If
        ApplyWordNumbering hostTpl, baseLevel, hasTitle
    Else
        ApplyTitleStyle IIf(chosenLevel >= 1, chosenLevel, 1)
    End If

    unresolved = ResolveReferences(listMode, hasTitle)
    CleanupBookmarks
    RegisterInsertLinks
    SaveDocFieldValues fieldValues
    GoTo AfterSteps

StepFailed:
    MsgBox "Текст вставлен, но оформление выполнено не полностью: " & Err.Description, vbExclamation, "ClauseBuddy"
    Resume AfterSteps

AfterSteps:
    On Error Resume Next
    ActiveDocument.Bookmarks.ShowHidden = showHidden
    Selection.Collapse Direction:=wdCollapseEnd

Finish:
    On Error Resume Next
    Application.ScreenUpdating = True
    Application.UndoRecord.EndCustomRecord
    On Error GoTo 0

    If unresolved <> "" Then
        MsgBox "Не удалось связать ссылки (оставлены текстом с розовой подсветкой):" & vbCrLf & unresolved, vbInformation, "ClauseBuddy"
    End If
End Sub

' ---------- Связь вставленного пункта и его полей с базой (для "Проверка договора" и "Поля документа") ----------
Private Sub RegisterInsertLinks()
    Dim i As Long
    Dim clause As ClauseModel
    On Error Resume Next
    For i = 0 To nF - 1
        If ActiveDocument.Bookmarks.Exists(fBm(i)) Then Utils.SetDocVar "CBF_" & Mid$(fBm(i), 5), fKey(i)
    Next i
    If cBm <> "" Then
        If ActiveDocument.Bookmarks.Exists(cBm) Then
            Set clause = Utils.GetRepository().GetClauseById(Me.ClauseIdToLoad)
            If Not clause Is Nothing Then
                Utils.SetDocVar "CBC_" & Mid$(cBm, 5), Utils.LinkRecord(clause, insLang, ActiveDocument.Bookmarks(cBm).Range)
            End If
        End If
    End If
    Err.Clear
End Sub

' ---------- Подстройка под стиль документа ----------
' Шрифт, размер, цвет и интервалы берутся из ближайшего обычного (не заголовка) абзаца с текстом
Private Sub CaptureHostStyle()
    Dim p As Paragraph
    Dim k As Long
    Dim r As Range

    hsOk = False
    On Error GoTo Done
    Set p = Selection.Paragraphs(1)
    For k = 1 To 8
        If p Is Nothing Then Exit For
        If Len(Trim$(Replace(Replace(p.Range.Text, vbCr, ""), Chr$(7), ""))) > 0 And _
           p.OutlineLevel = wdOutlineLevelBodyText Then Exit For
        Set p = p.Previous
    Next k
    If p Is Nothing Then Set p = Selection.Paragraphs(1)
    If k > 8 Then Set p = Selection.Paragraphs(1)

    Set r = p.Range.Characters(1)
    If Len(Trim$(Replace(p.Range.Text, vbCr, ""))) > 0 Then
        ' первый непробельный символ (не номер-поле и не пробел)
        For k = 1 To p.Range.Characters.Count
            If Trim$(p.Range.Characters(k).Text) <> "" Then Set r = p.Range.Characters(k): Exit For
            If k > 40 Then Exit For
        Next k
    End If

    hsFontName = r.Font.Name
    hsFontSize = r.Font.Size
    hsColor = r.Font.Color
    hsBefore = p.Format.SpaceBefore
    hsAfter = p.Format.SpaceAfter
    hsLineRule = p.Format.LineSpacingRule
    hsLine = p.Format.LineSpacing
    hsAlign = p.Format.Alignment
    hsOk = (hsFontName <> "")
Done:
End Sub

Private Sub ApplyHostStyle(ByVal rng As Range, ByVal hasTitle As Boolean)
    Dim i As Long
    Dim para As Paragraph
    If Not hsOk Then Exit Sub
    On Error Resume Next
    rng.Font.Name = hsFontName
    If hsFontSize > 0 And hsFontSize < 1000 Then rng.Font.Size = hsFontSize
    If hsColor <> wdUndefined Then rng.Font.Color = hsColor
    i = 0
    For Each para In rng.Paragraphs
        i = i + 1
        ' абзацы в ячейках таблиц пункта сохраняют свои интервалы и выравнивание
        If Not (hasTitle And i = 1) And Not para.Range.Information(wdWithInTable) Then
            If hsBefore >= 0 And hsBefore < 1000 Then para.SpaceBefore = hsBefore
            If hsAfter >= 0 And hsAfter < 1000 Then para.SpaceAfter = hsAfter
            If hsLineRule <> wdUndefined And hsLine > 0 And hsLine < 1000 Then
                para.LineSpacingRule = hsLineRule
                If hsLineRule = wdLineSpaceMultiple Or hsLineRule = wdLineSpaceAtLeast Or hsLineRule = wdLineSpaceExactly Then para.LineSpacing = hsLine
            End If
            If hsAlign = wdAlignParagraphLeft Or hsAlign = wdAlignParagraphJustify Then para.Alignment = hsAlign
        End If
    Next para
    Err.Clear
End Sub

' ---------- Значения полей [..], запомненные в документе ----------
' Хранятся в переменной документа: строки "поле<символ 31>значение"

Private Function GetDocFieldValues() As String
    On Error Resume Next
    GetDocFieldValues = ActiveDocument.Variables(FIELDS_VAR).Value
End Function

Private Sub SaveDocFieldValues(ByVal newValues As String)
    Dim dict As Object
    Dim lines() As String, f() As String
    Dim i As Long
    Dim k As Variant
    Dim result As String

    newValues = Replace(newValues, vbCrLf, vbLf)
    If Trim$(newValues) = "" Then Exit Sub
    On Error GoTo Done

    Set dict = CreateObject("Scripting.Dictionary")
    lines = Split(Replace(GetDocFieldValues(), vbCrLf, vbLf) & vbLf & newValues, vbLf)
    For i = LBound(lines) To UBound(lines)
        f = Split(lines(i), ChrW$(31))
        If UBound(f) >= 1 Then
            If f(0) <> "" Then dict(f(0)) = f(1)       ' новые значения перекрывают старые
        End If
    Next i

    For Each k In dict.Keys
        result = result & IIf(result = "", "", vbLf) & k & ChrW$(31) & dict(k)
    Next k
    ActiveDocument.Variables(FIELDS_VAR).Value = result
Done:
End Sub

' ---------- Нумерация списком Word ----------

' Ищем список в абзаце с курсором или в ближайшем непустом абзаце выше
' Ближайший нумерованный абзац выше курсора (до 400 абзацев; обычный текст между ними не мешает)
' Номер абзаца из списка Word ("" - не нумерованный список: маркеры, без номера)
Private Function WordListNumber(ByVal p As Paragraph) As String
    Dim lf As ListFormat
    Dim lt As Long
    Dim ls As String
    On Error GoTo Done
    Set lf = p.Range.ListFormat
    lt = lf.ListType
    If lt = wdListNoNumbering Or lt = wdListBullet Or lt = wdListPictureBullet Then Exit Function
    ls = lf.ListString
    If ls Like "*#*" Then WordListNumber = ls
Done:
End Function

' Номер, набранный текстом в начале абзаца ("5.", "5.2.", "5.2 ", "Статья 5.") -> "5.2." и уровень.
' Одиночное число без точки ("На 5 днів") номером не считается.
Private Function TypedNumber(ByVal p As Paragraph, ByRef lvl As Long) As String
    Static re As Object
    Dim t As String
    Dim m As Object
    On Error GoTo Done
    If re Is Nothing Then
        Set re = CreateObject("VBScript.RegExp")
        re.IgnoreCase = True
        re.Pattern = "^\s*((?:статья|стаття|article|section|раздел|розділ|пункт|п\.)\s*)?(\d{1,3}(?:\.\d{1,3}){0,8})(\.?)[\s)]"
    End If
    t = Left$(p.Range.Text, 60)
    If Not re.Test(t) Then Exit Function
    Set m = re.Execute(t)(0)
    t = m.SubMatches(1)
    If InStr(t, ".") = 0 And m.SubMatches(2) = "" And m.SubMatches(0) = "" Then Exit Function
    lvl = UBound(Split(t, ".")) + 1
    TypedNumber = t & "."
Done:
End Function

' Ближайший пронумерованный абзац выше курсора (до 400 абзацев; обычный текст между ними не мешает).
' Сначала списки Word; если таких нет, номер, набранный текстом (typed = True)
Private Function FindHostParagraph(Optional ByRef num As String, Optional ByRef lvl As Long, _
                                   Optional ByRef typed As Boolean) As Paragraph
    Dim p As Paragraph, firstTyped As Paragraph
    Dim steps As Long, tLvl As Long
    Dim s As String, tNum As String
    On Error GoTo Done
    num = "": lvl = 0: typed = False
    If Documents.Count = 0 Then Exit Function
    Set p = Selection.Paragraphs(1)
    Do While Not p Is Nothing And steps < 400
        s = WordListNumber(p)
        If s <> "" Then
            ' набранный текстом номер ближе, чем список Word - берём его
            If Not firstTyped Is Nothing Then GoTo UseTyped
            num = s
            lvl = p.Range.ListFormat.ListLevelNumber
            Set FindHostParagraph = p
            Exit Function
        End If
        If firstTyped Is Nothing Then
            If p.Range.ListFormat.ListType = wdListNoNumbering Then
                tNum = TypedNumber(p, tLvl)
                If tNum <> "" Then Set firstTyped = p
            End If
        End If
        Set p = p.Previous
        steps = steps + 1
    Loop
UseTyped:
    If Not firstTyped Is Nothing Then
        num = tNum: lvl = tLvl: typed = True
        Set FindHostParagraph = firstTyped
    End If
Done:
End Function

Private Sub FindHostList(ByRef tpl As ListTemplate, ByRef lvl As Long)
    Dim p As Paragraph
    Set tpl = Nothing
    lvl = 1
    On Error GoTo Done
    Dim num As String, typed As Boolean, hl As Long
    Set p = FindHostParagraph(num, hl, typed)
    If p Is Nothing Or typed Then Exit Sub
    Set tpl = p.Range.ListFormat.ListTemplate
    lvl = p.Range.ListFormat.ListLevelNumber
Done:
End Sub

' Для окна вставки: номер и уровень ближайшего нумерованного пункта (по ним считаются номера в предпросмотре)
Private Sub SendHostInfo()
    Dim p As Paragraph, q As Paragraph
    Dim num As String, prevNum As String
    Dim lvl As Long, isSelf As Long, prevLvl As Long, steps As Long
    Dim typed As Boolean
    On Error Resume Next
    Set p = FindHostParagraph(num, lvl, typed)
    If Not p Is Nothing And Not typed Then
        ' курсор стоит в пустом нумерованном абзаце - пункт займёт именно этот номер
        If p.Range.Start = Selection.Paragraphs(1).Range.Start Then
            If Len(Trim$(Replace(Replace(p.Range.Text, vbCr, ""), Chr$(7), ""))) = 0 Then isSelf = 1
        End If
        ' для пустого нумерованного абзаца - ещё и пункт перед ним (родитель при более глубоком уровне)
        If isSelf = 1 Then
            Set q = p.Previous
            Do While Not q Is Nothing And steps < 400
                prevNum = WordListNumber(q)
                If prevNum <> "" Then
                    prevLvl = q.Range.ListFormat.ListLevelNumber
                    Exit Do
                End If
                Set q = q.Previous
                steps = steps + 1
            Loop
        End If
    End If
    Err.Clear
    On Error GoTo 0
    ' ширина текста страницы (твипы) - для ширины таблиц пункта
    On Error Resume Next
    With Selection.Sections(1).PageSetup
        RunScript "setPageWidth(" & CLng((.PageWidth - .LeftMargin - .RightMargin - .Gutter) * 20) & ");"
    End With
    Err.Clear
    On Error GoTo 0
    RunScript "setHostInfo('" & Utils.EscapeJsString(num) & "'," & lvl & "," & isSelf & ",'" & _
              Utils.EscapeJsString(prevNum) & "'," & prevLvl & "," & IIf(typed, 1, 0) & ");"
End Sub

' Собственный многоуровневый список 1. / 1.1. / 1.1.1. (если продолжать нечего)
Private Function CreateClauseListTemplate() As ListTemplate
    Dim tpl As ListTemplate
    Dim i As Long
    Dim fmt As String
    Dim leftPos As Single, hang As Single

    Set tpl = ActiveDocument.ListTemplates.Add(OutlineNumbered:=True)
    For i = 1 To 9
        fmt = fmt & "%" & i & "."
        Select Case i
            Case 1: leftPos = 24: hang = 24
            Case 2: leftPos = 54: hang = 30
            Case 3: leftPos = 90: hang = 36
            Case Else: leftPos = 90 + (i - 3) * 36: hang = 36
        End Select
        With tpl.ListLevels(i)
            .NumberFormat = fmt
            .NumberStyle = wdListNumberStyleArabic
            .TrailingCharacter = wdTrailingTab
            .Alignment = wdListLevelAlignLeft
            .NumberPosition = leftPos - hang
            .TextPosition = leftPos
            .TabPosition = leftPos
            .ResetOnHigher = i - 1
            .StartAt = 1
            .LinkedStyle = ""
            .Font.Bold = True
        End With
    Next i
    Set CreateClauseListTemplate = tpl
End Function

Private Function TargetLevel(ByVal i As Long, ByVal baseLevel As Long, ByVal hasTitle As Boolean) As Long
    Dim lvl As Long
    If pKind(i) = "title" Then
        lvl = baseLevel
    Else
        lvl = baseLevel + IIf(hasTitle, 1, 0) + pLevel(i) - 1
    End If
    If lvl < 1 Then lvl = 1
    If lvl > 9 Then lvl = 9
    TargetLevel = lvl
End Function

' Ставит абзацу номер списка tpl на уровне lvl и проверяет результат.
' Списки договоров часто связаны со стилями ("Заголовок 2" = уровень 2): тогда уровень задаётся стилем,
' иначе Word возвращает абзац на уровень стиля. Если уровень не встал - сдвигаем абзац вправо/влево.
Private Sub SetParaListLevel(ByVal para As Paragraph, ByVal tpl As ListTemplate, ByVal lvl As Long)
    Dim linked As String
    Dim n As Long
    On Error Resume Next
    linked = tpl.ListLevels(lvl).LinkedStyle
    If linked <> "" Then
        para.Style = ActiveDocument.Styles(linked)
        Err.Clear
    End If
    If para.Range.ListFormat.ListTemplate Is Nothing Or para.Range.ListFormat.ListLevelNumber <> lvl Or linked = "" Then
        para.Range.ListFormat.ApplyListTemplateWithLevel ListTemplate:=tpl, ContinuePreviousList:=True, _
            ApplyTo:=wdListApplyToSelection, DefaultListBehavior:=wdWord10ListBehavior, ApplyLevel:=lvl
        If Err.Number <> 0 Then
            Err.Clear
            para.Range.ListFormat.ApplyListTemplateWithLevel ListTemplate:=tpl, ContinuePreviousList:=True, _
                ApplyTo:=wdListApplyToSelection, DefaultListBehavior:=wdWord10ListBehavior
        End If
        Err.Clear
    End If
    If para.Range.ListFormat.ListLevelNumber <> lvl Then
        para.Range.ListFormat.ListLevelNumber = lvl
        Err.Clear
    End If
    n = 0
    Do While para.Range.ListFormat.ListLevelNumber < lvl And n < 9
        para.Range.ListFormat.ListIndent
        n = n + 1
    Loop
    n = 0
    Do While para.Range.ListFormat.ListLevelNumber > lvl And n < 9
        para.Range.ListFormat.ListOutdent
        n = n + 1
    Loop
    Err.Clear
End Sub

Private Sub ApplyWordNumbering(ByVal tpl As ListTemplate, ByVal baseLevel As Long, ByVal hasTitle As Boolean)
    Dim i As Long, lvl As Long
    Dim rng As Range
    Dim para As Paragraph
    Dim textPos As Single

    For i = 0 To nP - 1
        Set rng = ParaRange(i)
        If Not rng Is Nothing Then
            Set para = rng.Paragraphs(1)
            lvl = TargetLevel(i, baseLevel, hasTitle)
            If pKind(i) = "title" Or (pType(i) = "number" And Not pCont(i)) Then
                SetParaListLevel para, tpl, lvl
                If pKind(i) = "title" Then para.Range.Font.Bold = True
            Else
                ' Продолжение, маркеры, буквенные и римские пункты - выравниваем по тексту уровня
                textPos = tpl.ListLevels(lvl).TextPosition
                If pCont(i) Or pType(i) = "none" Then
                    para.LeftIndent = textPos
                    para.FirstLineIndent = 0
                Else
                    para.LeftIndent = textPos + 18
                    para.FirstLineIndent = -18
                    para.TabStops.ClearAll
                    para.TabStops.Add Position:=textPos + 18
                End If
            End If
        End If
    Next i
End Sub

' Заголовок - встроенный стиль "Заголовок 1" (константа не зависит от языка Word)
' Заголовок пункта при нумерации текстом: стиль "Заголовок N" по уровню в договоре.
' Если у этого стиля своя автоматическая нумерация, стиль не ставится (номер уже есть текстом) - только жирный.
Private Sub ApplyTitleStyle(ByVal lvl As Long)
    Dim i As Long
    Dim rng As Range
    Dim st As Style
    If lvl < 1 Then lvl = 1
    If lvl > 9 Then lvl = 9
    On Error Resume Next
    Set st = ActiveDocument.Styles(-1 - lvl)          ' wdStyleHeading1 = -2 ... wdStyleHeading9 = -10
    If Not st Is Nothing Then
        If Not st.ListTemplate Is Nothing Then Set st = Nothing
    End If
    Err.Clear
    On Error GoTo 0
    For i = 0 To nP - 1
        If pKind(i) = "title" Then
            Set rng = ParaRange(i)
            If Not rng Is Nothing Then
                If Not st Is Nothing Then rng.Paragraphs(1).Style = st Else rng.Paragraphs(1).Range.Font.Bold = True
            End If
        End If
    Next i
End Sub

' ---------- Перекрёстные ссылки [ref:] ----------
' Порядок поиска цели: абзац вставляемого пункта -> нумерованный абзац документа -> закладка с таким именем.
' Возвращает список ссылок, которые связать не удалось.
Private Function ResolveReferences(ByVal listMode As Boolean, ByVal hasTitle As Boolean) As String
    Dim k As Long, j As Long
    Dim rng As Range, tgt As Range
    Dim target As String, bmName As String, result As String
    Dim resolved As Boolean
    Dim insStart As Long, insEnd As Long

    If nR = 0 Then Exit Function
    GetInsertedBounds insStart, insEnd
    Set docParaIndex = Nothing

    For k = 0 To nR - 1
        Set rng = BookmarkRange(rBm(k))
        If Not rng Is Nothing Then
            resolved = False
            target = NormalizeRefNumber(rTarget(k))

            If target <> "" Then
                ' 1) Абзац этого же пункта
                j = FindLocalParagraph(target)
                If j >= 0 Then
                    If listMode Then
                        If Not ParaRange(j) Is Nothing And BookmarkExists(pBm(j)) Then
                            InsertRefField rng, pBm(j), True
                            pUsed(j) = True
                            resolved = True
                        End If
                    Else
                        ' Номера вставлены текстом - пишем номер так, как он показан в документе
                        If pDisp(j) <> "" Then
                            rng.text = pDisp(j)              ' номер с учётом уровня в договоре
                        Else
                            rng.text = IIf(hasTitle, "1." & target, target)
                        End If
                        rng.HighlightColorIndex = wdNoHighlight
                        resolved = True
                    End If
                End If
                ' 2) Нумерованный абзац документа
                If Not resolved Then
                    Set tgt = FindDocumentParagraph(target, insStart, insEnd)
                    If Not tgt Is Nothing Then
                        bmName = EnsureTargetBookmark(tgt, k)
                        If bmName <> "" Then
                            InsertRefField rng, bmName, True
                            resolved = True
                        End If
                    End If
                End If
            End If

            ' 3) Закладка с таким именем
            If Not resolved Then
                bmName = SanitizeBookmarkName(rTarget(k))
                If bmName <> "" Then
                    If BookmarkExists(bmName) Then
                        InsertRefField rng, bmName, _
                            (ActiveDocument.Bookmarks(bmName).Range.ListFormat.ListType <> wdListNoNumbering)
                        resolved = True
                    End If
                End If
            End If

            If Not resolved Then result = result & IIf(result = "", "", ", ") & rTarget(k)
        End If
    Next k
    Set docParaIndex = Nothing
    ResolveReferences = result
End Function

' "п. 1.1", "[ 1. 1]", "1.1." -> "1.1"; не номер -> ""
Private Function NormalizeRefNumber(ByVal s As String) As String
    Dim i As Long
    Dim ch As String, r As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "#" Or ch = "." Then
            r = r & ch
        ElseIf ch = " " Or ch = "[" Or ch = "]" Then
            ' пропускаем
        ElseIf r = "" And (LCase$(ch) = "п" Or LCase$(ch) = "p") Then
            ' "п." / "p." перед номером
        ElseIf r = "" And ch = "." Then
        Else
            NormalizeRefNumber = ""
            Exit Function
        End If
    Next i
    Do While Left$(r, 1) = "."
        r = Mid$(r, 2)
    Loop
    Do While Right$(r, 1) = "."
        r = Left$(r, Len(r) - 1)
    Loop
    Do While InStr(r, "..") > 0
        r = Replace(r, "..", ".")
    Loop
    If r Like "#*" Then NormalizeRefNumber = r
End Function

Private Function FindLocalParagraph(ByVal target As String) As Long
    Dim i As Long
    FindLocalParagraph = -1
    For i = 0 To nP - 1
        If pType(i) = "number" And Not pCont(i) Then
            If NormalizeRefNumber(pRaw(i)) = target Then
                FindLocalParagraph = i
                Exit Function
            End If
        End If
    Next i
End Function

' Нумерованный абзац документа (вне вставленного текста) с таким номером: ближайший выше места вставки, иначе первый ниже
Private Function FindDocumentParagraph(ByVal target As String, ByVal insStart As Long, ByVal insEnd As Long) As Range
    Dim entry As Variant
    If docParaIndex Is Nothing Then BuildDocParaIndex insStart, insEnd
    If docParaIndex Is Nothing Then Exit Function
    If Not docParaIndex.Exists(target) Then Exit Function
    entry = docParaIndex(target)
    ' Ближайший абзац с таким номером выше места вставки, иначе первый ниже
    If Not entry(0) Is Nothing Then
        Set FindDocumentParagraph = entry(0)
    ElseIf Not entry(1) Is Nothing Then
        Set FindDocumentParagraph = entry(1)
    End If
End Function

' Один проход по нумерованным абзацам документа (вне вставленного пункта)
Private Sub BuildDocParaIndex(ByVal insStart As Long, ByVal insEnd As Long)
    Dim p As Paragraph
    Dim key As String
    Dim entry As Variant
    Dim r As Range
    On Error GoTo Done
    Set docParaIndex = CreateObject("Scripting.Dictionary")
    For Each p In ActiveDocument.ListParagraphs
        Set r = p.Range
        If r.End <= insStart Or r.Start >= insEnd Then
            key = NormalizeRefNumber(r.ListFormat.ListString)
            If key <> "" Then
                If docParaIndex.Exists(key) Then
                    entry = docParaIndex(key)
                Else
                    entry = Array(Nothing, Nothing)
                End If
                If r.End <= insStart Then
                    If entry(0) Is Nothing Then
                        Set entry(0) = r
                    ElseIf r.Start > entry(0).Start Then
                        Set entry(0) = r
                    End If
                ElseIf entry(1) Is Nothing Then
                    Set entry(1) = r
                End If
                docParaIndex(key) = entry
            End If
        End If
    Next p
Done:
End Sub

' Закладка на абзац-цель (без знака абзаца): скрытая, как у перекрёстных ссылок Word; если нельзя - обычная
Private Function EnsureTargetBookmark(ByVal paraRange As Range, ByVal k As Long) As String
    Dim r As Range
    Dim nm As String
    Set r = paraRange.Duplicate
    If r.Characters.Count > 1 Then r.MoveEnd wdCharacter, -1

    nm = "_CBRef" & Format$(Now, "hhnnss") & k & Int(Rnd() * 1000)
    On Error Resume Next
    ActiveDocument.Bookmarks.Add Name:=nm, Range:=r
    If Err.Number <> 0 Then
        Err.Clear
        nm = "CBRef" & Format$(Now, "hhnnss") & k & Int(Rnd() * 1000)
        ActiveDocument.Bookmarks.Add Name:=nm, Range:=r
        If Err.Number <> 0 Then nm = ""
    End If
    On Error GoTo 0
    EnsureTargetBookmark = nm
End Function

Private Sub InsertRefField(ByVal rng As Range, ByVal bmName As String, ByVal asNumber As Boolean)
    Dim fld As Field
    Dim code As String
    code = "REF " & bmName & IIf(asNumber, " \w", "") & " \h"
    rng.text = ""
    rng.HighlightColorIndex = wdNoHighlight
    Set fld = ActiveDocument.Fields.Add(Range:=rng, Type:=wdFieldEmpty, text:=code, PreserveFormatting:=False)
    fld.Update
    fld.Result.HighlightColorIndex = wdNoHighlight
End Sub

Private Function SanitizeBookmarkName(ByVal s As String) As String
    Dim i As Long
    Dim ch As String, r As String
    s = Trim$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[A-Za-z0-9_]" Or AscW(ch) > 127 Then r = r & ch Else r = r & "_"
    Next i
    If r = "" Then Exit Function
    If Not (Left$(r, 1) Like "[A-Za-z]" Or AscW(Left$(r, 1)) > 127) Then Exit Function
    SanitizeBookmarkName = Left$(r, 40)
End Function

' ---------- Закладки разметки ----------

Private Function BookmarkExists(ByVal nm As String) As Boolean
    On Error Resume Next
    BookmarkExists = ActiveDocument.Bookmarks.Exists(nm)
End Function

Private Function BookmarkRange(ByVal nm As String) As Range
    On Error Resume Next
    If ActiveDocument.Bookmarks.Exists(nm) Then Set BookmarkRange = ActiveDocument.Bookmarks(nm).Range
End Function

' Абзац i вставленного текста: по закладке, а если Word её не сохранил - по порядку абзацев
Private Function ParaRange(ByVal i As Long) As Range
    Set ParaRange = BookmarkRange(pBm(i))
    If ParaRange Is Nothing And Not insertedRange Is Nothing Then
        If i + 1 <= insertedRange.Paragraphs.Count Then Set ParaRange = insertedRange.Paragraphs(i + 1).Range
    End If
End Function

Private Sub GetInsertedBounds(ByRef insStart As Long, ByRef insEnd As Long)
    Dim r As Range
    insStart = insertedRange.Start
    insEnd = insertedRange.End
    If nP > 0 Then
        Set r = ParaRange(0)
        If Not r Is Nothing Then If r.Start < insStart Then insStart = r.Start
        Set r = ParaRange(nP - 1)
        If Not r Is Nothing Then If r.End > insEnd Then insEnd = r.End
    End If
End Sub

' Убираем служебные закладки; закладки абзацев, на которые ссылаются поля REF, оставляем
Private Sub CleanupBookmarks()
    Dim i As Long
    On Error Resume Next
    For i = 0 To nP - 1
        If Not pUsed(i) Then
            If ActiveDocument.Bookmarks.Exists(pBm(i)) Then ActiveDocument.Bookmarks(pBm(i)).Delete
        End If
    Next i
    For i = 0 To nR - 1
        If ActiveDocument.Bookmarks.Exists(rBm(i)) Then ActiveDocument.Bookmarks(rBm(i)).Delete
    Next i
End Sub
