' Class Module: XmlRepository
' Вся работа с базой clauses.xml. Экземпляр один на сеанс (Utils.GetRepository).
' Перед каждой записью: блокировка файла, перечитывание свежей версии с диска,
' изменение, безопасное сохранение (через .tmp и резервные копии).
Option Explicit

Private xmlDoc As Object ' MSXML2.DOMDocument.6.0
Private isLoaded As Boolean
Private pLoadError As String
Private loadedStamp As Date
Private loadedSize As Long
Private lastCheck As Single      ' Timer последней проверки файла базы
Private libJsonCache As String    ' готовый JSON библиотеки (сбрасывается при перезагрузке/записи)

Private Sub Class_Initialize()
    Set xmlDoc = CreateObject("MSXML2.DOMDocument.6.0")
    xmlDoc.async = False
    xmlDoc.setProperty "SelectionLanguage", "XPath"
    isLoaded = LoadFromDisk()
End Sub

Private Sub Class_Terminate()
    Set xmlDoc = Nothing
End Sub

Public Function IsReady() As Boolean
    IsReady = isLoaded
End Function

Public Function LoadError() As String
    LoadError = pLoadError
End Function

' Документ в памяти (для TreeView). Объект остаётся тем же и после перечитывания.
Public Function GetDocument() As Object
    Set GetDocument = xmlDoc
End Function

' ==========================================
' ЗАГРУЗКА И ПЕРЕЧИТЫВАНИЕ
' ==========================================
' Сначала читаем во временный документ: если файл повреждён или занят,
' рабочая копия в памяти не теряется.
Private Function LoadFromDisk() As Boolean
    Dim tmp As Object
    Dim path As String

    libJsonCache = ""

    path = Utils.DbFilePath()
    Set tmp = CreateObject("MSXML2.DOMDocument.6.0")
    tmp.async = False
    If Not tmp.Load(path) Then
        pLoadError = tmp.parseError.reason
        If pLoadError = "" Then pLoadError = "Не удалось открыть файл."
        Exit Function
    End If

    ' Один разбор файла: загруженный документ сразу становится рабочим
    ' (раньше файл разбирался дважды - Load, затем LoadXML копии)
    tmp.setProperty "SelectionLanguage", "XPath"
    Set xmlDoc = tmp

    On Error Resume Next
    loadedStamp = FileDateTime(path)
    loadedSize = FileLen(path)
    On Error GoTo 0
    pLoadError = ""
    LoadFromDisk = True
End Function

' Перечитать базу, если файл на диске изменился (другим пользователем или вручную)
' Проверка файла в сети не чаще раза в 2 секунды (force - перед записью: всегда)
Public Sub RefreshIfChanged(Optional ByVal force As Boolean = False)
    Dim stamp As Date
    Dim size As Long
    Dim path As String

    If isLoaded And Not force Then
        If Abs(Timer - lastCheck) < 2 Then Exit Sub
    End If
    lastCheck = Timer

    path = Utils.DbFilePath()
    On Error Resume Next
    stamp = FileDateTime(path)
    size = FileLen(path)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Sub
    End If
    On Error GoTo 0

    If Not isLoaded Or stamp <> loadedStamp Or size <> loadedSize Then
        libJsonCache = ""
        If LoadFromDisk() Then isLoaded = True
    End If
End Sub

' ==========================================
' ТРАНЗАКЦИЯ ЗАПИСИ
' ==========================================
Private Function BeginWrite() As Boolean
    If Not isLoaded Then Exit Function
    If Not Utils.AcquireDbLock() Then
        MsgBox "База сейчас сохраняется другим пользователем." & vbCrLf & _
               "Попробуйте ещё раз через несколько секунд.", vbExclamation, "ClauseBuddy"
        Exit Function
    End If
    RefreshIfChanged True
    libJsonCache = ""
    BeginWrite = True
End Function

Private Sub CommitWrite()
    libJsonCache = ""
    Utils.SaveXmlSafely xmlDoc
    On Error Resume Next
    loadedStamp = FileDateTime(Utils.DbFilePath())
    loadedSize = FileLen(Utils.DbFilePath())
    On Error GoTo 0
    Utils.ReleaseDbLock
    ' облачная база: правка уйдёт в Firestore в фоне (или позже, когда появится сеть)
    If CloudSync.IsCloud() Then
        CloudSync.RequestPush
        Utils.StartBackgroundTick
    End If
End Sub

' Ошибка во время записи: отбрасываем изменения в памяти и снимаем блокировку
Private Sub AbortWrite()
    On Error Resume Next
    libJsonCache = ""
    LoadFromDisk
    Utils.ReleaseDbLock
End Sub

' ==========================================
' ПОИСК УЗЛОВ
' ==========================================
Private Function FindById(ByVal id As String) As Object
    If Trim$(id) = "" Then Exit Function
    Set FindById = xmlDoc.SelectSingleNode("//*[@id=" & Utils.XPathLiteral(id) & "]")
End Function

Private Function FindClauseNode(ByVal id As String) As Object
    If Trim$(id) = "" Then Exit Function
    Set FindClauseNode = xmlDoc.SelectSingleNode("//clause[@id=" & Utils.XPathLiteral(id) & "]")
End Function

Private Function FindFolderNode(ByVal id As String) As Object
    If Trim$(id) = "" Then Exit Function
    Set FindFolderNode = xmlDoc.SelectSingleNode("//*[@id=" & Utils.XPathLiteral(id) & " and local-name() != 'clause']")
End Function

Private Function AttrText(ByVal node As Object, ByVal attrName As String) As String
    If node Is Nothing Then Exit Function
    If node.Attributes Is Nothing Then Exit Function
    If Not node.Attributes.getNamedItem(attrName) Is Nothing Then
        AttrText = node.Attributes.getNamedItem(attrName).text
    End If
End Function

' ==========================================
' ЧТЕНИЕ
' ==========================================
' Поиск: все слова запроса должны встречаться в выбранных полях пункта (е и ё не различаются).
' scope: "all" - везде, "name" - название и заголовки, "text" - текст пункта (UK и EN).
' folderId: искать только в этой папке и вложенных (пусто - во всей базе).
Public Function SearchClauses(ByVal keyword As String, Optional ByVal scope As String = "all", _
                              Optional ByVal folderId As String = "") As Collection
    Dim results As New Collection
    Dim words() As String
    Dim clauseNode As Object, folderNode As Object, nodes As Object
    Dim haystack As String
    Dim i As Long
    Dim matched As Boolean

    Set SearchClauses = results
    If Not isLoaded Then Exit Function
    keyword = NormalizeForSearch(keyword)
    If keyword = "" Then Exit Function
    RefreshIfChanged

    Do While InStr(keyword, "  ") > 0
        keyword = Replace(keyword, "  ", " ")
    Loop
    words = Split(keyword, " ")

    If Trim$(folderId) <> "" Then
        Set folderNode = FindFolderNode(folderId)
        If folderNode Is Nothing Then Exit Function
        Set nodes = folderNode.SelectNodes(".//clause")
    Else
        Set nodes = xmlDoc.SelectNodes("//clause")
    End If

    For Each clauseNode In nodes
        Select Case scope
            Case "name"
                haystack = AttrText(clauseNode, "name") & " " & ChildrenText(clauseNode, "title|title-eng")
            Case "text"
                haystack = ChildrenText(clauseNode, "content|content-eng")
            Case Else
                haystack = AttrText(clauseNode, "name") & " " & clauseNode.text
        End Select
        haystack = NormalizeForSearch(haystack)

        matched = True
        For i = LBound(words) To UBound(words)
            If InStr(1, haystack, words(i), vbBinaryCompare) = 0 Then
                matched = False
                Exit For
            End If
        Next i
        If matched Then results.Add MapNodeToModel(clauseNode)
    Next clauseNode
End Function

Private Function ChildrenText(ByVal node As Object, ByVal xpath As String) As String
    Dim child As Object
    Dim s As String
    For Each child In node.SelectNodes(xpath)
        s = s & " " & child.text
    Next child
    ChildrenText = s
End Function

' Список папок для фильтра поиска: JSON [{"id":..,"name":..,"depth":..}] в порядке дерева
Public Function GetFoldersJson() As String
    Dim parts As Collection
    Dim arr() As String
    Dim i As Long
    Set parts = New Collection
    If isLoaded Then
        If Not xmlDoc.DocumentElement Is Nothing Then CollectFolders xmlDoc.DocumentElement, 1, parts
    End If
    If parts.Count = 0 Then GetFoldersJson = "[]": Exit Function
    ReDim arr(1 To parts.Count)
    For i = 1 To parts.Count
        arr(i) = parts(i)
    Next i
    GetFoldersJson = "[" & Join(arr, ",") & "]"
End Function

Private Sub CollectFolders(ByVal node As Object, ByVal depth As Long, ByVal parts As Collection)
    Dim child As Object
    Dim parentId As String
    If depth > 1 Then parentId = AttrText(node, "id")
    For Each child In node.childNodes
        If child.NodeType = 1 Then
            If InStr(1, LCase$(child.nodeName), "folder") > 0 Then
                parts.Add "{""id"":""" & Utils.EscapeJsonString(AttrText(child, "id")) & """," & _
                          """name"":""" & Utils.EscapeJsonString(AttrText(child, "name")) & """," & _
                          """parent"":""" & Utils.EscapeJsonString(parentId) & """," & _
                          """depth"":" & depth & ",""n"":" & child.SelectNodes("clause").Length & "}"
                CollectFolders child, depth + 1, parts
            End If
        End If
    Next child
End Sub

Private Function NormalizeForSearch(ByVal s As String) As String
    s = LCase$(Trim$(s))
    s = Replace(s, ChrW$(1105), ChrW$(1077)) ' ё -> е
    NormalizeForSearch = s
End Function

Public Function GetClausesByFolderId(ByVal folderId As String) As Collection
    Dim results As New Collection
    Dim folderNode As Object, clauseNode As Object

    Set GetClausesByFolderId = results
    If Not isLoaded Or Trim$(folderId) = "" Then Exit Function
    RefreshIfChanged

    Set folderNode = FindById(folderId)
    If folderNode Is Nothing Then Exit Function
    For Each clauseNode In folderNode.SelectNodes("./clause")
        results.Add MapNodeToModel(clauseNode)
    Next clauseNode
End Function

Public Function GetClauseById(ByVal id As String) As ClauseModel
    Dim node As Object
    If Not isLoaded Then Exit Function
    RefreshIfChanged
    Set node = FindClauseNode(id)
    If Not node Is Nothing Then Set GetClauseById = MapNodeToModel(node)
End Function

Public Function GetFolderName(ByVal folderId As String) As String
    If Not isLoaded Then Exit Function
    GetFolderName = AttrText(FindById(folderId), "name")
End Function

Public Function GetParentFolderName(ByVal folderId As String) As String
    Dim node As Object
    If Not isLoaded Then Exit Function
    Set node = FindById(folderId)
    If node Is Nothing Then Exit Function
    If node.parentNode Is Nothing Then Exit Function
    If node.parentNode.NodeType <> 1 Then Exit Function
    GetParentFolderName = AttrText(node.parentNode, "name")
End Function

' XML-узел -> ClauseModel
Private Function MapNodeToModel(ByVal node As Object, Optional ByVal withPath As Boolean = True) As ClauseModel
    Dim model As New ClauseModel
    Dim child As Object

    model.id = AttrText(node, "id")
    model.Name = AttrText(node, "name")
    If Not node.parentNode Is Nothing Then
        If node.parentNode.NodeType = 1 Then model.folderId = AttrText(node.parentNode, "id")
    End If
    If withPath Then model.FolderPath = BuildFolderPath(node)   ' в окне библиотеки путь строит страница

    Set child = node.SelectSingleNode("title")
    If Not child Is Nothing Then model.TitleRu = child.text
    Set child = node.SelectSingleNode("title-eng")
    If Not child Is Nothing Then model.TitleEn = child.text

    model.ContentRu = LoadContentNodes(node, "content")
    model.ContentEn = LoadContentNodes(node, "content-eng")

    Set child = node.SelectSingleNode("favorite")
    If Not child Is Nothing Then model.IsFavorite = (Trim$(child.text) = "1")

    model.Keywords = ChildText(node, "keywords")
    model.Description = ChildText(node, "description")
    model.Comments = ChildText(node, "comments")
    model.AttrsText = ReadAttributes(node)

    Set MapNodeToModel = model
End Function

' "Agreements > Поставка > Відповідальність" (корневой элемент базы не включается)
Private Function BuildFolderPath(ByVal clauseNode As Object) As String
    Dim n As Object
    Dim path As String, nm As String
    Set n = clauseNode.parentNode
    Do While Not n Is Nothing
        If n.NodeType <> 1 Then Exit Do
        If n.parentNode Is Nothing Then Exit Do
        If n.parentNode.NodeType <> 1 Then Exit Do      ' корневой элемент <clauses>
        nm = AttrText(n, "name")
        If nm <> "" Then path = nm & IIf(path = "", "", " " & ChrW$(8250) & " " & path)
        Set n = n.parentNode
    Loop
    BuildFolderPath = path
End Function

' Текст пункта. Новый формат - один узел с готовым текстом.
' Старый формат (<content level="N"> на каждый абзац) переводится в синтаксис ClauseBuddy: 1., 1.1., 1.1.1.
Private Function LoadContentNodes(ByVal clauseNode As Object, ByVal tagName As String) As String
    Dim nodes As Object, node As Object
    Dim counters(1 To 9) As Long
    Dim parts() As String
    Dim lvl As Long, i As Long

    Set nodes = clauseNode.SelectNodes(tagName)
    If nodes.Length = 0 Then Exit Function

    If nodes.Length = 1 Then
        If nodes.Item(0).Attributes.getNamedItem("level") Is Nothing Then
            LoadContentNodes = nodes.Item(0).text
            Exit Function
        End If
    End If

    ReDim parts(0 To nodes.Length - 1)
    i = 0
    For Each node In nodes
        lvl = 1
        If Not node.Attributes.getNamedItem("level") Is Nothing Then
            lvl = Val(node.Attributes.getNamedItem("level").text)
            If lvl < 1 Then lvl = 1
        End If
        parts(i) = Utils.NextOutlineNumber(counters, lvl) & " " & Trim$(node.text)
        i = i + 1
    Next node
    LoadContentNodes = Join(parts, vbLf)
End Function

' ==========================================
' ЗАПИСЬ ПУНКТОВ
' ==========================================
Public Function AddClause(ByVal clause As ClauseModel) As Boolean
    Dim parentNode As Object, newNode As Object
    On Error GoTo ErrorHandler
    If Not BeginWrite() Then Exit Function

    Set parentNode = FindFolderNode(clause.folderId)
    If parentNode Is Nothing Then
        Utils.ReleaseDbLock
        MsgBox "Папка не найдена в базе (возможно, её удалили). Обновите дерево и выберите папку ещё раз.", vbExclamation, "ClauseBuddy"
        Exit Function
    End If

    clause.id = GenerateUniqueId()
    Set newNode = xmlDoc.createElement("clause")
    newNode.setAttribute "id", clause.id
    newNode.setAttribute "name", clause.Name
    SetChildText newNode, "title", Trim$(clause.TitleRu)
    SetChildText newNode, "title-eng", Trim$(clause.TitleEn)
    SaveContentNodes newNode, clause.ContentRu, "content"
    SaveContentNodes newNode, clause.ContentEn, "content-eng"
    SetChildText newNode, "condition", ""
    SetChildText newNode, "rate", ""
    SetChildText newNode, "description", ""
    SetChildText newNode, "favorite", IIf(clause.IsFavorite, "1", "0")
    newNode.appendChild xmlDoc.createElement("tag")
    WriteExtraFields newNode, clause

    parentNode.appendChild newNode
    CommitWrite
    AddClause = True
    Exit Function

ErrorHandler:
    Dim msg As String
    msg = Err.Description
    AbortWrite
    MsgBox "Ошибка при добавлении пункта: " & msg, vbCritical, "ClauseBuddy"
End Function

' Обновление пункта на месте: поля, которые форма не редактирует (condition, rate, description, tag и др.), не трогаем
Public Function SaveClause(ByVal clause As ClauseModel) As Boolean
    Dim node As Object, newParent As Object
    Dim currentFolderId As String
    On Error GoTo ErrorHandler
    If Not BeginWrite() Then Exit Function

    Set node = FindClauseNode(clause.id)
    If node Is Nothing Then
        Utils.ReleaseDbLock
        MsgBox "Пункт с ID " & clause.id & " не найден в базе (возможно, его удалили).", vbExclamation, "ClauseBuddy"
        Exit Function
    End If

    node.setAttribute "name", clause.Name
    SetChildText node, "title", Trim$(clause.TitleRu)
    SetChildText node, "title-eng", Trim$(clause.TitleEn)
    SaveContentNodes node, clause.ContentRu, "content"
    SaveContentNodes node, clause.ContentEn, "content-eng"
    SetChildText node, "favorite", IIf(clause.IsFavorite, "1", "0")
    WriteExtraFields node, clause

    ' Перенос в другую папку
    currentFolderId = AttrText(node.parentNode, "id")
    If Trim$(clause.folderId) <> "" And Trim$(clause.folderId) <> currentFolderId Then
        Set newParent = FindFolderNode(clause.folderId)
        If newParent Is Nothing Then
            MsgBox "Выбранная папка не найдена. Пункт сохранён в текущей папке.", vbExclamation, "ClauseBuddy"
        Else
            node.parentNode.RemoveChild node
            newParent.appendChild node
        End If
    End If

    CommitWrite
    SaveClause = True
    Exit Function

ErrorHandler:
    Dim msg As String
    msg = Err.Description
    AbortWrite
    MsgBox "Ошибка при сохранении пункта: " & msg, vbCritical, "ClauseBuddy"
End Function

Public Function DeleteClause(ByVal id As String) As Boolean
    Dim node As Object
    On Error GoTo ErrorHandler
    If Not BeginWrite() Then Exit Function

    Set node = FindClauseNode(id)
    If node Is Nothing Then
        Utils.ReleaseDbLock
        MsgBox "Пункт для удаления не найден в базе.", vbExclamation, "ClauseBuddy"
        Exit Function
    End If
    node.parentNode.RemoveChild node
    CommitWrite
    DeleteClause = True
    Exit Function

ErrorHandler:
    Dim msg As String
    msg = Err.Description
    AbortWrite
    MsgBox "Ошибка при удалении пункта: " & msg, vbCritical, "ClauseBuddy"
End Function

Public Function ToggleClauseFavorite(ByVal id As String) As Boolean
    Dim node As Object, favNode As Object
    On Error GoTo ErrorHandler
    If Not BeginWrite() Then Exit Function

    Set node = FindClauseNode(id)
    If node Is Nothing Then
        Utils.ReleaseDbLock
        Exit Function
    End If
    Set favNode = node.SelectSingleNode("favorite")
    If favNode Is Nothing Then
        Set favNode = xmlDoc.createElement("favorite")
        node.appendChild favNode
    End If
    favNode.text = IIf(Trim$(favNode.text) = "1", "0", "1")

    CommitWrite
    ToggleClauseFavorite = True
    Exit Function

ErrorHandler:
    Dim msg As String
    msg = Err.Description
    AbortWrite
    MsgBox "Ошибка при изменении избранного: " & msg, vbCritical, "ClauseBuddy"
End Function

' ==========================================
' ЗАПИСЬ ПАПОК
' ==========================================
' Возвращает ID новой папки или пустую строку
Public Function AddFolder(ByVal parentFolderId As String, ByVal folderName As String) As String
    Dim parentNode As Object, newNode As Object, firstChild As Object
    Dim parentTag As String, childTag As String
    Dim parentLevel As Long
    Dim newId As String
    On Error GoTo ErrorHandler
    If Trim$(folderName) = "" Then Exit Function
    If Not BeginWrite() Then Exit Function

    Set parentNode = FindFolderNode(parentFolderId)
    If parentNode Is Nothing Then
        Utils.ReleaseDbLock
        MsgBox "Родительская папка не найдена в базе.", vbExclamation, "ClauseBuddy"
        Exit Function
    End If

    ' Тег по уровню вложенности: folder-2, folder-3, ...
    parentTag = parentNode.nodeName
    If InStr(parentTag, "-") > 0 Then parentLevel = Val(Mid$(parentTag, InStr(parentTag, "-") + 1))
    If parentLevel = 0 Then parentLevel = 1
    childTag = "folder-" & CStr(parentLevel + 1)

    newId = GenerateUniqueId()
    Set newNode = xmlDoc.createElement(childTag)
    newNode.setAttribute "id", newId
    newNode.setAttribute "name", Trim$(folderName)

    ' Папки идут перед пунктами
    Set firstChild = parentNode.firstChild
    Do While Not firstChild Is Nothing
        If firstChild.NodeType = 1 Then Exit Do
        Set firstChild = firstChild.nextSibling
    Loop
    If firstChild Is Nothing Then
        parentNode.appendChild newNode
    Else
        parentNode.InsertBefore newNode, firstChild
    End If

    CommitWrite
    AddFolder = newId
    Exit Function

ErrorHandler:
    Dim msg As String
    msg = Err.Description
    AbortWrite
    MsgBox "Ошибка при добавлении папки: " & msg, vbCritical, "ClauseBuddy"
End Function

Public Function RenameFolder(ByVal folderId As String, ByVal newName As String) As Boolean
    Dim node As Object
    On Error GoTo ErrorHandler
    If Trim$(newName) = "" Then Exit Function
    If Not BeginWrite() Then Exit Function

    Set node = FindFolderNode(folderId)
    If node Is Nothing Then
        Utils.ReleaseDbLock
        MsgBox "Папка не найдена в базе.", vbExclamation, "ClauseBuddy"
        Exit Function
    End If
    node.setAttribute "name", Trim$(newName)

    CommitWrite
    RenameFolder = True
    Exit Function

ErrorHandler:
    Dim msg As String
    msg = Err.Description
    AbortWrite
    MsgBox "Ошибка при переименовании папки: " & msg, vbCritical, "ClauseBuddy"
End Function

Public Function DeleteFolder(ByVal folderId As String) As Boolean
    Dim node As Object
    Dim folderName As String, prompt As String
    Dim hasChildren As Boolean
    On Error GoTo ErrorHandler
    If Not isLoaded Then Exit Function

    ' Подтверждение спрашиваем до блокировки базы
    RefreshIfChanged
    Set node = FindFolderNode(folderId)
    If node Is Nothing Then
        MsgBox "Папка не найдена.", vbExclamation, "ClauseBuddy"
        Exit Function
    End If
    folderName = AttrText(node, "name")
    hasChildren = (node.SelectNodes("./*").Length > 0)
    If hasChildren Then
        prompt = "Папка '" & folderName & "' содержит пункты или вложенные папки." & vbCrLf & "Удалить вместе со всем содержимым?"
        If MsgBox(prompt, vbYesNo + vbExclamation, "Подтверждение удаления") <> vbYes Then Exit Function
    Else
        If MsgBox("Удалить папку '" & folderName & "'?", vbYesNo + vbQuestion, "Подтверждение") <> vbYes Then Exit Function
    End If

    If Not BeginWrite() Then Exit Function
    Set node = FindFolderNode(folderId)
    If node Is Nothing Then
        Utils.ReleaseDbLock
        Exit Function
    End If
    node.parentNode.RemoveChild node
    CommitWrite
    DeleteFolder = True
    Exit Function

ErrorHandler:
    Dim msg As String
    msg = Err.Description
    AbortWrite
    MsgBox "Ошибка при удалении папки: " & msg, vbCritical, "ClauseBuddy"
End Function

' ==========================================
' HTML-ДЕРЕВО ПАПОК (для формы редактирования)
' ==========================================
Public Function GetFolderTreeHtml(ByVal selectedFolderId As String) As String
    If Not isLoaded Then Exit Function
    If xmlDoc.DocumentElement Is Nothing Then Exit Function
    GetFolderTreeHtml = BuildTreeRecursive(xmlDoc.DocumentElement, selectedFolderId)
End Function

Private Function BuildTreeRecursive(ByVal node As Object, ByVal selectedFolderId As String) As String
    Dim child As Object
    Dim html As String, subHtml As String
    Dim folderId As String, folderName As String
    Dim isParent As Boolean, isExpanded As Boolean
    Dim liClass As String, aClass As String

    For Each child In node.childNodes
        If child.NodeType = 1 Then
            If InStr(1, LCase$(child.nodeName), "folder") > 0 Then
                folderId = AttrText(child, "id")
                folderName = AttrText(child, "name")
                If folderName = "" Then folderName = "Без имени"

                subHtml = BuildTreeRecursive(child, selectedFolderId)
                isParent = (Len(subHtml) > 0)
                isExpanded = (InStr(subHtml, "selected-folder") > 0 Or folderId = selectedFolderId)

                liClass = ""
                If isParent Then liClass = "parent"
                If isParent And isExpanded Then liClass = "parent expanded"
                If folderId = selectedFolderId Then aClass = " class='selected-folder'" Else aClass = ""

                html = html & "<li class='" & liClass & "'>"
                html = html & "<a href='#'" & aClass & " data-id='" & Utils.EscapeHtml(folderId) & "' style='position:relative;' " & _
                    "onclick=""toggleTreeViewNode(this); selectFolder(this, '" & Utils.EscapeJsAttr(folderId) & "', '" & Utils.EscapeJsAttr(folderName) & "'); return false;"">"
                html = html & "<span>" & Utils.EscapeHtml(folderName) & "</span>"
                html = html & "<span class='folder-options-btn' " & _
                    "onclick=""toggleFolderMenu(this, '" & Utils.EscapeJsAttr(folderId) & "'); event.cancelBubble=true; return false;"">&#8943;</span>"
                html = html & "<div class='folder-context-menu' id='menu-" & Utils.EscapeHtml(folderId) & "'>"
                html = html & "<a href='#' onclick=""document.getElementById('actionFolderId').value='" & Utils.EscapeJsAttr(folderId) & "'; sendVbaCommand('addchildfolder'); return false;"">+ Добавить подпапку</a>"
                html = html & "<a href='#' class='menu-danger' onclick=""document.getElementById('actionFolderId').value='" & Utils.EscapeJsAttr(folderId) & "'; sendVbaCommand('deletefolder'); return false;"">&#10005; Удалить папку</a>"
                html = html & "</div>"
                html = html & "</a>"
                If isParent Then html = html & "<ul>" & subHtml & "</ul>"
                html = html & "</li>"
            End If
        End If
    Next child

    BuildTreeRecursive = html
End Function

' ==========================================
' БИБЛИОТЕКА ЦЕЛИКОМ (для окон поиска и просмотра) И АТРИБУТЫ
' ==========================================
' {"folders":[...], "clauses":[...], "defs":[...]}
' Похожие пункты (для проверки дубликатов при добавлении): сходство по набору слов (Жаккар) от 75%.
' Возвращает строки "- название (путь) - 92%" или пустую строку.
Public Function FindSimilarClauses(ByVal text As String) As String
    Dim words As Object, other As Object, node As Object
    Dim k As Variant
    Dim inter As Long, uni As Long, found As Long
    Dim score As Double
    Dim report As String

    If Not isLoaded Then Exit Function
    RefreshIfChanged
    Set words = WordSet(text)
    If words.Count < 5 Then Exit Function
    For Each node In xmlDoc.SelectNodes("//clause")
        Set other = WordSet(LoadContentNodes(node, "content") & " " & LoadContentNodes(node, "content-eng"))
        If other.Count > 0 Then
            inter = 0
            For Each k In words.Keys
                If other.Exists(k) Then inter = inter + 1
            Next k
            uni = words.Count + other.Count - inter
            If uni > 0 Then
                score = inter / uni
                If score >= 0.75 Then
                    report = report & "- " & AttrText(node, "name") & " (" & BuildFolderPath(node) & ") - " & Format$(score * 100, "0") & "%" & vbCrLf
                    found = found + 1
                    If found >= 5 Then Exit For
                End If
            End If
        End If
    Next node
    FindSimilarClauses = report
End Function

Private Function WordSet(ByVal s As String) As Object
    Dim re As Object, d As Object
    Dim parts() As String
    Dim i As Long
    Set d = CreateObject("Scripting.Dictionary")
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "<[^>]*>"
    s = re.Replace(LCase$(s), " ")
    re.Pattern = "[^0-9a-z\u0430-\u044f\u0451\u0456\u0457\u0454\u0491]+"
    s = re.Replace(s, " ")
    parts = Split(Trim$(s), " ")
    For i = LBound(parts) To UBound(parts)
        If Len(parts(i)) >= 3 Then
            If Not d.Exists(parts(i)) Then d.Add parts(i), True
        End If
    Next i
    Set WordSet = d
End Function

' Копия пункта сразу после оригинала (в той же папке). Возвращает ID копии или "".
' Узел копируется целиком - со всеми полями, атрибутами и переводом.
Public Function DuplicateClause(ByVal clauseId As String) As String
    Dim orig As Object, dup As Object
    Dim newId As String, msg As String
    On Error GoTo ErrorHandler
    If Not BeginWrite() Then Exit Function

    Set orig = FindClauseNode(clauseId)
    If orig Is Nothing Then
        Utils.ReleaseDbLock
        MsgBox "Пункт не найден (возможно, его удалил другой пользователь).", vbExclamation, "ClauseBuddy"
        Exit Function
    End If

    Set dup = orig.cloneNode(True)
    newId = GenerateUniqueId()
    dup.setAttribute "id", newId
    dup.setAttribute "name", AttrText(orig, "name") & " (копия)"
    SetChildText dup, "favorite", "0"
    If orig.nextSibling Is Nothing Then
        orig.parentNode.appendChild dup
    Else
        orig.parentNode.insertBefore dup, orig.nextSibling
    End If

    CommitWrite
    DuplicateClause = newId
    Exit Function

ErrorHandler:
    msg = Err.Description
    AbortWrite
    MsgBox "Ошибка при копировании пункта: " & msg, vbCritical, "ClauseBuddy"
End Function

' ---------- Групповые операции (ids - ID через запятую); возвращают число изменённых пунктов ----------
Public Function MoveClauses(ByVal ids As String, ByVal folderId As String) As Long
    Dim parts() As String
    Dim i As Long, n As Long
    Dim cn As Object, fn As Object
    Dim msg As String
    On Error GoTo ErrorHandler
    If Not BeginWrite() Then Exit Function
    Set fn = FindFolderNode(folderId)
    If fn Is Nothing Then
        Utils.ReleaseDbLock
        MsgBox "Папка не найдена (возможно, её изменил другой пользователь).", vbExclamation, "ClauseBuddy"
        Exit Function
    End If
    parts = Split(ids, ",")
    For i = LBound(parts) To UBound(parts)
        Set cn = FindClauseNode(Trim$(parts(i)))
        If Not cn Is Nothing Then
            If AttrText(cn.parentNode, "id") <> folderId Then
                cn.parentNode.RemoveChild cn
                fn.appendChild cn
                n = n + 1
            End If
        End If
    Next i
    If n > 0 Then CommitWrite Else Utils.ReleaseDbLock
    MoveClauses = n
    Exit Function
ErrorHandler:
    msg = Err.Description
    AbortWrite
    MsgBox "Ошибка при перемещении пунктов: " & msg, vbCritical, "ClauseBuddy"
End Function

Public Function DeleteClauses(ByVal ids As String) As Long
    Dim parts() As String
    Dim i As Long, n As Long
    Dim cn As Object
    Dim msg As String
    On Error GoTo ErrorHandler
    If Not BeginWrite() Then Exit Function
    parts = Split(ids, ",")
    For i = LBound(parts) To UBound(parts)
        Set cn = FindClauseNode(Trim$(parts(i)))
        If Not cn Is Nothing Then
            cn.parentNode.RemoveChild cn
            n = n + 1
        End If
    Next i
    If n > 0 Then CommitWrite Else Utils.ReleaseDbLock
    DeleteClauses = n
    Exit Function
ErrorHandler:
    msg = Err.Description
    AbortWrite
    MsgBox "Ошибка при удалении пунктов: " & msg, vbCritical, "ClauseBuddy"
End Function

' Проставить (или убрать) атрибут у нескольких пунктов
Public Function SetAttributeBulk(ByVal ids As String, ByVal attrName As String, ByVal attrValue As String, ByVal removeIt As Boolean) As Long
    Dim parts() As String, lines() As String, f() As String
    Dim i As Long, k As Long, n As Long
    Dim cn As Object
    Dim result As String, msg As String
    On Error GoTo ErrorHandler
    If Trim$(attrName) = "" Then Exit Function
    If Not BeginWrite() Then Exit Function
    parts = Split(ids, ",")
    For i = LBound(parts) To UBound(parts)
        Set cn = FindClauseNode(Trim$(parts(i)))
        If Not cn Is Nothing Then
            result = ""
            lines = Split(ReadAttributes(cn), vbLf)
            For k = LBound(lines) To UBound(lines)
                f = Split(lines(k), ChrW$(31))
                If UBound(f) >= 1 Then
                    If f(0) <> attrName Then result = result & IIf(result = "", "", vbLf) & lines(k)
                End If
            Next k
            If Not removeIt Then result = result & IIf(result = "", "", vbLf) & attrName & ChrW$(31) & attrValue
            WriteAttrsText cn, result
            n = n + 1
        End If
    Next i
    If n > 0 Then CommitWrite Else Utils.ReleaseDbLock
    SetAttributeBulk = n
    Exit Function
ErrorHandler:
    msg = Err.Description
    AbortWrite
    MsgBox "Ошибка при изменении атрибутов: " & msg, vbCritical, "ClauseBuddy"
End Function

' Перенос пункта в другую папку (перетаскивание карточки на папку)
Public Function MoveClause(ByVal clauseId As String, ByVal folderId As String) As Boolean
    Dim cn As Object, fn As Object
    Dim msg As String
    On Error GoTo ErrorHandler
    If Not BeginWrite() Then Exit Function

    Set cn = FindClauseNode(clauseId)
    Set fn = FindFolderNode(folderId)
    If cn Is Nothing Or fn Is Nothing Then
        Utils.ReleaseDbLock
        MsgBox "Пункт или папка не найдены (возможно, их изменил другой пользователь).", vbExclamation, "ClauseBuddy"
        Exit Function
    End If
    If AttrText(cn.parentNode, "id") = folderId Then      ' уже в этой папке
        Utils.ReleaseDbLock
        MoveClause = True
        Exit Function
    End If

    cn.parentNode.RemoveChild cn
    fn.appendChild cn
    CommitWrite
    MoveClause = True
    Exit Function

ErrorHandler:
    msg = Err.Description
    AbortWrite
    MsgBox "Ошибка при перемещении пункта: " & msg, vbCritical, "ClauseBuddy"
End Function

Public Function GetLibraryJson() As String
    Dim all As New Collection
    Dim node As Object
    If isLoaded Then
        RefreshIfChanged
        If libJsonCache <> "" Then
            GetLibraryJson = libJsonCache
            Exit Function
        End If
        For Each node In xmlDoc.SelectNodes("//clause")
            all.Add MapNodeToModel(node, False)
        Next node
    End If
    GetLibraryJson = "{""folders"":" & GetFoldersJson() & _
                     ",""clauses"":" & Utils.ClausesToJson(all) & _
                     ",""defs"":" & GetAttributeDefsJson() & "}"
    If isLoaded Then libJsonCache = GetLibraryJson
End Function

' Определения атрибутов: [{"name":"formalness","type":"stars"}, ...]; типы: stars, yesno, tag, number
Public Function GetAttributeDefsJson() As String
    Dim node As Object
    Dim s As String
    If isLoaded Then
        For Each node In xmlDoc.SelectNodes("/*/attribute-defs/attr-def")
            s = s & IIf(s = "", "", ",") & "{""name"":""" & Utils.EscapeJsonString(AttrText(node, "name")) & """," & _
                """type"":""" & Utils.EscapeJsonString(AttrText(node, "type")) & """}"
        Next node
    End If
    GetAttributeDefsJson = "[" & s & "]"
End Function

Public Function GetAttributeType(ByVal attrName As String) As String
    Dim node As Object
    If Not isLoaded Then Exit Function
    Set node = xmlDoc.SelectSingleNode("/*/attribute-defs/attr-def[@name=" & Utils.XPathLiteral(attrName) & "]")
    If Not node Is Nothing Then GetAttributeType = AttrText(node, "type")
End Function

' Новый атрибут (или смена типа существующего). Типы: stars, yesno, tag, number
Public Function AddAttributeDef(ByVal attrName As String, ByVal attrType As String) As Boolean
    Dim defs As Object, node As Object
    On Error GoTo ErrorHandler
    attrName = Trim$(attrName)
    If attrName = "" Then Exit Function
    If attrType <> "stars" And attrType <> "yesno" And attrType <> "tag" And attrType <> "number" Then attrType = "tag"
    If Not BeginWrite() Then Exit Function

    Set defs = xmlDoc.SelectSingleNode("/*/attribute-defs")
    If defs Is Nothing Then
        Set defs = xmlDoc.createElement("attribute-defs")
        xmlDoc.DocumentElement.InsertBefore defs, xmlDoc.DocumentElement.firstChild
    End If
    Set node = defs.SelectSingleNode("attr-def[@name=" & Utils.XPathLiteral(attrName) & "]")
    If node Is Nothing Then
        Set node = xmlDoc.createElement("attr-def")
        node.setAttribute "name", attrName
        defs.appendChild node
    End If
    node.setAttribute "type", attrType

    CommitWrite
    AddAttributeDef = True
    Exit Function

ErrorHandler:
    Dim msg As String
    msg = Err.Description
    AbortWrite
    MsgBox "Ошибка при добавлении атрибута: " & msg, vbCritical, "ClauseBuddy"
End Function

Private Function ChildText(ByVal node As Object, ByVal childName As String) As String
    Dim child As Object
    Set child = node.SelectSingleNode(childName)
    If Not child Is Nothing Then ChildText = child.text
End Function

Private Function ReadAttributes(ByVal node As Object) As String
    Dim a As Object
    Dim s As String
    For Each a In node.SelectNodes("attributes/attr")
        s = s & IIf(s = "", "", vbLf) & AttrText(a, "name") & ChrW$(31) & AttrText(a, "value")
    Next a
    ReadAttributes = s
End Function

' Ключевые слова, описание, комментарии и атрибуты пункта
Private Sub WriteExtraFields(ByVal node As Object, ByVal clause As ClauseModel)
    SetOptionalText node, "keywords", clause.Keywords
    SetOptionalText node, "description", clause.Description
    SetOptionalText node, "comments", clause.Comments

    WriteAttrsText node, clause.AttrsText
End Sub

' Атрибуты пункта из текста "имя<US>значение" (строки через LF)
Private Sub WriteAttrsText(ByVal node As Object, ByVal attrsText As String)
    Dim attrsNode As Object, a As Object, old As Object
    Dim lines() As String, f() As String
    Dim i As Long

    Set old = node.SelectSingleNode("attributes")
    If Not old Is Nothing Then node.RemoveChild old
    If Trim$(attrsText) = "" Then Exit Sub

    Set attrsNode = xmlDoc.createElement("attributes")
    lines = Split(Replace(attrsText, vbCrLf, vbLf), vbLf)
    For i = LBound(lines) To UBound(lines)
        f = Split(lines(i), ChrW$(31))
        If UBound(f) >= 1 Then
            If Trim$(f(0)) <> "" Then
                Set a = xmlDoc.createElement("attr")
                a.setAttribute "name", Trim$(f(0))
                a.setAttribute "value", f(1)
                attrsNode.appendChild a
            End If
        End If
    Next i
    If attrsNode.childNodes.Length > 0 Then node.appendChild attrsNode
End Sub

' Текстовый элемент: создаётся при непустом значении, существующий обновляется
Private Sub SetOptionalText(ByVal node As Object, ByVal childName As String, ByVal value As String)
    Dim child As Object
    value = Replace(Replace(value, vbCrLf, vbLf), vbCr, vbLf)
    Set child = node.SelectSingleNode(childName)
    If child Is Nothing Then
        If Trim$(value) = "" Then Exit Sub
        Set child = xmlDoc.createElement(childName)
        node.appendChild child
    End If
    child.text = value
End Sub

' ==========================================
' ВСПОМОГАТЕЛЬНЫЕ
' ==========================================
' Вызывается только внутри BeginWrite/CommitWrite (под блокировкой и после перечитывания)
Private Function GenerateUniqueId() As String
    Dim node As Object
    Dim maxId As Double, v As Double
    Dim s As String
    ' облачная база: случайный ID, чтобы правки разных пользователей без сети не совпали по номеру
    If CloudSync.IsCloud() Then
        Do
            s = CloudSync.NewDocId()
        Loop Until FindById(s) Is Nothing
        GenerateUniqueId = s
        Exit Function
    End If

    For Each node In xmlDoc.SelectNodes("//*[@id]")
        s = node.getAttribute("id")
        If IsNumeric(s) Then
            v = CDbl(s)
            If v > maxId Then maxId = v
        End If
    Next node
    GenerateUniqueId = CStr(Fix(maxId) + 1)
End Function

' Записать текст в дочерний элемент (создать, если его нет)
Private Sub SetChildText(ByVal parentNode As Object, ByVal childName As String, ByVal textContent As String)
    Dim child As Object
    Set child = parentNode.SelectSingleNode(childName)
    If child Is Nothing Then
        Set child = xmlDoc.createElement(childName)
        InsertBeforeTechnicalTags parentNode, child
    End If
    child.text = textContent
End Sub

' Текст пункта хранится одним узлом; старые узлы <content level="N"> заменяются
Private Sub SaveContentNodes(ByVal clauseNode As Object, ByVal text As String, ByVal tagName As String)
    Dim oldNodes As Object, node As Object, newNode As Object

    Set oldNodes = clauseNode.SelectNodes(tagName)
    For Each node In oldNodes
        clauseNode.RemoveChild node
    Next node

    text = Replace(text, vbCrLf, vbLf)
    text = Replace(text, vbCr, vbLf)
    If Trim$(Replace(text, vbLf, "")) = "" Then Exit Sub

    Set newNode = xmlDoc.createElement(tagName)
    newNode.text = text
    InsertBeforeTechnicalTags clauseNode, newNode
End Sub

' Держим порядок: title, title-eng, content, content-eng, затем технические теги
Private Sub InsertBeforeTechnicalTags(ByVal parentNode As Object, ByVal newNode As Object)
    Dim ref As Object
    Set ref = parentNode.SelectSingleNode("condition|rate|description|favorite|tag")
    If newNode.nodeName = "condition" Or newNode.nodeName = "rate" Or newNode.nodeName = "description" _
       Or newNode.nodeName = "favorite" Or newNode.nodeName = "tag" Then Set ref = Nothing
    If ref Is Nothing Then
        parentNode.appendChild newNode
    Else
        parentNode.InsertBefore newNode, ref
    End If
End Sub
