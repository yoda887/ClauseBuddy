' UserForm: ContractForm_SearchByKeyword
' Библиотека пунктов (template.html): поиск, папки, фильтры - внутри страницы.
' Шаблон открывается напрямую из папки базы (так IE учитывает X-UA-Compatible и работает в режиме IE11),
' после загрузки VBA передаёт всю библиотеку одним JSON и выполняет команды страницы.
Option Explicit

Private Const PAGE_MODE As String = "search"
Private pageReady As Boolean
Private pendingTool As String      ' инструмент, запрошенный до загрузки страницы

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
    Me.Caption = "ClauseBuddy"
    Utils.EnsureBrowserEmulation
    Utils.WidenForm Me, 1.15
    Utils.DockFormRight Me
    ' Старые элементы формы не нужны - всё в HTML; веб-элемент на всю форму
    Utils.FillFormWithBrowser Me
    Utils.StartBackgroundTick        ' окно следует за рабочей областью Word

    If Not Utils.GetRepository().IsReady() Then Exit Sub
    On Error Resume Next
    Wb().Navigate Utils.PageUrl(Utils.TEMPLATE_BROWSE)
    If Err.Number <> 0 Then
        MsgBox "Не удалось загрузить шаблон: " & Utils.TemplatePath(Utils.TEMPLATE_BROWSE) & vbCrLf & Err.Description, vbCritical, "ClauseBuddy"
    End If
    On Error GoTo 0
End Sub

Private Sub WebBrowser1_DocumentComplete(ByVal pDisp As Object, URL As Variant)
    If Not pDisp Is Wb().Application Then Exit Sub
    If pageReady Then Exit Sub
    pageReady = True
    RunScript "initLibrary('" & Utils.EscapeJsString(Utils.GetRepository().GetLibraryJson()) & "', '" & PAGE_MODE & "');"
    RunScript "setCloudStatus('" & Utils.EscapeJsString(CloudSync.StatusJson()) & "');"
    If pendingTool <> "" Then
        Utils.RunTool pendingTool, Me
        pendingTool = ""
    End If
End Sub

' Инструменты работы с договором (Utils.OpenTool): похожие, поля документа, проверка
Public Sub QueueTool(ByVal tool As String)
    If pageReady Then
        Utils.RunTool tool, Me
    Else
        pendingTool = tool
    End If
End Sub

' Для Utils: выполнить JavaScript на странице и прочитать значение элемента страницы
Public Sub Exec(ByVal js As String)
    RunScript js
End Sub

Public Function PageValue(ByVal elementId As String) As String
    On Error Resume Next
    PageValue = Wb().Document.getElementById(elementId).Value
    Err.Clear
End Function

Private Sub UserForm_Activate()
    Utils.FillFormWithBrowser Me
    Utils.RoundFormCorners Me
End Sub

Private Sub UserForm_Resize()
    Utils.FillFormWithBrowser Me
End Sub

' Вызывается из Utils.NotifyDataChanged после изменений в базе
Public Sub RefreshView(Optional ByVal escapedJson As String = "")
    If Not pageReady Then Exit Sub
    If escapedJson = "" Then escapedJson = Utils.EscapeJsString(Utils.GetRepository().GetLibraryJson())
    RunScript "updateLibrary('" & escapedJson & "');"
End Sub

Private Sub RunScript(ByVal js As String)
    On Error Resume Next
    If Not Wb().Document Is Nothing Then
        Wb().Document.parentWindow.execScript js, "JavaScript"
    End If
    If Err.Number <> 0 Then Debug.Print "ClauseBuddy JS: " & Err.Description
    Err.Clear
End Sub

' Команды страницы: vba:команда:аргумент
Private Sub WebBrowser1_BeforeNavigate2(ByVal pDisp As Object, URL As Variant, Flags As Variant, _
    TargetFrameName As Variant, PostData As Variant, Headers As Variant, Cancel As Boolean)

    Dim urlString As String
    Dim p As Long

    urlString = CStr(URL)
    If LCase$(Left$(urlString, 4)) <> "vba:" Then Exit Sub
    Cancel = True

    urlString = Mid$(urlString, 5)
    p = InStr(urlString, ":")
    If p = 0 Then Exit Sub
    Utils.HandleLibraryCommand LCase$(Left$(urlString, p - 1)), Trim$(Mid$(urlString, p + 1)), Me
End Sub
