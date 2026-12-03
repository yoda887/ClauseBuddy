' Module: CloudSync
' База пунктов в Firestore (REST API) с полной локальной копией и правками без сети.
'
' Локальная копия - обычный clauses.xml в %LOCALAPPDATA%\ClauseBuddy\cloud\<проект>\ ;
' с ней работают все окна (XmlRepository). Рядом:
'   known.tsv     - состояние каждого документа на момент последней синхронизации
'                   (rev, updateTime, хэш содержимого, order, признак удаления и данные для корзины);
'   conflicts.xml - нерешённые конфликты (версия из базы).
' Синхронизация: 1) отправка - локальные документы, чей хэш отличается от known (новые, изменённые,
' удалённые), с условием updateTime (никто не менял документ с тех пор); 2) получение - лёгкий список
' (только rev, deleted) и дозагрузка изменённых документов.
' Пароль бота хранится в профиле пользователя, зашифрованный Windows DPAPI (без прав администратора).
Option Explicit

#If VBA7 Then
Private Type DATA_BLOB
    cbData As Long
    pbData As LongPtr
End Type
Private Declare PtrSafe Function CryptProtectData Lib "crypt32.dll" (ByRef pDataIn As DATA_BLOB, ByVal szDataDescr As LongPtr, ByVal pOptionalEntropy As LongPtr, ByVal pvReserved As LongPtr, ByVal pPromptStruct As LongPtr, ByVal dwFlags As Long, ByRef pDataOut As DATA_BLOB) As Long
Private Declare PtrSafe Function CryptUnprotectData Lib "crypt32.dll" (ByRef pDataIn As DATA_BLOB, ByVal ppszDataDescr As LongPtr, ByVal pOptionalEntropy As LongPtr, ByVal pvReserved As LongPtr, ByVal pPromptStruct As LongPtr, ByVal dwFlags As Long, ByRef pDataOut As DATA_BLOB) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal dest As LongPtr, ByVal src As LongPtr, ByVal cb As LongPtr)
Private Declare PtrSafe Function LocalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
#Else
Private Type DATA_BLOB
    cbData As Long
    pbData As Long
End Type
Private Declare Function CryptProtectData Lib "crypt32.dll" (ByRef pDataIn As DATA_BLOB, ByVal szDataDescr As Long, ByVal pOptionalEntropy As Long, ByVal pvReserved As Long, ByVal pPromptStruct As Long, ByVal dwFlags As Long, ByRef pDataOut As DATA_BLOB) As Long
Private Declare Function CryptUnprotectData Lib "crypt32.dll" (ByRef pDataIn As DATA_BLOB, ByVal ppszDataDescr As Long, ByVal pOptionalEntropy As Long, ByVal pvReserved As Long, ByVal pPromptStruct As Long, ByVal dwFlags As Long, ByRef pDataOut As DATA_BLOB) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal dest As Long, ByVal src As Long, ByVal cb As Long)
Private Declare Function LocalFree Lib "kernel32" (ByVal hMem As Long) As Long
#End If

Private Const CONFIG_FILE As String = "clausebuddy-cloud.ini"
Private Const REG_APP As String = "ClauseBuddy"
Private Const REG_CLOUD As String = "Cloud"
Private Const CRYPTPROTECT_UI_FORBIDDEN As Long = 1
Private Const SYNC_EVERY_SEC As Long = 60
Private Const RETRY_EVERY_SEC As Long = 30
Private Const PURGE_DAYS As Long = 30
Private Const US As String = vbTab

' Настройки (из файла в общей папке)
Private cfgRead As Single
Private cfgMode As String, cfgProject As String, cfgDatabase As String, cfgApiKey As String, cfgEmail As String

' Вход
Private idToken As String, refreshTok As String
Private botUid As String
Private idTokenExp As Date

' Состояние синхронизации
Private syncing As Boolean
Private pushRequested As Boolean
Private lastWriteAt As Date, lastSyncAt As Date, lastAttemptAt As Date
Private inStatusSync As Boolean
Private stState As String          ' ok | offline | auth | error | syncing | off
Private stText As String
Private stPending As Long, stConflicts As Long

' known.tsv в памяти: ключ "c:<id>" / "f:<id>" / "m:attributeDefs" -> Dictionary полей
Private known As Object
Private conflictsDoc As Object      ' conflicts.xml
Private syncStage As String         ' этап синхронизации (для текста ошибки)
Private deniedCount As Long, deniedIds As String   ' документы, которые правила не дают прочитать
Private listWay As Long             ' способ чтения списков (см. ListColl)

' ==========================================
' НАСТРОЙКИ
' ==========================================
Private Sub ReadConfig(Optional ByVal force As Boolean = False)
    Dim path As String, ln As String, k As String, v As String
    Dim f As Integer, p As Long
    If Not force And cfgRead <> 0 And Abs(Timer - cfgRead) < 30 Then Exit Sub
    cfgRead = Timer
    If cfgRead = 0 Then cfgRead = 0.01
    cfgMode = "file": cfgProject = "": cfgDatabase = "": cfgApiKey = "": cfgEmail = ""
    path = Utils.DataFolder() & "\" & CONFIG_FILE
    On Error GoTo Done
    If Dir$(path) = "" Then Exit Sub
    f = FreeFile
    Open path For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        p = InStr(ln, "=")
        If p > 0 And Left$(Trim$(ln), 1) <> "#" Then
            k = LCase$(Trim$(Left$(ln, p - 1)))
            v = Trim$(Mid$(ln, p + 1))
            Select Case k
                Case "mode": cfgMode = LCase$(v)
                Case "project": cfgProject = v
                Case "database": cfgDatabase = v
                Case "apikey": cfgApiKey = v
                Case "email": cfgEmail = v
            End Select
        End If
    Loop
    Close #f
    Exit Sub
Done:
    On Error Resume Next
    If f <> 0 Then Close #f
End Sub

Public Function IsCloud() As Boolean
    ReadConfig
    IsCloud = (cfgMode = "firestore" And cfgProject <> "" And cfgDatabase <> "" And cfgApiKey <> "" And cfgEmail <> "")
End Function

Private Sub WriteConfig(ByVal mode As String, ByVal project As String, ByVal database As String, ByVal apiKey As String, ByVal email As String)
    Dim f As Integer, path As String
    path = Utils.DataFolder() & "\" & CONFIG_FILE
    f = FreeFile
    Open path For Output As #f
    Print #f, "# ClauseBuddy: источник базы пунктов (file - clauses.xml в этой папке, firestore - облачная база)"
    Print #f, "# Пароль бота здесь не хранится: каждый пользователь вводит его один раз в окне подключения."
    Print #f, "mode=" & mode
    Print #f, "project=" & project
    Print #f, "database=" & database
    Print #f, "apikey=" & apiKey
    Print #f, "email=" & email
    Close #f
    ReadConfig True
End Sub

' Папка локальной копии: %LOCALAPPDATA%\ClauseBuddy\cloud\<проект>_<хэш базы>
Public Function CloudFolder() As String
    Dim fso As Object, base As String, sub1 As String, i As Long, ch As String, safe As String
    ReadConfig
    base = Environ$("LOCALAPPDATA")
    If base = "" Then base = Environ$("TEMP")
    For i = 1 To Len(cfgProject)
        ch = Mid$(cfgProject, i, 1)
        If ch Like "[A-Za-z0-9_-]" Then safe = safe & ch
    Next i
    sub1 = safe & "_" & Replace(Utils.TextHash(cfgDatabase), "-", "_")
    Set fso = CreateObject("Scripting.FileSystemObject")
    On Error Resume Next
    If Not fso.FolderExists(base & "\ClauseBuddy") Then fso.CreateFolder base & "\ClauseBuddy"
    If Not fso.FolderExists(base & "\ClauseBuddy\cloud") Then fso.CreateFolder base & "\ClauseBuddy\cloud"
    If Not fso.FolderExists(base & "\ClauseBuddy\cloud\" & sub1) Then fso.CreateFolder base & "\ClauseBuddy\cloud\" & sub1
    On Error GoTo 0
    CloudFolder = base & "\ClauseBuddy\cloud\" & sub1
End Function

Public Function MirrorPath() As String
    MirrorPath = CloudFolder() & "\clauses.xml"
End Function

' Пустая локальная копия (до первой синхронизации), чтобы окна открывались и без сети
Public Sub EnsureMirror()
    Dim doc As Object, path As String
    path = MirrorPath()
    If Dir$(path) <> "" Then Exit Sub
    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    doc.LoadXML "<?xml version=""1.0"" encoding=""UTF-8""?><clauses/>"
    doc.Save path
End Sub

' ==========================================
' ПАРОЛЬ (Windows DPAPI, профиль пользователя)
' ==========================================
Private Function Protect(ByVal plain As String, ByVal decrypt As Boolean) As String
    Dim inB As DATA_BLOB, outB As DATA_BLOB
    Dim b() As Byte, r() As Byte
    Dim ok As Long
    On Error GoTo Fail
    If decrypt Then b = FromBase64(plain) Else b = plain
    If UBound(b) < 0 Then Exit Function
    inB.cbData = UBound(b) + 1
    inB.pbData = VarPtr(b(0))
    If decrypt Then
        ok = CryptUnprotectData(inB, 0, 0, 0, 0, CRYPTPROTECT_UI_FORBIDDEN, outB)
    Else
        ok = CryptProtectData(inB, 0, 0, 0, 0, CRYPTPROTECT_UI_FORBIDDEN, outB)
    End If
    If ok = 0 Or outB.cbData = 0 Then Exit Function
    ReDim r(0 To outB.cbData - 1)
    CopyMemory VarPtr(r(0)), outB.pbData, outB.cbData
    LocalFree outB.pbData
    If decrypt Then Protect = r Else Protect = ToBase64(r)
    Exit Function
Fail:
    Protect = ""
End Function

Private Function ToBase64(ByRef b() As Byte) As String
    Dim el As Object
    Set el = CreateObject("MSXML2.DOMDocument.6.0").createElement("b")
    el.DataType = "bin.base64"
    el.nodeTypedValue = b
    ToBase64 = Replace(Replace(el.text, vbLf, ""), vbCr, "")
End Function

Private Function FromBase64(ByVal s As String) As Byte()
    Dim el As Object
    Set el = CreateObject("MSXML2.DOMDocument.6.0").createElement("b")
    el.DataType = "bin.base64"
    el.text = s
    FromBase64 = el.nodeTypedValue
End Function

Private Sub SavePassword(ByVal pwd As String)
    SaveSetting REG_APP, REG_CLOUD, "BotSecret", Protect(pwd, False)
End Sub

Private Function LoadPassword() As String
    Dim s As String
    s = GetSetting(REG_APP, REG_CLOUD, "BotSecret", "")
    If s <> "" Then LoadPassword = Protect(s, True)
End Function

Public Function HasPassword() As Boolean
    HasPassword = (GetSetting(REG_APP, REG_CLOUD, "BotSecret", "") <> "")
End Function

' ==========================================
' HTTP
' ==========================================
' False - нет связи (сеть, прокси); status/resp - ответ сервера
Private Function Http(ByVal method As String, ByVal url As String, ByVal body As String, _
                      ByVal contentType As String, ByRef status As Long, ByRef resp As String) As Boolean
    Dim x As Object
    On Error GoTo NoNet
    Set x = CreateObject("MSXML2.XMLHTTP.6.0")       ' настройки прокси Windows (как у браузера)
    x.Open method, url, False
    If contentType <> "" Then x.setRequestHeader "Content-Type", contentType
    If idToken <> "" And InStr(url, "firestore.googleapis.com") > 0 Then x.setRequestHeader "Authorization", "Bearer " & idToken
    If method = "GET" Then
        x.setRequestHeader "Cache-Control", "no-cache"
        x.setRequestHeader "If-Modified-Since", "Sat, 01 Jan 2000 00:00:00 GMT"
    End If
    If body = "" Then x.send Else x.send body
    status = x.status
    resp = x.responseText
    Http = (status <> 0 And status < 12000)          ' 12xxx - ошибки WinINet (нет сети)
    Exit Function
NoNet:
    status = 0
    resp = Err.Description
End Function

Private Function ErrStatus(ByVal resp As String) As String
    Dim j As Variant
    On Error Resume Next
    Set j = JsonLite.Parse(resp)
    ErrStatus = JsonLite.GetStr(j, "error.status")
    If ErrStatus = "" Then ErrStatus = JsonLite.GetStr(j, "error.message")
End Function

Private Function ErrMessage(ByVal resp As String) As String
    Dim j As Variant
    On Error Resume Next
    Set j = JsonLite.Parse(resp)
    ErrMessage = JsonLite.GetStr(j, "error.message")
    If ErrMessage = "" Then ErrMessage = Left$(resp, 200)
End Function

Private Function UrlEnc(ByVal s As String) As String
    Dim i As Long, ch As String, b() As Byte, k As Long, out As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[A-Za-z0-9._~-]" Then
            out = out & ch
        Else
            b = Utf8Bytes(ch)
            For k = 0 To UBound(b)
                out = out & "%" & Right$("0" & Hex$(b(k)), 2)
            Next k
        End If
    Next i
    UrlEnc = out
End Function

' Строка -> байты UTF-8 (без ADODB: ADODB.Stream на части машин даёт ошибку 3001)
Private Function Utf8Bytes(ByVal s As String) As Byte()
    Dim b() As Byte, i As Long, n As Long, c As Long, c2 As Long
    If Len(s) = 0 Then
        Utf8Bytes = b
        Exit Function
    End If
    ReDim b(0 To Len(s) * 3 + 3)
    i = 1
    Do While i <= Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        If c >= &HD800& And c <= &HDBFF& And i < Len(s) Then          ' суррогатная пара
            c2 = AscW(Mid$(s, i + 1, 1)) And &HFFFF&
            If c2 >= &HDC00& And c2 <= &HDFFF& Then
                c = &H10000 + (c - &HD800&) * &H400& + (c2 - &HDC00&)
                i = i + 1
            End If
        End If
        If c < &H80& Then
            b(n) = c: n = n + 1
        ElseIf c < &H800& Then
            b(n) = &HC0& Or (c \ &H40&): b(n + 1) = &H80& Or (c And &H3F&): n = n + 2
        ElseIf c < &H10000 Then
            b(n) = &HE0& Or (c \ &H1000&): b(n + 1) = &H80& Or ((c \ &H40&) And &H3F&): b(n + 2) = &H80& Or (c And &H3F&): n = n + 3
        Else
            If n + 4 > UBound(b) Then ReDim Preserve b(0 To UBound(b) + 16)
            b(n) = &HF0& Or (c \ &H40000): b(n + 1) = &H80& Or ((c \ &H1000&) And &H3F&)
            b(n + 2) = &H80& Or ((c \ &H40&) And &H3F&): b(n + 3) = &H80& Or (c And &H3F&): n = n + 4
        End If
        i = i + 1
    Loop
    ReDim Preserve b(0 To n - 1)
    Utf8Bytes = b
End Function

' Байты UTF-8 -> строка
Private Function Utf8String(ByRef b() As Byte) As String
    Dim out As String, i As Long, n As Long, c As Long, last As Long
    On Error Resume Next
    last = -1
    last = UBound(b)
    On Error GoTo 0
    If last < 0 Then Exit Function
    out = Space$(last + 1)
    i = 0
    If last >= 2 Then
        If b(0) = &HEF And b(1) = &HBB And b(2) = &HBF Then i = 3          ' BOM
    End If
    Do While i <= last
        c = b(i)
        If c < &H80 Then
            i = i + 1
        ElseIf c < &HE0 And i + 1 <= last Then
            c = ((c And &H1F) * &H40&) Or (b(i + 1) And &H3F): i = i + 2
        ElseIf c < &HF0 And i + 2 <= last Then
            c = ((c And &HF) * &H1000&) Or ((b(i + 1) And &H3F) * &H40&) Or (b(i + 2) And &H3F): i = i + 3
        ElseIf i + 3 <= last Then
            c = ((c And &H7) * &H40000) Or ((b(i + 1) And &H3F) * &H1000&) Or ((b(i + 2) And &H3F) * &H40&) Or (b(i + 3) And &H3F): i = i + 4
        Else
            c = &HFFFD&: i = i + 1
        End If
        If c >= &H10000 Then
            c = c - &H10000
            n = n + 1: Mid$(out, n, 1) = ChrW$(&HD800& + (c \ &H400&))
            n = n + 1: Mid$(out, n, 1) = ChrW$(&HDC00& + (c And &H3FF&))
        Else
            n = n + 1: Mid$(out, n, 1) = ChrW$(c)
        End If
    Loop
    Utf8String = Left$(out, n)
End Function

' JSON-строка с экранированием всех управляющих символов
Private Function JStr(ByVal s As String) As String
    Dim i As Long, c As Long, out As String, seg As Long
    s = Replace(s, "\", "\\")
    s = Replace(s, """", "\""")
    s = Replace(s, vbCrLf, vbLf)
    s = Replace(s, vbLf, "\n")
    s = Replace(s, vbCr, "\n")
    s = Replace(s, vbTab, "\t")
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If c >= 0 And c < 32 Then
            out = out & Mid$(s, seg + 1, i - 1 - seg) & "\u" & Right$("000" & Hex$(c), 4)
            seg = i
        End If
    Next i
    JStr = """" & out & Mid$(s, seg + 1) & """"
End Function

' ==========================================
' ВХОД (Firebase Auth: Email/Password, обновление токена)
' ==========================================
Private Function EnsureToken(Optional ByVal pwd As String = "") As Boolean
    Dim st As Long, resp As String, j As Variant
    If pwd = "" And idToken <> "" And Now < idTokenExp Then EnsureToken = True: Exit Function
    If pwd = "" And refreshTok <> "" Then
        If Http("POST", "https://securetoken.googleapis.com/v1/token?key=" & UrlEnc(cfgApiKey), _
                "grant_type=refresh_token&refresh_token=" & UrlEnc(refreshTok), "application/x-www-form-urlencoded", st, resp) Then
            If st = 200 Then
                Set j = JsonLite.Parse(resp)
                idToken = JsonLite.GetStr(j, "id_token")
                refreshTok = JsonLite.GetStr(j, "refresh_token")
                If JsonLite.GetStr(j, "user_id") <> "" Then botUid = JsonLite.GetStr(j, "user_id")
                idTokenExp = Now + TimeSerial(0, 0, Val(JsonLite.GetStr(j, "expires_in")) - 120)
                EnsureToken = (idToken <> "")
                Exit Function
            End If
        Else
            SetState "offline", "Нет связи с базой"
            Exit Function
        End If
    End If
    If pwd = "" Then pwd = LoadPassword()
    If pwd = "" Then
        SetState "auth", "Нужен пароль бота (Инструменты > Подключение к базе)"
        Exit Function
    End If
    idToken = ""
    If Not Http("POST", "https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword?key=" & UrlEnc(cfgApiKey), _
                "{""email"":" & JStr(cfgEmail) & ",""password"":" & JStr(pwd) & ",""returnSecureToken"":true}", _
                "application/json", st, resp) Then
        SetState "offline", "Нет связи с базой"
        Exit Function
    End If
    If st <> 200 Then
        SetState "auth", "Вход не выполнен: " & ErrMessage(resp)
        Exit Function
    End If
    Set j = JsonLite.Parse(resp)
    idToken = JsonLite.GetStr(j, "idToken")
    refreshTok = JsonLite.GetStr(j, "refreshToken")
    botUid = JsonLite.GetStr(j, "localId")
    idTokenExp = Now + TimeSerial(0, 0, Val(JsonLite.GetStr(j, "expiresIn")) - 120)
    EnsureToken = (idToken <> "")
End Function

Private Function DocsBase() As String
    DocsBase = "https://firestore.googleapis.com/v1/projects/" & cfgProject & "/databases/" & cfgDatabase & "/documents"
End Function

Private Function DocName(ByVal coll As String, ByVal id As String) As String
    DocName = "projects/" & cfgProject & "/databases/" & cfgDatabase & "/documents/" & coll & "/" & id
End Function

Private Function CollOf(ByVal kind As String) As String
    Select Case kind
        Case "c": CollOf = "clauses"
        Case "f": CollOf = "folders"
        Case Else: CollOf = "meta"
    End Select
End Function

' ==========================================
' ЗНАЧЕНИЯ FIRESTORE
' ==========================================
Private Function FvStr(ByVal s As String) As String
    FvStr = "{""stringValue"":" & JStr(s) & "}"
End Function
Private Function FvBool(ByVal b As Boolean) As String
    FvBool = "{""booleanValue"":" & IIf(b, "true", "false") & "}"
End Function
Private Function FvInt(ByVal n As Double) As String
    FvInt = "{""integerValue"":""" & Format$(n, "0") & """}"
End Function
Private Function FvNum(ByVal n As Double) As String
    FvNum = "{""doubleValue"":" & Trim$(Str$(n)) & "}"
End Function
Private Function FvNull() As String
    FvNull = "{""nullValue"":null}"
End Function
Private Function FvArr(ByVal items As Collection) As String
    Dim s As String, it As Variant
    For Each it In items
        s = s & IIf(s = "", "", ",") & FvStr(CStr(it))
    Next it
    FvArr = "{""arrayValue"":{""values"":[" & s & "]}}"
End Function

' Значение поля документа -> строка ("" если нет); массив строк -> через ", "; map -> "имя<US>значение" строками
Private Function FieldText(ByVal fields As Variant, ByVal fname As String) As String
    Dim v As Variant, it As Variant, k As Variant, s As String
    If Not IsObject(fields) Then Exit Function
    If fields Is Nothing Then Exit Function
    If Not fields.Exists(fname) Then Exit Function
    Set v = fields(fname)
    If v.Exists("stringValue") Then
        FieldText = v("stringValue")
    ElseIf v.Exists("booleanValue") Then
        FieldText = IIf(v("booleanValue"), "1", "0")
    ElseIf v.Exists("integerValue") Then
        FieldText = CStr(v("integerValue"))
    ElseIf v.Exists("doubleValue") Then
        FieldText = Trim$(Str$(v("doubleValue")))
    ElseIf v.Exists("timestampValue") Then
        FieldText = v("timestampValue")
    ElseIf v.Exists("arrayValue") Then
        If v("arrayValue").Exists("values") Then
            For Each it In v("arrayValue")("values")
                If it.Exists("stringValue") Then s = s & IIf(s = "", "", ", ") & it("stringValue")
            Next it
        End If
        FieldText = s
    ElseIf v.Exists("mapValue") Then
        ' время, записанное объектом {"_firestoreTimestamp": "..."} (если веб-приложение сохранило так)
        If v("mapValue").Exists("fields") Then
            If v("mapValue")("fields").Exists("_firestoreTimestamp") Then
                FieldText = FieldText(v("mapValue")("fields"), "_firestoreTimestamp")
                Exit Function
            End If
        End If
        If v("mapValue").Exists("fields") Then
            For Each k In v("mapValue")("fields").Keys
                Set it = v("mapValue")("fields")(k)
                If it.Exists("stringValue") Then
                    s = s & IIf(s = "", "", vbLf) & k & ChrW$(31) & it("stringValue")
                ElseIf it.Exists("integerValue") Then
                    s = s & IIf(s = "", "", vbLf) & k & ChrW$(31) & it("integerValue")
                ElseIf it.Exists("doubleValue") Then
                    s = s & IIf(s = "", "", vbLf) & k & ChrW$(31) & Trim$(Str$(it("doubleValue")))
                ElseIf it.Exists("booleanValue") Then
                    s = s & IIf(s = "", "", vbLf) & k & ChrW$(31) & IIf(it("booleanValue"), "1", "0")
                End If
            Next k
        End If
        FieldText = s
    End If
End Function

Private Function FieldNum(ByVal fields As Variant, ByVal fname As String) As Double
    FieldNum = Val(FieldText(fields, fname))
End Function

' "2026-11-26T10:00:00.123Z" -> Date (UTC)
Private Function TsToDate(ByVal ts As String) As Date
    On Error Resume Next
    If Len(ts) < 19 Then Exit Function
    TsToDate = DateSerial(Val(Mid$(ts, 1, 4)), Val(Mid$(ts, 6, 2)), Val(Mid$(ts, 9, 2))) + _
               TimeSerial(Val(Mid$(ts, 12, 2)), Val(Mid$(ts, 15, 2)), Val(Mid$(ts, 18, 2)))
End Function

Private Function DocIdOf(ByVal docPath As String) As String
    DocIdOf = Mid$(docPath, InStrRev(docPath, "/") + 1)
End Function

' ==========================================
' KNOWN.TSV - СОСТОЯНИЕ НА МОМЕНТ ПОСЛЕДНЕЙ СИНХРОНИЗАЦИИ
' ==========================================
' kind id rev updateTime hash order deleted deletedAt name deletedBy deleteGroup parent
Private Function KnownKeys() As Variant
    KnownKeys = Array("kind", "id", "rev", "ut", "hash", "order", "deleted", "deletedAt", "name", "deletedBy", "group", "parent")
End Function

Private Sub LoadKnown()
    Dim txt As String, parts() As String, keys As Variant, d As Object, i As Long, path As String
    Dim rows() As String, r As Long
    Set known = CreateObject("Scripting.Dictionary")
    path = CloudFolder() & "\known.tsv"
    If Dir$(path) = "" Then Exit Sub
    keys = KnownKeys()
    txt = ReadUtf8(path)
    rows = Split(Replace(txt, vbCrLf, vbLf), vbLf)
    For r = 0 To UBound(rows)
        If rows(r) <> "" Then
            parts = Split(rows(r), US)
            Set d = CreateObject("Scripting.Dictionary")
            For i = 0 To UBound(keys)
                If i <= UBound(parts) Then d(keys(i)) = Unesc(parts(i)) Else d(keys(i)) = ""
            Next i
            Set known(d("kind") & ":" & d("id")) = d
        End If
    Next r
End Sub

Private Sub SaveKnown()
    Dim k As Variant, d As Object, keys As Variant, i As Long, out As String, rowS As String
    keys = KnownKeys()
    For Each k In known.Keys
        Set d = known(k)
        rowS = ""
        For i = 0 To UBound(keys)
            rowS = rowS & IIf(i = 0, "", US) & Esc(CStr(d(keys(i))))
        Next i
        out = out & rowS & vbLf
    Next k
    WriteUtf8 CloudFolder() & "\known.tsv", out
End Sub

Private Function Esc(ByVal s As String) As String
    Esc = Replace(Replace(Replace(Replace(s, "\", "\\"), vbTab, "\t"), vbLf, "\n"), vbCr, "")
End Function
Private Function Unesc(ByVal s As String) As String
    s = Replace(s, "\\", ChrW$(1))
    s = Replace(Replace(s, "\t", vbTab), "\n", vbLf)
    Unesc = Replace(s, ChrW$(1), "\")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim f As Integer, b() As Byte
    On Error Resume Next
    Kill path & ".tmp"
    On Error GoTo 0
    f = FreeFile
    Open path & ".tmp" For Binary Access Write As #f
    If Len(text) > 0 Then
        b = Utf8Bytes(text)
        Put #f, , b
    End If
    Close #f
    On Error Resume Next
    Kill path
    On Error GoTo 0
    Name path & ".tmp" As path
End Sub

Private Function ReadUtf8(ByVal path As String) As String
    Dim f As Integer, b() As Byte, size As Long
    f = FreeFile
    Open path For Binary Access Read As #f
    size = LOF(f)
    If size > 0 Then
        ReDim b(0 To size - 1)
        Get #f, , b
    End If
    Close #f
    If size > 0 Then ReadUtf8 = Utf8String(b)
End Function

Private Function KnownGet(ByVal key As String) As Object
    If known.Exists(key) Then Set KnownGet = known(key)
End Function

Private Function KnownNew(ByVal kind As String, ByVal id As String) As Object
    Dim d As Object, keys As Variant, i As Long
    keys = KnownKeys()
    Set d = CreateObject("Scripting.Dictionary")
    For i = 0 To UBound(keys)
        d(keys(i)) = ""
    Next i
    d("kind") = kind: d("id") = id
    Set known(kind & ":" & id) = d
    Set KnownNew = d
End Function

' ==========================================
' ЛОКАЛЬНЫЕ ДОКУМЕНТЫ (из clauses.xml)
' ==========================================
Private Function NodeAttr(ByVal node As Object, ByVal nm As String) As String
    If node Is Nothing Then Exit Function
    If node.Attributes Is Nothing Then Exit Function
    If Not node.Attributes.getNamedItem(nm) Is Nothing Then NodeAttr = node.Attributes.getNamedItem(nm).text
End Function

Private Function ChildT(ByVal node As Object, ByVal nm As String) As String
    Dim c As Object
    Set c = node.SelectSingleNode(nm)
    If Not c Is Nothing Then ChildT = Replace(c.text, vbCrLf, vbLf)
End Function

Private Function IsFolderNode(ByVal n As Object) As Boolean
    If n Is Nothing Then Exit Function
    If n.NodeType <> 1 Then Exit Function
    IsFolderNode = (InStr(1, LCase$(n.nodeName), "folder") > 0)
End Function

Private Function ParentFolderId(ByVal n As Object) As String
    If IsFolderNode(n.parentNode) Then ParentFolderId = NodeAttr(n.parentNode, "id")
End Function

Private Function ClauseAttrs(ByVal node As Object) As String
    Dim a As Object, s As String
    For Each a In node.SelectNodes("attributes/attr")
        s = s & IIf(s = "", "", vbLf) & NodeAttr(a, "name") & ChrW$(31) & NodeAttr(a, "value")
    Next a
    ClauseAttrs = s
End Function

' Содержимое пункта в одном виде для хэша и отправки
Private Function ClauseRecord(ByVal node As Object) As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("id") = NodeAttr(node, "id")
    d("name") = NodeAttr(node, "name")
    d("folderId") = ParentFolderId(node)
    d("titleRu") = ChildT(node, "title")
    d("titleEn") = ChildT(node, "title-eng")
    d("contentRu") = ContentText(node, "content")
    d("contentEn") = ContentText(node, "content-eng")
    d("description") = ChildT(node, "description")
    d("comments") = ChildT(node, "comments")
    d("keywords") = ChildT(node, "keywords")
    d("conditionRule") = ChildT(node, "condition")
    d("rate") = ChildT(node, "rate")
    d("isFavorite") = IIf(Trim$(ChildT(node, "favorite")) = "1", "1", "0")
    d("attributes") = ClauseAttrs(node)
    Set ClauseRecord = d
End Function

' Текст пункта: старый формат <content level="N"> переводится в номера, как в XmlRepository
Private Function ContentText(ByVal node As Object, ByVal tagName As String) As String
    Dim nodes As Object, n As Object, counters(1 To 9) As Long, s As String, lvl As Long
    Set nodes = node.SelectNodes(tagName)
    If nodes.Length = 0 Then Exit Function
    If nodes.Length = 1 Then
        If nodes.Item(0).Attributes.getNamedItem("level") Is Nothing Then
            ContentText = Replace(nodes.Item(0).text, vbCrLf, vbLf)
            Exit Function
        End If
    End If
    For Each n In nodes
        lvl = 1
        If Not n.Attributes.getNamedItem("level") Is Nothing Then lvl = Val(n.Attributes.getNamedItem("level").text)
        If lvl < 1 Then lvl = 1
        s = s & IIf(s = "", "", vbLf) & Utils.NextOutlineNumber(counters, lvl) & " " & Trim$(n.text)
    Next n
    ContentText = s
End Function

Private Function FolderRecord(ByVal node As Object) As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("id") = NodeAttr(node, "id")
    d("name") = NodeAttr(node, "name")
    d("parentId") = ParentFolderId(node)
    Set FolderRecord = d
End Function

Private Function RecordHash(ByVal d As Object) As String
    Dim k As Variant, s As String
    For Each k In d.Keys
        s = s & k & "=" & d(k) & ChrW$(30)
    Next k
    RecordHash = Utils.TextHash(s)
End Function

Private Function DefsText(ByVal doc As Object) As String
    Dim n As Object, s As String
    For Each n In doc.SelectNodes("/*/attribute-defs/attr-def")
        s = s & NodeAttr(n, "name") & ChrW$(31) & NodeAttr(n, "type") & vbLf
    Next n
    DefsText = s
End Function

' ==========================================
' ПРИМЕНЕНИЕ ДОКУМЕНТОВ ИЗ БАЗЫ К ЛОКАЛЬНОЙ КОПИИ
' ==========================================
Private Function FindNode(ByVal doc As Object, ByVal kind As String, ByVal id As String) As Object
    If kind = "c" Then
        Set FindNode = doc.SelectSingleNode("//clause[@id=" & Utils.XPathLiteral(id) & "]")
    Else
        Set FindNode = doc.SelectSingleNode("//*[@id=" & Utils.XPathLiteral(id) & " and local-name() != 'clause']")
    End If
End Function

Private Sub SetKid(ByVal doc As Object, ByVal node As Object, ByVal nm As String, ByVal value As String, ByVal keepEmpty As Boolean)
    Dim c As Object
    Set c = node.SelectSingleNode(nm)
    If value = "" And Not keepEmpty Then
        If Not c Is Nothing Then node.RemoveChild c
        Exit Sub
    End If
    If c Is Nothing Then
        Set c = doc.createElement(nm)
        node.appendChild c
    End If
    c.text = value
End Sub

' Узел-родитель для папки/пункта (нет такой папки - корень)
Private Function ParentNodeFor(ByVal doc As Object, ByVal folderId As String) As Object
    If folderId <> "" Then Set ParentNodeFor = FindNode(doc, "f", folderId)
    If ParentNodeFor Is Nothing Then Set ParentNodeFor = doc.DocumentElement
End Function

' Поставить узел среди соседей того же вида по order (из known)
Private Sub PlaceByOrder(ByVal parent As Object, ByVal node As Object, ByVal kind As String, ByVal order As Double)
    Dim sib As Object, ko As Object, beforeNode As Object
    For Each sib In parent.childNodes
        If sib.NodeType = 1 And Not sib Is node Then
            If (kind = "c" And sib.nodeName = "clause") Or (kind = "f" And IsFolderNode(sib)) Then
                Set ko = KnownGet(kind & ":" & NodeAttr(sib, "id"))
                If Not ko Is Nothing Then
                    If ko("order") <> "" Then
                        If Val(ko("order")) > order Then Set beforeNode = sib: Exit For
                    End If
                End If
            ElseIf kind = "f" And sib.nodeName = "clause" Then
                Set beforeNode = sib: Exit For               ' папки идут перед пунктами
            End If
        End If
    Next sib
    If Not node.parentNode Is Nothing Then node.parentNode.RemoveChild node
    If beforeNode Is Nothing Then parent.appendChild node Else parent.InsertBefore node, beforeNode
End Sub

Private Sub ApplyClause(ByVal doc As Object, ByVal id As String, ByVal fields As Object)
    Dim node As Object, attrsNode As Object, a As Object, lines() As String, f() As String, i As Long
    Dim kw As String
    Set node = FindNode(doc, "c", id)
    If node Is Nothing Then
        Set node = doc.createElement("clause")
        node.setAttribute "id", id
        doc.DocumentElement.appendChild node
    End If
    node.setAttribute "name", FieldText(fields, "name")
    SetKid doc, node, "title", FieldText(fields, "titleRu"), True
    SetKid doc, node, "title-eng", FieldText(fields, "titleEn"), True
    ' текст - одним узлом (старые <content level> удаляются)
    Dim old As Object
    For Each old In node.SelectNodes("content")
        node.RemoveChild old
    Next old
    For Each old In node.SelectNodes("content-eng")
        node.RemoveChild old
    Next old
    If Trim$(Replace(FieldText(fields, "contentRu"), vbLf, "")) <> "" Then SetKid doc, node, "content", FieldText(fields, "contentRu"), True
    If Trim$(Replace(FieldText(fields, "contentEn"), vbLf, "")) <> "" Then SetKid doc, node, "content-eng", FieldText(fields, "contentEn"), True
    SetKid doc, node, "condition", FieldText(fields, "conditionRule"), True
    SetKid doc, node, "rate", FieldText(fields, "rate"), True
    SetKid doc, node, "description", FieldText(fields, "description"), True
    SetKid doc, node, "favorite", IIf(FieldText(fields, "isFavorite") = "1", "1", "0"), True
    kw = FieldText(fields, "keywords")
    SetKid doc, node, "keywords", kw, False
    SetKid doc, node, "comments", FieldText(fields, "comments"), False
    Set attrsNode = node.SelectSingleNode("attributes")
    If Not attrsNode Is Nothing Then node.RemoveChild attrsNode
    If FieldText(fields, "attributes") <> "" Then
        Set attrsNode = doc.createElement("attributes")
        lines = Split(FieldText(fields, "attributes"), vbLf)
        For i = 0 To UBound(lines)
            f = Split(lines(i), ChrW$(31))
            If UBound(f) >= 1 Then
                Set a = doc.createElement("attr")
                a.setAttribute "name", f(0)
                a.setAttribute "value", f(1)
                attrsNode.appendChild a
            End If
        Next i
        node.appendChild attrsNode
    End If
    PlaceByOrder ParentNodeFor(doc, FieldText(fields, "folderId")), node, "c", FieldNum(fields, "order")
End Sub

Private Sub ApplyFolder(ByVal doc As Object, ByVal id As String, ByVal fields As Object)
    Dim node As Object, parent As Object, depth As Long, p As Object
    Set node = FindNode(doc, "f", id)
    Set parent = ParentNodeFor(doc, FieldText(fields, "parentId"))
    ' нельзя вложить папку в саму себя или в свою подпапку
    If Not node Is Nothing Then
        Set p = parent
        Do While IsFolderNode(p)
            If p Is node Then Set parent = doc.DocumentElement: Exit Do
            Set p = p.parentNode
        Loop
    End If
    If node Is Nothing Then
        Set p = parent: depth = 1
        Do While IsFolderNode(p)
            depth = depth + 1
            Set p = p.parentNode
        Loop
        Set node = doc.createElement("folder-" & depth)
        node.setAttribute "id", id
        parent.appendChild node
    End If
    node.setAttribute "name", FieldText(fields, "name")
    PlaceByOrder parent, node, "f", FieldNum(fields, "order")
End Sub

Private Sub ApplyDefs(ByVal doc As Object, ByVal fields As Object)
    Dim defs As Object, n As Object, it As Variant, f As Object
    Set defs = doc.SelectSingleNode("/*/attribute-defs")
    If defs Is Nothing Then
        Set defs = doc.createElement("attribute-defs")
        doc.DocumentElement.InsertBefore defs, doc.DocumentElement.firstChild
    End If
    Do While defs.childNodes.Length > 0
        defs.RemoveChild defs.firstChild
    Loop
    If Not fields.Exists("defs") Then Exit Sub
    If Not fields("defs").Exists("arrayValue") Then Exit Sub
    If Not fields("defs")("arrayValue").Exists("values") Then Exit Sub
    For Each it In fields("defs")("arrayValue")("values")
        If it.Exists("mapValue") Then
            Set f = it("mapValue")("fields")
            Set n = doc.createElement("attr-def")
            n.setAttribute "name", FieldText(f, "name")
            n.setAttribute "type", FieldText(f, "type")
            defs.appendChild n
        End If
    Next it
End Sub

' Удаление из локальной копии. Содержимое удаляемой папки поднимается в корень: если в базе оно
' удалено тоже, его удаление придёт в этой же синхронизации; если нет - пункты не пропадут.
Private Sub RemoveLocal(ByVal doc As Object, ByVal kind As String, ByVal id As String)
    Dim node As Object, c As Object
    Set node = FindNode(doc, kind, id)
    If node Is Nothing Then Exit Sub
    If kind = "f" Then
        For Each c In node.SelectNodes("./*[@id]")
            doc.DocumentElement.appendChild c
        Next c
    End If
    node.parentNode.RemoveChild node
End Sub

' После получения: документы, пришедшие раньше своей папки, - на место (кроме изменённых локально)
Private Sub FixParents(ByVal doc As Object)
    Dim key As Variant, k As Object, node As Object, parent As Object, kind As String
    For Each key In known.Keys
        Set k = known(key)
        kind = k("kind")
        If kind <> "m" And k("deleted") <> "1" Then
            Set node = FindNode(doc, kind, k("id"))
            If Not node Is Nothing Then
                If ParentFolderId(node) <> k("parent") And k("hash") = LocalHash(node, kind) Then
                    Set parent = Nothing
                    If k("parent") <> "" Then Set parent = FindNode(doc, "f", k("parent"))
                    If Not parent Is Nothing Or k("parent") = "" Then
                        If parent Is Nothing Then Set parent = doc.DocumentElement
                        PlaceByOrder parent, node, kind, Val(k("order"))
                        k("hash") = LocalHash(node, kind)
                    End If
                End If
            End If
        End If
    Next key
End Sub

Private Function LocalHash(ByVal node As Object, ByVal kind As String) As String
    If kind = "c" Then LocalHash = RecordHash(ClauseRecord(node)) Else LocalHash = RecordHash(FolderRecord(node))
End Function

Private Function IsDirty(ByVal node As Object, ByVal kind As String) As Boolean
    Dim k As Object
    Set k = KnownGet(kind & ":" & NodeAttr(node, "id"))
    If k Is Nothing Then IsDirty = True: Exit Function
    IsDirty = (k("hash") <> LocalHash(node, kind))
End Function

' ==========================================
' СОСТОЯНИЕ ДЛЯ ОКОН
' ==========================================
Private Sub SetState(ByVal st As String, ByVal txt As String)
    stState = st
    stText = txt
End Sub

Public Function StatusJson() As String
    Dim t As String
    If Not IsCloud() Then StatusJson = "{""mode"":""file""}": Exit Function
    ' Ещё ни одной синхронизации в этом запуске Word - выполнить сейчас, чтобы показать настоящее состояние
    If stState = "" And Not syncing And Not inStatusSync Then
        inStatusSync = True
        SyncNow False
        inStatusSync = False
    End If
    If stState = "" Then SetState "syncing", "Подключение к базе..."
    t = IIf(lastSyncAt = 0, "", Format$(lastSyncAt, "hh:nn"))
    StatusJson = "{""mode"":""firestore"",""state"":" & JStr(stState) & ",""text"":" & JStr(stText) & _
                 ",""pending"":" & stPending & ",""conflicts"":" & stConflicts & ",""last"":" & JStr(t) & _
                 ",""hasPassword"":" & IIf(HasPassword(), "true", "false") & "}"
End Function

Public Function StatusText() As String
    StatusText = stText
End Function

Public Function SettingsJson() As String
    ReadConfig True
    SettingsJson = "{""mode"":" & JStr(cfgMode) & ",""project"":" & JStr(cfgProject) & ",""database"":" & JStr(cfgDatabase) & _
                   ",""apiKey"":" & JStr(cfgApiKey) & ",""email"":" & JStr(cfgEmail) & _
                   ",""hasPassword"":" & IIf(HasPassword(), "true", "false") & ",""status"":" & StatusJson() & "}"
End Function

' ==========================================
' ФОНОВЫЙ ЗАПУСК
' ==========================================
' Вызывается после каждой записи в локальную копию
Public Sub RequestPush()
    If Not IsCloud() Then Exit Sub
    pushRequested = True
    lastWriteAt = Now
    stPending = stPending + 1
End Sub

Public Function WantsTick() As Boolean
    If Not IsCloud() Then Exit Function
    WantsTick = pushRequested Or stPending > 0
End Function

' Каждую секунду из Utils.BackgroundTick (пока открыты окна или есть неотправленные правки)
Public Sub Tick()
    Dim dueSec As Long
    If syncing Then Exit Sub
    If Not IsCloud() Then Exit Sub
    If pushRequested And DateDiff("s", lastWriteAt, Now) >= 2 Then
        dueSec = 0
    ElseIf stState = "offline" Or stState = "error" Then
        dueSec = RETRY_EVERY_SEC
    ElseIf stState = "auth" Then
        Exit Sub                                      ' ждём пароль
    Else
        dueSec = SYNC_EVERY_SEC
    End If
    If lastAttemptAt <> 0 And DateDiff("s", lastAttemptAt, Now) < dueSec Then Exit Sub
    SyncNow False
End Sub

' ==========================================
' СИНХРОНИЗАЦИЯ
' ==========================================
' Возвращает True, если локальная копия изменилась (окна нужно обновить)
Public Function SyncNow(Optional ByVal interactive As Boolean = False) As Boolean
    Dim doc As Object, changed As Boolean, ok As Boolean
    If syncing Then Exit Function
    If Not IsCloud() Then Exit Function
    syncing = True
    lastAttemptAt = Now
    pushRequested = False
    On Error GoTo Failed

    syncStage = "вход"
    If Not EnsureToken() Then
        If stState = "" Or stState = "syncing" Or stState = "ok" Then SetState "error", "Не удалось войти в базу (проверьте ключ API, email и пароль бота)"
        GoTo Finish
    End If
    syncStage = "локальная копия"
    EnsureMirror
    If Not Utils.AcquireDbLock() Then
        SetState "error", "База занята другим окном Word (файл " & Utils.DbFilePath() & ".lock) - повтор через минуту"
        GoTo Finish
    End If
    Set doc = LoadMirror()
    If doc Is Nothing Then
        Utils.ReleaseDbLock
        SetState "error", "Не удалось прочитать локальную копию базы: " & MirrorPath()
        GoTo Finish
    End If
    deniedCount = 0: deniedIds = ""
    syncStage = "чтение known.tsv"
    LoadKnown
    LoadConflicts doc

    syncStage = "отправка правок"
    ok = PushAll(doc, changed)
    syncStage = "получение изменений"
    If ok Then ok = PullAll(doc, changed)
    syncStage = "очистка корзины"
    If ok Then PurgeOld

    syncStage = "сохранение локальной копии"
    If changed Then Utils.SaveXmlSafely doc
    syncStage = "сохранение known.tsv"
    SaveKnown
    SaveConflicts
    Utils.ReleaseDbLock
    stPending = CountPending(doc)
    stConflicts = conflictsDoc.DocumentElement.childNodes.Length
    If ok Then
        lastSyncAt = Now
        If deniedCount > 0 Then
            SetState "ok", "Синхронизировано " & Format$(Now, "hh:nn") & ". Нет доступа к документам (" & deniedCount & "): " & deniedIds
        ElseIf stConflicts > 0 Then
            SetState "ok", "Конфликты: " & stConflicts
        Else
            SetState "ok", "Синхронизировано " & Format$(Now, "hh:nn")
        End If
    End If
    If changed Then Utils.GetRepository().RefreshIfChanged True
    SyncNow = changed
    GoTo Finish

Failed:
    SetState "error", "Ошибка синхронизации (" & syncStage & ", код " & Err.Number & "): " & Err.Description
    On Error Resume Next
    Utils.ReleaseDbLock
Finish:
    syncing = False
    Utils.CoreLog "синхронизация" & IIf(interactive, " (вручную)", "") & ": " & stState & " - " & stText
    On Error Resume Next
    If changed Then Utils.NotifyDataChanged Else Utils.NotifyCloudStatus
End Function

Private Function LoadMirror() As Object
    Dim d As Object
    Set d = CreateObject("MSXML2.DOMDocument.6.0")
    d.async = False
    If Not d.Load(MirrorPath()) Then Exit Function
    d.setProperty "SelectionLanguage", "XPath"
    Set LoadMirror = d
End Function

Private Function CountPending(ByVal doc As Object) As Long
    Dim n As Object, k As Variant, cnt As Long
    For Each n In doc.SelectNodes("//clause")
        If IsDirty(n, "c") Then cnt = cnt + 1
    Next n
    For Each n In doc.SelectNodes("//*[@id and local-name() != 'clause']")
        If IsDirty(n, "f") Then cnt = cnt + 1
    Next n
    For Each k In known.Keys
        If known(k)("deleted") <> "1" And known(k)("kind") <> "m" Then
            If FindNode(doc, known(k)("kind"), known(k)("id")) Is Nothing Then cnt = cnt + 1
        End If
    Next k
    CountPending = cnt
End Function

' ---------- запись одного документа (commit с условием) ----------
' result: "ok" | "conflict" | "exists" | "offline" | "error:<текст>"
Private Function CommitOne(ByVal writeJson As String, ByRef newUt As String) As String
    Dim st As Long, resp As String, j As Variant, es As String
    If Not Http("POST", DocsBase() & ":commit", "{""writes"":[" & writeJson & "]}", "application/json", st, resp) Then
        CommitOne = "offline": Exit Function
    End If
    If st = 200 Then
        Set j = JsonLite.Parse(resp)
        newUt = JsonLite.GetStr(j, "commitTime")
        On Error Resume Next
        newUt = j("writeResults")(1)("updateTime")
        On Error GoTo 0
        CommitOne = "ok"
        Exit Function
    End If
    es = ErrStatus(resp)
    If es = "FAILED_PRECONDITION" Or es = "NOT_FOUND" Then
        CommitOne = "conflict"
    ElseIf es = "ALREADY_EXISTS" Then
        CommitOne = "exists"
    ElseIf st = 401 Then
        idToken = ""
        CommitOne = "error:вход устарел"
    Else
        CommitOne = "error:" & ErrMessage(resp)
    End If
End Function

Private Function Precondition(ByVal k As Object) As String
    If k Is Nothing Then
        Precondition = """currentDocument"":{""exists"":false}"
    ElseIf k("ut") = "" Then
        Precondition = """currentDocument"":{""exists"":false}"
    Else
        Precondition = """currentDocument"":{""updateTime"":" & JStr(k("ut")) & "}"
    End If
End Function

Private Function WhoAmI() As String
    WhoAmI = "word:" & Environ$("USERNAME")
End Function

Private Function ClauseWrite(ByVal d As Object, ByVal order As Double, ByVal rev As Double, ByVal k As Object) As String
    Dim f As String, kwc As New Collection, parts() As String, i As Long, attrs As String, lines() As String, ff() As String
    parts = Split(Replace(Replace(d("keywords"), ";", ","), vbLf, ","), ",")
    For i = 0 To UBound(parts)
        If Trim$(parts(i)) <> "" Then kwc.Add Trim$(parts(i))
    Next i
    If d("attributes") <> "" Then
        lines = Split(d("attributes"), vbLf)
        For i = 0 To UBound(lines)
            ff = Split(lines(i), ChrW$(31))
            If UBound(ff) >= 1 Then attrs = attrs & IIf(attrs = "", "", ",") & JStr(ff(0)) & ":" & FvStr(ff(1))
        Next i
    End If
    f = """id"":" & FvStr(d("id")) & ",""name"":" & FvStr(d("name")) & ",""folderId"":" & FvStr(d("folderId")) & _
        ",""order"":" & FvNum(order) & ",""titleRu"":" & FvStr(d("titleRu")) & ",""titleEn"":" & FvStr(d("titleEn")) & _
        ",""contentRu"":" & FvStr(d("contentRu")) & ",""contentEn"":" & FvStr(d("contentEn")) & _
        ",""description"":" & FvStr(d("description")) & ",""comments"":" & FvStr(d("comments")) & _
        ",""conditionRule"":" & FvStr(d("conditionRule")) & ",""rate"":" & FvStr(d("rate")) & _
        ",""isFavorite"":" & FvBool(d("isFavorite") = "1") & ",""keywords"":" & FvArr(kwc) & _
        ",""attributes"":{""mapValue"":{""fields"":{" & attrs & "}}}" & _
        ",""rev"":" & FvInt(rev) & ",""updatedBy"":" & FvStr(WhoAmI()) & ",""deleted"":" & FvBool(False) & ",""deletedAt"":" & FvNull()
    ClauseWrite = DocWrite("c", d("id"), f, _
        Array("id", "name", "folderId", "order", "titleRu", "titleEn", "contentRu", "contentEn", "description", "comments", _
              "conditionRule", "rate", "isFavorite", "keywords", "attributes", "rev", "updatedBy", "deleted", "deletedAt", "deletedBy", "deleteGroup"), _
        k, (k Is Nothing), ",""tags"":{""arrayValue"":{""values"":[]}}")
End Function

Private Function FolderWrite(ByVal d As Object, ByVal order As Double, ByVal rev As Double, ByVal k As Object) As String
    Dim f As String
    f = """id"":" & FvStr(d("id")) & ",""name"":" & FvStr(d("name")) & ",""parentId"":" & FvStr(d("parentId")) & _
        ",""order"":" & FvNum(order) & ",""rev"":" & FvInt(rev) & ",""updatedBy"":" & FvStr(WhoAmI()) & _
        ",""deleted"":" & FvBool(False) & ",""deletedAt"":" & FvNull()
    FolderWrite = DocWrite("f", d("id"), f, Array("id", "name", "parentId", "order", "rev", "updatedBy", "deleted", "deletedAt", "deletedBy", "deleteGroup"), _
                           k, (k Is Nothing), "")
End Function

' Запись: update (поля + маска), время сервера в updatedAt (и createdAt у нового), условие по версии
Private Function DocWrite(ByVal kind As String, ByVal id As String, ByVal fieldsJson As String, ByVal mask As Variant, _
                          ByVal k As Object, ByVal isNew As Boolean, ByVal extraNewFields As String) As String
    Dim m As String, i As Long, tr As String
    For i = 0 To UBound(mask)
        m = m & IIf(m = "", "", ",") & JStr(CStr(mask(i)))
    Next i
    tr = "{""fieldPath"":""updatedAt"",""setToServerValue"":""REQUEST_TIME""}"
    If isNew Then
        tr = tr & ",{""fieldPath"":""createdAt"",""setToServerValue"":""REQUEST_TIME""}"
        If extraNewFields <> "" Then
            fieldsJson = fieldsJson & extraNewFields
            m = m & ",""tags"""
        End If
    End If
    DocWrite = "{""update"":{""name"":" & JStr(DocName(CollOf(kind), id)) & ",""fields"":{" & fieldsJson & "}}," & _
               """updateMask"":{""fieldPaths"":[" & m & "]},""updateTransforms"":[" & tr & "]," & Precondition(k) & "}"
End Function

Private Function SoftDeleteWrite(ByVal kind As String, ByVal k As Object, ByVal group As String) As String
    Dim f As String
    f = """deleted"":" & FvBool(True) & ",""deletedBy"":" & FvStr(WhoAmI()) & ",""deleteGroup"":" & FvStr(group) & _
        ",""rev"":" & FvInt(Val(k("rev")) + 1) & ",""updatedBy"":" & FvStr(WhoAmI())
    SoftDeleteWrite = "{""update"":{""name"":" & JStr(DocName(CollOf(kind), k("id"))) & ",""fields"":{" & f & "}}," & _
        """updateMask"":{""fieldPaths"":[""deleted"",""deletedBy"",""deleteGroup"",""rev"",""updatedBy""]}," & _
        """updateTransforms"":[{""fieldPath"":""updatedAt"",""setToServerValue"":""REQUEST_TIME""},{""fieldPath"":""deletedAt"",""setToServerValue"":""REQUEST_TIME""}]," & _
        Precondition(k) & "}"
End Function

Private Function NewGroupId() As String
    Randomize
    NewGroupId = "g" & Format$(Now, "yymmddhhnnss") & Hex$(Int(Rnd * 65535))
End Function

' Порядок для отправки: сохраняем прежний, если узел не переезжал; иначе - между соседями
Private Function OrderFor(ByVal node As Object, ByVal kind As String) As Double
    Dim k As Object, prevO As Double, nextO As Double, hasPrev As Boolean, hasNext As Boolean, s As Object, ks As Object
    Dim parentKey As String
    Set k = KnownGet(kind & ":" & NodeAttr(node, "id"))
    parentKey = ParentFolderId(node)
    If Not k Is Nothing Then
        If k("order") <> "" And k("parent") = parentKey Then OrderFor = Val(k("order")): Exit Function
    End If
    Set s = node.previousSibling
    Do While Not s Is Nothing
        If SameKind(s, kind) Then
            Set ks = KnownGet(kind & ":" & NodeAttr(s, "id"))
            If Not ks Is Nothing Then
                If ks("order") <> "" Then prevO = Val(ks("order")): hasPrev = True: Exit Do
            End If
        End If
        Set s = s.previousSibling
    Loop
    Set s = node.nextSibling
    Do While Not s Is Nothing
        If SameKind(s, kind) Then
            Set ks = KnownGet(kind & ":" & NodeAttr(s, "id"))
            If Not ks Is Nothing Then
                If ks("order") <> "" And ks("parent") = parentKey Then nextO = Val(ks("order")): hasNext = True: Exit Do
            End If
        End If
        Set s = s.nextSibling
    Loop
    If hasPrev And hasNext And nextO > prevO Then
        OrderFor = (prevO + nextO) / 2
    ElseIf hasPrev Then
        OrderFor = prevO + 1000
    ElseIf hasNext Then
        OrderFor = nextO - 1000
    Else
        OrderFor = 1000
    End If
End Function

Private Function SameKind(ByVal n As Object, ByVal kind As String) As Boolean
    If n.NodeType <> 1 Then Exit Function
    If kind = "c" Then SameKind = (n.nodeName = "clause") Else SameKind = IsFolderNode(n)
End Function

' ---------- отправка ----------
Private Function PushAll(ByVal doc As Object, ByRef changed As Boolean) As Boolean
    Dim n As Object, k As Object, key As Variant, d As Object, res As String, ut As String
    Dim order As Double, group As String, w As String
    Dim i As Long

    ' 1. папки (родители раньше детей - по порядку документа)
    For Each n In doc.SelectNodes("//*[@id and local-name() != 'clause']")
        If IsFolderNode(n) And Not HasConflict("f", NodeAttr(n, "id")) Then
            If IsDirty(n, "f") Then
                Set k = KnownGet("f:" & NodeAttr(n, "id"))
                Set d = FolderRecord(n)
                order = OrderFor(n, "f")
                w = FolderWrite(d, order, IIf(k Is Nothing, 1, Val(KVal(k, "rev")) + 1), k)
                res = CommitOne(w, ut)
                If Not HandleResult(res, "f", NodeAttr(n, "id"), n, order, ut, k, doc) Then Exit Function
            End If
        End If
    Next n
    ' 2. пункты
    For Each n In doc.SelectNodes("//clause")
        If Not HasConflict("c", NodeAttr(n, "id")) Then
            If IsDirty(n, "c") Then
                Set k = KnownGet("c:" & NodeAttr(n, "id"))
                Set d = ClauseRecord(n)
                order = OrderFor(n, "c")
                w = ClauseWrite(d, order, IIf(k Is Nothing, 1, Val(KVal(k, "rev")) + 1), k)
                res = CommitOne(w, ut)
                If Not HandleResult(res, "c", NodeAttr(n, "id"), n, order, ut, k, doc) Then Exit Function
            End If
        End If
    Next n
    ' 3. удалённые локально (сначала пункты, затем папки)
    group = NewGroupId()
    For i = 1 To 2
        For Each key In known.Keys
            Set k = known(key)
            If k("deleted") <> "1" And k("kind") = IIf(i = 1, "c", "f") And Not HasConflict(k("kind"), k("id")) Then
                If FindNode(doc, k("kind"), k("id")) Is Nothing Then
                    res = CommitOne(SoftDeleteWrite(k("kind"), k, group), ut)
                    If res = "ok" Then
                        k("deleted") = "1": k("rev") = CStr(Val(k("rev")) + 1): k("ut") = ut
                        k("deletedAt") = ut: k("deletedBy") = WhoAmI(): k("group") = group
                    ElseIf res = "conflict" Then
                        k("ut") = ""                     ' изменён в базе - вернётся при получении
                        k("hash") = ""
                    ElseIf res = "offline" Then
                        SetState "offline", "Нет связи с базой": Exit Function
                    End If
                End If
            End If
        Next key
    Next i
    ' 4. определения атрибутов
    PushDefs doc
    PushAll = True
End Function

Private Function KVal(ByVal k As Object, ByVal nm As String) As String
    If Not k Is Nothing Then KVal = k(nm)
End Function

' False - прервать (нет сети)
Private Function HandleResult(ByVal res As String, ByVal kind As String, ByVal id As String, ByVal node As Object, _
                              ByVal order As Double, ByVal ut As String, ByVal k As Object, ByVal doc As Object) As Boolean
    If res = "ok" Then
        If k Is Nothing Then Set k = KnownNew(kind, id)
        k("rev") = CStr(Val(k("rev")) + 1)
        k("ut") = ut
        k("hash") = LocalHash(node, kind)
        k("order") = Trim$(Str$(order))
        k("parent") = ParentFolderId(node)
        k("deleted") = "0": k("deletedAt") = "": k("group") = ""
        k("name") = NodeAttr(node, "name")
        HandleResult = True
    ElseIf res = "conflict" Or res = "exists" Then
        AddConflict kind, id                              ' версия из базы подтянется при получении
        HandleResult = True
    ElseIf res = "offline" Then
        SetState "offline", "Нет связи с базой"
    Else
        SetState "error", "Не удалось сохранить в базу: " & Mid$(res, 7)
        HandleResult = True                               ' остальные документы пробуем дальше
    End If
End Function

Private Sub PushDefs(ByVal doc As Object)
    Dim k As Object, txt As String, h As String, lines() As String, i As Long, f() As String, arr As String, w As String
    Dim res As String, ut As String
    txt = DefsText(doc)
    h = Utils.TextHash(txt)
    Set k = KnownGet("m:attributeDefs")
    If Not k Is Nothing Then
        If k("hash") = h Then Exit Sub
    ElseIf txt = "" Then
        Exit Sub
    End If
    lines = Split(txt, vbLf)
    For i = 0 To UBound(lines)
        f = Split(lines(i), ChrW$(31))
        If UBound(f) >= 1 Then arr = arr & IIf(arr = "", "", ",") & "{""mapValue"":{""fields"":{""name"":" & FvStr(f(0)) & ",""type"":" & FvStr(f(1)) & "}}}"
    Next i
    w = "{""update"":{""name"":" & JStr(DocName("meta", "attributeDefs")) & ",""fields"":{""defs"":{""arrayValue"":{""values"":[" & arr & "]}}," & _
        """rev"":" & FvInt(Val(KVal(k, "rev")) + 1) & ",""updatedBy"":" & FvStr(WhoAmI()) & ",""deleted"":" & FvBool(False) & "}}," & _
        """updateMask"":{""fieldPaths"":[""defs"",""rev"",""updatedBy"",""deleted""]}," & _
        """updateTransforms"":[{""fieldPath"":""updatedAt"",""setToServerValue"":""REQUEST_TIME""}]," & Precondition(k) & "}"
    res = CommitOne(w, ut)
    If res = "ok" Then
        If k Is Nothing Then Set k = KnownNew("m", "attributeDefs")
        k("rev") = CStr(Val(k("rev")) + 1): k("ut") = ut: k("hash") = h
    End If
    ' конфликт определений: при получении берётся версия из базы, локальные добавления повторятся при следующем изменении
End Sub

' ---------- получение ----------
Private Function PullAll(ByVal doc As Object, ByRef changed As Boolean) As Boolean
    Dim listed As Object, names As New Collection, kind As Variant, key As Variant
    Set listed = CreateObject("Scripting.Dictionary")
    For Each kind In Array("f", "c")
        If Not ListColl(CStr(kind), listed, names) Then Exit Function
    Next kind
    ' meta/attributeDefs - всегда одним запросом
    names.Add DocName("meta", "attributeDefs")
    If Not FetchAndApply(doc, names, changed) Then Exit Function
    If changed Then FixParents doc
    ' исчезнувшие из базы документы (стёрты окончательно)
    For Each key In known.Keys
        If Left$(key, 2) <> "m:" And Not listed.Exists(key) Then
            If Not FindNode(doc, Left$(key, 1), Mid$(key, 3)) Is Nothing Then
                If Not IsDirty(FindNode(doc, Left$(key, 1), Mid$(key, 3)), Left$(key, 1)) Then
                    RemoveLocal doc, Left$(key, 1), Mid$(key, 3)
                    changed = True
                End If
            End If
            known.Remove key
        End If
    Next key
    PullAll = True
End Function

' Список коллекции (только rev и deleted): в names - документы, изменившиеся с последней синхронизации
' Список коллекции (только rev и deleted): в names - документы, изменившиеся с последней синхронизации.
' Способы: 0 - list с маской полей, 1 - list без маски, 2 - runQuery. Если правила отклоняют один способ,
' пробуем следующий и запоминаем рабочий.
Private Function ListColl(ByVal kind As String, ByVal listed As Object, ByVal names As Collection) As Boolean
    Dim url As String, tok As String, st As Long, resp As String, j As Variant, d As Variant, docs As Collection
    Dim lastName As String, body As String, it As Variant, firstErr As String
    Do
        Set docs = New Collection
        If listWay = 2 Then
            body = "{""structuredQuery"":{""from"":[{""collectionId"":" & JStr(CollOf(kind)) & "}]," & _
                   """select"":{""fields"":[{""fieldPath"":""rev""},{""fieldPath"":""deleted""}]}," & _
                   """orderBy"":[{""field"":{""fieldPath"":""__name__""},""direction"":""ASCENDING""}],""limit"":300" & _
                   IIf(lastName = "", "", ",""startAt"":{""values"":[{""referenceValue"":" & JStr(lastName) & "}],""before"":false}") & "}}"
            If Not Http("POST", DocsBase() & ":runQuery", body, "application/json", st, resp) Then SetState "offline", "Нет связи с базой": Exit Function
        Else
            url = DocsBase() & "/" & CollOf(kind) & "?pageSize=300" & IIf(listWay = 0, "&mask.fieldPaths=rev&mask.fieldPaths=deleted", "") & _
                  IIf(tok = "", "", "&pageToken=" & UrlEnc(tok))
            If Not Http("GET", url, "", "", st, resp) Then SetState "offline", "Нет связи с базой": Exit Function
        End If
        If st = 403 And listWay < 2 And tok = "" And lastName = "" Then
            If firstErr = "" Then firstErr = ErrMessage(resp)
            listWay = listWay + 1                         ' другой способ чтения списка
        ElseIf st <> 200 Then
            SetState "error", "Ошибка чтения списка " & CollOf(kind) & " (HTTP " & st & ", способ " & listWay & "): " & ErrMessage(resp) & _
                     IIf(st = 403, " " & AccessDiagnosis(), "")
            listWay = 0
            Exit Function
        Else
            Set j = JsonLite.Parse(resp)
            tok = ""
            If listWay = 2 Then
                lastName = ""
                For Each it In j
                    If it.Exists("document") Then docs.Add it("document"): lastName = it("document")("name")
                Next it
                If docs.Count < 300 Then lastName = ""
            Else
                If j.Exists("documents") Then
                    For Each it In j("documents")
                        docs.Add it
                    Next it
                End If
                tok = JsonLite.GetStr(j, "nextPageToken")
            End If
            For Each d In docs
                NoteListed kind, d, listed, names
            Next d
            If tok = "" And lastName = "" Then Exit Do
        End If
    Loop
    ListColl = True
End Function

Private Sub NoteListed(ByVal kind As String, ByVal d As Object, ByVal listed As Object, ByVal names As Collection)
    Dim key As String, k As Object
    key = kind & ":" & DocIdOf(d("name"))
    listed(key) = True
    Set k = KnownGet(key)
    If k Is Nothing Then
        names.Add d("name")
    ElseIf k("ut") <> d("updateTime") Then
        names.Add d("name")
    End If
End Sub

Private Function FetchAndApply(ByVal doc As Object, ByVal names As Collection, ByRef changed As Boolean) As Boolean
    Dim i As Long, batch As String, cnt As Long, st As Long, resp As String, arr As Variant, it As Variant
    i = 1
    Do While i <= names.Count
        batch = "": cnt = 0
        Do While i <= names.Count And cnt < 100
            batch = batch & IIf(batch = "", "", ",") & JStr(names(i))
            i = i + 1: cnt = cnt + 1
        Loop
        If Not Http("POST", DocsBase() & ":batchGet", "{""documents"":[" & batch & "]}", "application/json", st, resp) Then
            SetState "offline", "Нет связи с базой": Exit Function
        End If
        If st = 403 Then
            ' один недоступный документ отклоняет весь пакет - читаем по одному и пропускаем недоступные
            If Not FetchOneByOne(doc, names, i - cnt, i - 1, changed) Then Exit Function
        ElseIf st <> 200 Then
            SetState "error", "Ошибка чтения документов (HTTP " & st & "): " & ErrMessage(resp): Exit Function
        Else
            Set arr = JsonLite.Parse(resp)
            For Each it In arr
                If it.Exists("found") Then
                    If ApplyRemote(doc, it("found")) Then changed = True
                End If
            Next it
        End If
    Loop
    FetchAndApply = True
End Function

Private Function FetchOneByOne(ByVal doc As Object, ByVal names As Collection, ByVal fromI As Long, ByVal toI As Long, ByRef changed As Boolean) As Boolean
    Dim i As Long, st As Long, resp As String, docPath As String
    For i = fromI To toI
        docPath = names(i)
        If Not Http("GET", "https://firestore.googleapis.com/v1/" & docPath, "", "", st, resp) Then
            SetState "offline", "Нет связи с базой": Exit Function
        End If
        If st = 200 Then
            If ApplyRemote(doc, JsonLite.Parse(resp)) Then changed = True
        ElseIf st = 403 Then
            deniedCount = deniedCount + 1
            If Len(deniedIds) < 200 Then deniedIds = deniedIds & IIf(deniedIds = "", "", ", ") & Mid$(docPath, InStr(docPath, "/documents/") + 11)
        ElseIf st <> 404 Then
            SetState "error", "Ошибка чтения " & Mid$(docPath, InStr(docPath, "/documents/") + 11) & " (HTTP " & st & "): " & ErrMessage(resp)
            Exit Function
        End If
    Next i
    FetchOneByOne = True
End Function

' Один документ из базы -> локальная копия (кроме документов с конфликтом и изменённых локально)
Private Function ApplyRemote(ByVal doc As Object, ByVal rd As Object) As Boolean
    Dim docPath As String, coll As String, id As String, kind As String, key As String
    Dim fields As Object, k As Object, node As Object, isDel As Boolean
    docPath = rd("name")
    id = DocIdOf(docPath)
    coll = Split(Mid$(docPath, InStr(docPath, "/documents/") + 11), "/")(0)
    Select Case coll
        Case "clauses": kind = "c"
        Case "folders": kind = "f"
        Case "meta": kind = "m"
        Case Else: Exit Function
    End Select
    key = kind & ":" & id
    If rd.Exists("fields") Then Set fields = rd("fields") Else Set fields = CreateObject("Scripting.Dictionary")
    Set k = KnownGet(key)

    If kind = "m" Then
        If id <> "attributeDefs" Then Exit Function
        If Not k Is Nothing Then
            If k("ut") = rd("updateTime") Then Exit Function
        End If
        ApplyDefs doc, fields
        If k Is Nothing Then Set k = KnownNew("m", id)
        k("rev") = FieldText(fields, "rev"): k("ut") = rd("updateTime"): k("hash") = Utils.TextHash(DefsText(doc))
        ApplyRemote = True
        Exit Function
    End If

    If HasConflict(kind, id) Then
        UpdateConflictRemote kind, id, rd
        Exit Function
    End If
    Set node = FindNode(doc, kind, id)
    If Not node Is Nothing Then
        If IsDirty(node, kind) Then
            ' изменён и локально, и в базе
            If Not k Is Nothing Then
                AddConflict kind, id
                UpdateConflictRemote kind, id, rd
                Exit Function
            End If
        End If
    End If

    isDel = (FieldText(fields, "deleted") = "1")
    If k Is Nothing Then Set k = KnownNew(kind, id)
    k("rev") = FieldText(fields, "rev")
    k("ut") = rd("updateTime")
    k("order") = FieldText(fields, "order")
    k("parent") = FieldText(fields, IIf(kind = "c", "folderId", "parentId"))
    k("name") = FieldText(fields, "name")
    k("deleted") = IIf(isDel, "1", "0")
    k("deletedAt") = FieldText(fields, "deletedAt")
    k("deletedBy") = FieldText(fields, "deletedBy")
    k("group") = FieldText(fields, "deleteGroup")
    If isDel Then
        If Not node Is Nothing Then RemoveLocal doc, kind, id: ApplyRemote = True
        k("hash") = ""
    Else
        If kind = "c" Then ApplyClause doc, id, fields Else ApplyFolder doc, id, fields
        Set node = FindNode(doc, kind, id)
        k("hash") = LocalHash(node, kind)
        ApplyRemote = True
    End If
End Function

' Почему правила не пускают бота: смотрим его документ api_access/<UID> (правила разрешают читать свой)
Private Function AccessDiagnosis() As String
    Dim st As Long, resp As String, j As Variant, f As Variant
    If botUid = "" Then Exit Function
    If Not Http("GET", DocsBase() & "/api_access/" & botUid, "", "", st, resp) Then Exit Function
    If st = 404 Then
        AccessDiagnosis = "| Нет документа api_access/" & botUid & " - создайте его (UID бота: " & botUid & ", active: true, role: read_write)."
    ElseIf st = 200 Then
        Set j = JsonLite.Parse(resp)
        If j.Exists("fields") Then Set f = j("fields") Else Set f = CreateObject("Scripting.Dictionary")
        ' правила сравнивают active == true: строка "true" или число 1 не подходят - нужен тип boolean
        If Not f.Exists("active") Then
            AccessDiagnosis = "| api_access/" & botUid & ": нет поля active."
        ElseIf Not f("active").Exists("booleanValue") Then
            AccessDiagnosis = "| api_access/" & botUid & ": поле active должно быть типа boolean (сейчас " & FirstKey(f("active")) & " = " & FieldText(f, "active") & ")."
        ElseIf FieldText(f, "active") <> "1" Then
            AccessDiagnosis = "| api_access/" & botUid & ": active = false."
        ElseIf Not f.Exists("role") Then
            AccessDiagnosis = "| api_access/" & botUid & ": нет поля role."
        ElseIf Not f("role").Exists("stringValue") Or FieldText(f, "role") <> "read_write" Then
            AccessDiagnosis = "| api_access/" & botUid & ": role должно быть строкой read_write (сейчас " & FirstKey(f("role")) & " = '" & FieldText(f, "role") & "')."
        Else
            AccessDiagnosis = "| api_access/" & botUid & " в порядке (active, read_write) - проверьте правила для этой коллекции."
        End If
    Else
        AccessDiagnosis = "| UID бота: " & botUid & " (документ api_access/" & botUid & " прочитать не удалось, HTTP " & st & ")."
    End If
End Function

Private Function FirstKey(ByVal d As Object) As String
    Dim k As Variant
    For Each k In d.Keys
        FirstKey = Replace(CStr(k), "Value", "")
        Exit Function
    Next k
End Function

' ---------- окончательное удаление через 30 дней ----------
Private Sub PurgeOld()
    Dim key As Variant, k As Object, st As Long, resp As String, dt As Date, lastDay As String, keys As Variant, i As Long
    lastDay = GetSetting(REG_APP, REG_CLOUD, "LastPurge", "")
    If lastDay = Format$(Date, "yyyy-mm-dd") Then Exit Sub
    keys = known.Keys
    For i = 0 To known.Count - 1
        key = keys(i)
        Set k = known(key)
        If k("deleted") = "1" And k("deletedAt") <> "" And k("ut") <> "" Then
            dt = TsToDate(k("deletedAt"))
            If dt > 0 And DateDiff("d", dt, Now) > PURGE_DAYS Then
                If Http("DELETE", DocsBase() & "/" & CollOf(k("kind")) & "/" & k("id") & "?currentDocument.updateTime=" & UrlEnc(k("ut")), "", "", st, resp) Then
                    If st = 200 Then known.Remove key
                End If
            End If
        End If
    Next i
    SaveSetting REG_APP, REG_CLOUD, "LastPurge", Format$(Date, "yyyy-mm-dd")
End Sub

' ==========================================
' КОНФЛИКТЫ (conflicts.xml)
' ==========================================
Private Sub LoadConflicts(ByVal doc As Object)
    Set conflictsDoc = CreateObject("MSXML2.DOMDocument.6.0")
    conflictsDoc.async = False
    If Not conflictsDoc.Load(CloudFolder() & "\conflicts.xml") Then conflictsDoc.LoadXML "<conflicts/>"
    conflictsDoc.setProperty "SelectionLanguage", "XPath"
End Sub

Private Sub SaveConflicts()
    If conflictsDoc Is Nothing Then Exit Sub
    conflictsDoc.Save CloudFolder() & "\conflicts.xml"
End Sub

Private Function ConflictNode(ByVal kind As String, ByVal id As String) As Object
    If conflictsDoc Is Nothing Then Exit Function
    Set ConflictNode = conflictsDoc.SelectSingleNode("/conflicts/c[@kind=" & Utils.XPathLiteral(kind) & " and @id=" & Utils.XPathLiteral(id) & "]")
End Function

Private Function HasConflict(ByVal kind As String, ByVal id As String) As Boolean
    HasConflict = Not ConflictNode(kind, id) Is Nothing
End Function

Private Sub AddConflict(ByVal kind As String, ByVal id As String)
    Dim n As Object
    If HasConflict(kind, id) Then Exit Sub
    Set n = conflictsDoc.createElement("c")
    n.setAttribute "kind", kind
    n.setAttribute "id", id
    n.setAttribute "at", Format$(Now, "yyyy-mm-dd hh:nn")
    conflictsDoc.DocumentElement.appendChild n
End Sub

' Версия из базы для окна конфликтов: сырой JSON документа
Private Sub UpdateConflictRemote(ByVal kind As String, ByVal id As String, ByVal rd As Object)
    Dim n As Object, fields As Object
    Set n = ConflictNode(kind, id)
    If n Is Nothing Then Exit Sub
    If rd.Exists("fields") Then Set fields = rd("fields") Else Set fields = CreateObject("Scripting.Dictionary")
    n.setAttribute "ut", rd("updateTime")
    n.setAttribute "rev", FieldText(fields, "rev")
    n.setAttribute "by", FieldText(fields, "updatedBy")
    n.setAttribute "remoteAt", FieldText(fields, "updatedAt")
    n.setAttribute "deleted", FieldText(fields, "deleted")
    n.setAttribute "order", FieldText(fields, "order")
    n.text = DocToJson(fields)
End Sub

' Поля документа -> компактный JSON для хранения ("поле":"текст")
Private Function DocToJson(ByVal fields As Object) As String
    Dim k As Variant, s As String
    For Each k In fields.Keys
        s = s & IIf(s = "", "", ",") & JStr(CStr(k)) & ":" & JStr(FieldText(fields, CStr(k)))
    Next k
    DocToJson = "{" & s & "}"
End Function

' Сохранённый JSON -> словарь полей в формате Firestore (stringValue), чтобы применить через ApplyClause/ApplyFolder
Private Function StoredFields(ByVal json As String) As Object
    Dim j As Variant, k As Variant, f As Object, v As Object
    Set f = CreateObject("Scripting.Dictionary")
    Set j = JsonLite.Parse(json)
    For Each k In j.Keys
        Set v = CreateObject("Scripting.Dictionary")
        If k = "attributes" Then
            Dim m As Object, fm As Object, lines() As String, i As Long, p() As String, sv As Object
            Set m = CreateObject("Scripting.Dictionary")
            Set fm = CreateObject("Scripting.Dictionary")
            If j(k) <> "" Then
                lines = Split(j(k), vbLf)
                For i = 0 To UBound(lines)
                    p = Split(lines(i), ChrW$(31))
                    If UBound(p) >= 1 Then
                        Set sv = CreateObject("Scripting.Dictionary")
                        sv("stringValue") = p(1)
                        Set fm(p(0)) = sv
                    End If
                Next i
            End If
            Set m("fields") = fm
            Set v("mapValue") = m
        Else
            v("stringValue") = j(k)
        End If
        Set f(k) = v
    Next k
    Set StoredFields = f
End Function

' Данные для окна конфликтов
Public Function ConflictsJson() As String
    Dim doc As Object, n As Object, node As Object, s As String, mine As String, theirs As String, f As Object
    If Not IsCloud() Then ConflictsJson = "[]": Exit Function
    Set doc = LoadMirror()
    LoadConflicts doc
    For Each n In conflictsDoc.DocumentElement.childNodes
        Set node = Nothing
        If Not doc Is Nothing Then Set node = FindNode(doc, n.getAttribute("kind"), n.getAttribute("id"))
        If n.getAttribute("kind") = "c" Then
            If Not node Is Nothing Then mine = ChildT(node, "title") & vbLf & ContentText(node, "content") Else mine = ""
            theirs = ""
            If n.text <> "" Then
                Set f = StoredFields(n.text)
                theirs = FieldText(f, "titleRu") & vbLf & FieldText(f, "contentRu")
            End If
        Else
            mine = NodeAttr(node, "name"): theirs = ""
            If n.text <> "" Then theirs = FieldText(StoredFields(n.text), "name")
        End If
        s = s & IIf(s = "", "", ",") & "{""kind"":" & JStr(n.getAttribute("kind")) & ",""id"":" & JStr(n.getAttribute("id")) & _
            ",""name"":" & JStr(IIf(node Is Nothing, "", NodeAttr(node, "name"))) & _
            ",""by"":" & JStr(NzAttr(n, "by")) & ",""remoteAt"":" & JStr(Left$(Replace(NzAttr(n, "remoteAt"), "T", " "), 16)) & _
            ",""remoteDeleted"":" & IIf(NzAttr(n, "deleted") = "1", "true", "false") & _
            ",""mine"":" & JStr(mine) & ",""theirs"":" & JStr(theirs) & ",""ready"":" & IIf(n.text <> "", "true", "false") & "}"
    Next n
    ConflictsJson = "[" & s & "]"
End Function

Private Function NzAttr(ByVal n As Object, ByVal nm As String) As String
    If Not n.Attributes.getNamedItem(nm) Is Nothing Then NzAttr = n.Attributes.getNamedItem(nm).text
End Function

' choice: mine - моя версия поверх; theirs - взять из базы; copy - моя версия новым пунктом
Public Sub ResolveConflict(ByVal kind As String, ByVal id As String, ByVal choice As String)
    Dim doc As Object, n As Object, k As Object, node As Object, f As Object, newId As String
    If Not IsCloud() Then Exit Sub
    If Not Utils.AcquireDbLock() Then Exit Sub
    On Error GoTo Fail
    Set doc = LoadMirror()
    LoadKnown
    LoadConflicts doc
    Set n = ConflictNode(kind, id)
    If n Is Nothing Then Utils.ReleaseDbLock: Exit Sub
    If n.text = "" Then
        Utils.ReleaseDbLock
        MsgBox "Версия из базы ещё не получена. Дождитесь синхронизации и повторите.", vbInformation, "ClauseBuddy"
        Exit Sub
    End If
    Set k = KnownGet(kind & ":" & id)
    If k Is Nothing Then Set k = KnownNew(kind, id)
    Set node = FindNode(doc, kind, id)
    Set f = StoredFields(n.text)

    If choice = "copy" And kind = "c" And Not node Is Nothing Then
        ' моя версия - новый пункт рядом, оригинал - как в базе
        Randomize
        newId = NewDocId()
        Dim cp As Object
        Set cp = node.cloneNode(True)
        cp.setAttribute "id", newId
        cp.setAttribute "name", NodeAttr(node, "name") & " (моя версия)"
        If node.nextSibling Is Nothing Then node.parentNode.appendChild cp Else node.parentNode.InsertBefore cp, node.nextSibling
        choice = "theirs"
    End If

    If choice = "theirs" Then
        k("rev") = NzAttr(n, "rev"): k("ut") = NzAttr(n, "ut"): k("order") = NzAttr(n, "order")
        If NzAttr(n, "deleted") = "1" Then
            RemoveLocal doc, kind, id
            k("deleted") = "1": k("hash") = ""
        Else
            If kind = "c" Then ApplyClause doc, id, f Else ApplyFolder doc, id, f
            k("deleted") = "0"
            k("hash") = LocalHash(FindNode(doc, kind, id), kind)
        End If
    Else
        ' mine: отправить свою версию поверх версии из базы
        k("rev") = NzAttr(n, "rev"): k("ut") = NzAttr(n, "ut"): k("hash") = "": k("deleted") = "0"
        If node Is Nothing Then k("deleted") = "0"
    End If
    n.parentNode.RemoveChild n
    Utils.SaveXmlSafely doc
    SaveKnown
    SaveConflicts
    Utils.ReleaseDbLock
    Utils.GetRepository().RefreshIfChanged True
    RequestPush
    pushRequested = True
    lastWriteAt = Now - TimeSerial(0, 0, 5)
    Utils.StartBackgroundTick
    Utils.NotifyDataChanged
    Exit Sub
Fail:
    MsgBox "Не удалось решить конфликт: " & Err.Description, vbExclamation, "ClauseBuddy"
    On Error Resume Next
    Utils.ReleaseDbLock
End Sub

' Случайный ID документа (12 символов a-z0-9)
Public Function NewDocId() As String
    Dim i As Long, s As String, abc As String
    abc = "abcdefghijklmnopqrstuvwxyz0123456789"
    Randomize
    s = Mid$(abc, Int(Rnd * 26) + 1, 1)
    For i = 2 To 12
        s = s & Mid$(abc, Int(Rnd * 36) + 1, 1)
    Next i
    NewDocId = s
End Function

' ==========================================
' КОРЗИНА
' ==========================================
Public Function TrashJson() As String
    Dim key As Variant, k As Object, s As String, dt As Date
    If Not IsCloud() Then TrashJson = "[]": Exit Function
    LoadKnown
    For Each key In known.Keys
        Set k = known(key)
        If k("deleted") = "1" And k("kind") <> "m" Then
            dt = TsToDate(k("deletedAt"))
            s = s & IIf(s = "", "", ",") & "{""kind"":" & JStr(k("kind")) & ",""id"":" & JStr(k("id")) & _
                ",""name"":" & JStr(k("name")) & ",""by"":" & JStr(k("deletedBy")) & ",""group"":" & JStr(k("group")) & _
                ",""at"":" & JStr(IIf(dt = 0, "", Format$(dt, "dd.mm.yyyy hh:nn"))) & _
                ",""purge"":" & JStr(IIf(dt = 0, "", Format$(dt + PURGE_DAYS, "dd.mm.yyyy"))) & "}"
        End If
    Next key
    TrashJson = "[" & s & "]"
End Function

' Восстановить всё, что удалено одним действием (group) или один документ (kind:id)
Public Sub RestoreFromTrash(ByVal groupOrKey As String)
    Dim key As Variant, k As Object, w As String, res As String, ut As String, n As Long, fail As Long
    If Not IsCloud() Then Exit Sub
    If Not EnsureToken() Then MsgBox stText, vbExclamation, "ClauseBuddy": Exit Sub
    LoadKnown
    For Each key In known.Keys
        Set k = known(key)
        If k("deleted") = "1" And (k("group") = groupOrKey And groupOrKey <> "" Or key = groupOrKey) Then
            w = "{""update"":{""name"":" & JStr(DocName(CollOf(k("kind")), k("id"))) & ",""fields"":{""deleted"":" & FvBool(False) & _
                ",""deletedAt"":" & FvNull() & ",""rev"":" & FvInt(Val(k("rev")) + 1) & ",""updatedBy"":" & FvStr(WhoAmI()) & "}}," & _
                """updateMask"":{""fieldPaths"":[""deleted"",""deletedAt"",""deletedBy"",""deleteGroup"",""rev"",""updatedBy""]}," & _
                """updateTransforms"":[{""fieldPath"":""updatedAt"",""setToServerValue"":""REQUEST_TIME""}]," & Precondition(k) & "}"
            res = CommitOne(w, ut)
            If res = "ok" Then n = n + 1 Else fail = fail + 1
        End If
    Next key
    SyncNow True
    If fail > 0 Then MsgBox "Восстановлено: " & n & ". Не удалось: " & fail & " (документы изменены в базе - обновите корзину).", vbExclamation, "ClauseBuddy"
End Sub

' ==========================================
' ПОДКЛЮЧЕНИЕ (окно настроек в библиотеке)
' ==========================================
' json: {"mode","project","database","apiKey","email","password"}; возвращает текст результата для окна
Public Function SaveSettings(ByVal json As String) As String
    Dim j As Variant, mode As String, pwd As String, oldCloud As Boolean
    Set j = JsonLite.Parse(json)
    mode = LCase$(JsonLite.GetStr(j, "mode"))
    pwd = JsonLite.GetStr(j, "password")
    oldCloud = IsCloud()
    If mode <> "firestore" Then
        WriteConfig "file", JsonLite.GetStr(j, "project"), JsonLite.GetStr(j, "database"), JsonLite.GetStr(j, "apiKey"), JsonLite.GetStr(j, "email")
        Utils.ReloadRepository
        Utils.NotifyDataChanged
        SaveSettings = "Источник: файл clauses.xml в общей папке."
        Exit Function
    End If
    cfgMode = "firestore"
    cfgProject = Trim$(JsonLite.GetStr(j, "project")): cfgDatabase = Trim$(JsonLite.GetStr(j, "database"))
    cfgApiKey = Trim$(JsonLite.GetStr(j, "apiKey")): cfgEmail = Trim$(JsonLite.GetStr(j, "email"))
    If cfgProject = "" Or cfgDatabase = "" Or cfgApiKey = "" Or cfgEmail = "" Then
        SaveSettings = "Заполните проект, базу данных, ключ API и email бота."
        ReadConfig True
        Exit Function
    End If
    ' проверка входа до сохранения
    idToken = "": refreshTok = ""
    If pwd = "" Then pwd = LoadPassword()
    If pwd = "" Then SaveSettings = "Введите пароль бота.": ReadConfig True: Exit Function
    If Not EnsureToken(pwd) Then
        SaveSettings = stText
        ReadConfig True
        Exit Function
    End If
    If Not CheckSchema() Then SaveSettings = stText: ReadConfig True: Exit Function
    If JsonLite.GetStr(j, "password") <> "" Then SavePassword pwd
    WriteConfig "firestore", cfgProject, cfgDatabase, cfgApiKey, cfgEmail
    EnsureMirror
    Utils.ReloadRepository
    SetState "syncing", "Синхронизация..."
    SyncNow True
    Utils.ReloadRepository
    Utils.NotifyDataChanged
    SaveSettings = "Подключено. " & stText
End Function

' meta/schema: версия схемы не новее, чем знает ClauseBuddy
Private Function CheckSchema() As Boolean
    Dim st As Long, resp As String, j As Variant, v As Long
    If Not Http("GET", DocsBase() & "/meta/schema", "", "", st, resp) Then SetState "offline", "Нет связи с базой": Exit Function
    If st = 404 Then CheckSchema = True: Exit Function     ' ещё не создан
    If st <> 200 Then SetState "error", "Нет доступа к базе: " & ErrMessage(resp): Exit Function
    Set j = JsonLite.Parse(resp)
    v = Val(FieldText(j("fields"), "schemaVersion"))
    If v > 2 Then
        SetState "error", "База обновлена до версии схемы " & v & " - обновите ClauseBuddy."
        Exit Function
    End If
    CheckSchema = True
End Function

' ==========================================
' ПЕРЕНОС clauses.xml ИЗ ОБЩЕЙ ПАПКИ В FIRESTORE
' ==========================================
Public Function MigrateFromFile() As String
    Dim src As Object, n As Object, writes As New Collection, w As String, i As Long
    Dim st As Long, resp As String, j As Variant, existing As Long, created As Long, skipped As Long, failed As Long
    Dim order As Double, lastParent As String, kind As String, ut As String, res As String
    If Not IsCloud() Then MigrateFromFile = "Сначала подключитесь к Firestore.": Exit Function
    If Not EnsureToken() Then MigrateFromFile = stText: Exit Function
    Set src = CreateObject("MSXML2.DOMDocument.6.0")
    src.async = False
    If Not src.Load(Utils.DataFolder() & "\" & Utils.DB_FILE_NAME) Then
        MigrateFromFile = "Не удалось открыть clauses.xml в общей папке."
        Exit Function
    End If
    src.setProperty "SelectionLanguage", "XPath"
    ' есть ли уже пункты в базе
    If Http("GET", DocsBase() & "/clauses?pageSize=1&mask.fieldPaths=rev", "", "", st, resp) Then
        If st = 200 Then
            Set j = JsonLite.Parse(resp)
            If j.Exists("documents") Then existing = 1
        End If
    End If
    If existing > 0 Then
        If MsgBox("В облачной базе уже есть пункты." & vbCrLf & _
                  "Загрузить только те папки и пункты из clauses.xml, которых в базе нет (по ID)?", vbYesNo + vbQuestion, "ClauseBuddy") <> vbYes Then
            MigrateFromFile = "Перенос отменён."
            Exit Function
        End If
    End If
    Set known = CreateObject("Scripting.Dictionary")
    ' папки по порядку документа (родители раньше детей), затем пункты
    For Each n In src.SelectNodes("//*[@id]")
        kind = IIf(n.nodeName = "clause", "c", "f")
        If kind = "f" And Not IsFolderNode(n) Then GoTo NextNode
        order = SiblingIndex(n) * 1000
        If kind = "f" Then
            w = FolderWrite(FolderRecord(n), order, 1, Nothing)
        Else
            w = ClauseWrite(ClauseRecord(n), order, 1, Nothing)
        End If
        res = CommitOne(w, ut)
        Select Case res
            Case "ok": created = created + 1
            Case "exists", "conflict": skipped = skipped + 1
            Case "offline": MigrateFromFile = "Нет связи с базой. Перенесено: " & created & ".": Exit Function
            Case Else: failed = failed + 1
        End Select
NextNode:
    Next n
    ' определения атрибутов
    If DefsText(src) <> "" Then PushDefs src
    ' локальная копия - заново из базы
    On Error Resume Next
    Kill CloudFolder() & "\known.tsv"
    Kill MirrorPath()
    On Error GoTo 0
    EnsureMirror
    SyncNow True
    MigrateFromFile = "Перенесено: " & created & ". Уже были в базе: " & skipped & IIf(failed > 0, ". Ошибок: " & failed, "") & "."
End Function

Private Function SiblingIndex(ByVal n As Object) As Long
    Dim s As Object, i As Long
    Set s = n.parentNode.firstChild
    Do While Not s Is Nothing
        If s.NodeType = 1 Then
            If (n.nodeName = "clause" And s.nodeName = "clause") Or (n.nodeName <> "clause" And IsFolderNode(s)) Then i = i + 1
        End If
        If s Is n Then Exit Do
        Set s = s.nextSibling
    Loop
    SiblingIndex = i
End Function

' ==========================================
' ДЛЯ МОДУЛЯ AddonUpdate
' ==========================================
Public Function Utf8Text(ByRef b() As Byte) As String
    On Error Resume Next
    Utf8Text = Utf8String(b)
End Function

Public Sub WriteTextUtf8(ByVal path As String, ByVal text As String)
    WriteUtf8 path, text
End Sub

Public Function ReadTextUtf8(ByVal path As String) As String
    ReadTextUtf8 = ReadUtf8(path)
End Function

Public Function JsonQuote(ByVal s As String) As String
    JsonQuote = JStr(s)
End Function
