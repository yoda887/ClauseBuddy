' Module: JsonLite
' Минимальный разбор JSON для ответов Firestore (без внешних библиотек).
' Объект -> Scripting.Dictionary, массив -> Collection, строка -> String,
' число -> Double, true/false -> Boolean, null -> Null.
Option Explicit

Private jsChars() As Long        ' текст как массив кодов UTF-16 (быстрее, чем Mid$ по символу)
Private jsText As String
Private jsPos As Long            ' текущая позиция (с 0)
Private jsLen As Long

Public Function Parse(ByVal text As String) As Variant
    Dim b() As Byte
    Dim i As Long
    jsText = text
    jsLen = Len(text)
    jsPos = 0
    If jsLen = 0 Then
        Parse = Null
        Exit Function
    End If
    b = text
    ReDim jsChars(0 To jsLen - 1)
    For i = 0 To jsLen - 1
        jsChars(i) = b(2 * i) + 256& * b(2 * i + 1)
    Next i
    SkipWs
    If IsObjectStart() Then
        Set Parse = ParseValueObj()
    Else
        Parse = ParseValueScalar()
    End If
End Function

Private Function IsObjectStart() As Boolean
    If jsPos >= jsLen Then Exit Function
    IsObjectStart = (jsChars(jsPos) = 123 Or jsChars(jsPos) = 91)    ' { [
End Function

Private Sub SkipWs()
    Do While jsPos < jsLen
        Select Case jsChars(jsPos)
            Case 32, 9, 10, 13: jsPos = jsPos + 1
            Case Else: Exit Sub
        End Select
    Loop
End Sub

Private Sub Fail(ByVal msg As String)
    Err.Raise vbObjectError + 701, "JsonLite", "JSON: " & msg & " (позиция " & jsPos & ")"
End Sub

' Значение-объект: { } или [ ]
Private Function ParseValueObj() As Object
    SkipWs
    If jsChars(jsPos) = 123 Then
        Set ParseValueObj = ParseObject()
    Else
        Set ParseValueObj = ParseArray()
    End If
End Function

Private Function ParseValueScalar() As Variant
    Dim c As Long
    SkipWs
    If jsPos >= jsLen Then Fail "неожиданный конец"
    c = jsChars(jsPos)
    Select Case c
        Case 34: ParseValueScalar = ParseString()
        Case 116                                     ' true
            jsPos = jsPos + 4: ParseValueScalar = True
        Case 102                                     ' false
            jsPos = jsPos + 5: ParseValueScalar = False
        Case 110                                     ' null
            jsPos = jsPos + 4: ParseValueScalar = Null
        Case Else
            ParseValueScalar = ParseNumber()
    End Select
End Function

Private Function ParseObject() As Object
    Dim d As Object
    Dim k As String
    Set d = CreateObject("Scripting.Dictionary")
    jsPos = jsPos + 1                                ' {
    SkipWs
    If jsChars(jsPos) = 125 Then jsPos = jsPos + 1: Set ParseObject = d: Exit Function
    Do
        SkipWs
        If jsChars(jsPos) <> 34 Then Fail "ожидался ключ"
        k = ParseString()
        SkipWs
        If jsChars(jsPos) <> 58 Then Fail "ожидалось ':'"
        jsPos = jsPos + 1
        SkipWs
        If IsObjectStart() Then
            Set d(k) = ParseValueObj()
        Else
            d(k) = ParseValueScalar()
        End If
        SkipWs
        If jsChars(jsPos) = 44 Then
            jsPos = jsPos + 1
        ElseIf jsChars(jsPos) = 125 Then
            jsPos = jsPos + 1
            Exit Do
        Else
            Fail "ожидалось ',' или '}'"
        End If
    Loop
    Set ParseObject = d
End Function

Private Function ParseArray() As Object
    Dim c As New Collection
    jsPos = jsPos + 1                                ' [
    SkipWs
    If jsChars(jsPos) = 93 Then jsPos = jsPos + 1: Set ParseArray = c: Exit Function
    Do
        SkipWs
        If IsObjectStart() Then
            c.Add ParseValueObj()
        Else
            c.Add ParseValueScalar()
        End If
        SkipWs
        If jsChars(jsPos) = 44 Then
            jsPos = jsPos + 1
        ElseIf jsChars(jsPos) = 93 Then
            jsPos = jsPos + 1
            Exit Do
        Else
            Fail "ожидалось ',' или ']'"
        End If
    Loop
    Set ParseArray = c
End Function

Private Function ParseString() As String
    Dim startPos As Long, c As Long
    Dim out As String, code As Long
    jsPos = jsPos + 1                                ' "
    startPos = jsPos
    Do While jsPos < jsLen
        c = jsChars(jsPos)
        If c = 34 Then
            out = out & Mid$(jsText, startPos + 1, jsPos - startPos)
            jsPos = jsPos + 1
            ParseString = out
            Exit Function
        ElseIf c = 92 Then                           ' \
            out = out & Mid$(jsText, startPos + 1, jsPos - startPos)
            jsPos = jsPos + 1
            c = jsChars(jsPos)
            Select Case c
                Case 110: out = out & vbLf           ' n
                Case 114: out = out & vbCr           ' r
                Case 116: out = out & vbTab          ' t
                Case 98: out = out & ChrW$(8)        ' b
                Case 102: out = out & ChrW$(12)      ' f
                Case 117                             ' uXXXX
                    code = CLng("&H" & Mid$(jsText, jsPos + 2, 4))
                    out = out & ChrW$(code)
                    jsPos = jsPos + 4
                Case Else: out = out & ChrW$(c)      ' \" \\ \/
            End Select
            jsPos = jsPos + 1
            startPos = jsPos
        Else
            jsPos = jsPos + 1
        End If
    Loop
    Fail "незакрытая строка"
End Function

Private Function ParseNumber() As Double
    Dim startPos As Long, c As Long, s As String
    startPos = jsPos
    Do While jsPos < jsLen
        c = jsChars(jsPos)
        If (c >= 48 And c <= 57) Or c = 45 Or c = 43 Or c = 46 Or c = 101 Or c = 69 Then
            jsPos = jsPos + 1
        Else
            Exit Do
        End If
    Loop
    If jsPos = startPos Then Fail "неожиданный символ"
    s = Mid$(jsText, startPos + 1, jsPos - startPos)
    ParseNumber = Val(s)                              ' Val не зависит от региональных настроек
End Function

' ==========================================
' ДОСТУП К ЗНАЧЕНИЯМ
' ==========================================
' Значение по пути "a.b.c" (только объекты); нет - Empty
Public Function GetPath(ByVal root As Variant, ByVal path As String) As Variant
    Dim parts() As String, i As Long
    Dim cur As Variant
    If Not IsObject(root) Then Exit Function
    Set cur = root
    parts = Split(path, ".")
    For i = 0 To UBound(parts)
        If TypeName(cur) <> "Dictionary" Then Exit Function
        If Not cur.Exists(parts(i)) Then Exit Function
        If i = UBound(parts) Then
            If IsObject(cur(parts(i))) Then Set GetPath = cur(parts(i)) Else GetPath = cur(parts(i))
            Exit Function
        End If
        If Not IsObject(cur(parts(i))) Then Exit Function
        Set cur = cur(parts(i))
    Next i
End Function

Public Function GetStr(ByVal root As Variant, ByVal path As String) As String
    Dim v As Variant
    v = Empty
    On Error Resume Next
    If IsObject(GetPath(root, path)) Then Exit Function
    v = GetPath(root, path)
    If Not IsNull(v) And Not IsEmpty(v) Then GetStr = CStr(v)
End Function

' Строка JSON: "..." с экранированием
Public Function Q(ByVal s As String) As String
    Q = """" & Utils.EscapeJsonString(s) & """"
End Function
