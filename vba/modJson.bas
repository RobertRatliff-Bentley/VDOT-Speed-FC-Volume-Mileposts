Attribute VB_Name = "modJson"
' Minimal JSON parser / serializer.
'   Objects -> Scripting.Dictionary (late bound), arrays -> 0-based Variant arrays,
'   numbers -> Double, true/false -> Boolean, null -> Null.
Option Explicit

Private mB() As Byte
Private mP As Long      ' current character index (0-based)
Private mN As Long      ' number of characters

Public Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
    NewDict.CompareMode = 0
End Function

Public Function JsonParse(ByVal s As String) As Variant
    If Len(s) = 0 Then Err.Raise vbObjectError + 600, "JSON", "Empty response from service."
    mB = s
    mN = Len(s)
    mP = 0
    Dim v As Variant
    ParseValue v
    If IsObject(v) Then Set JsonParse = v Else JsonParse = v
    Erase mB
End Function

Private Function Ch() As Long
    If mP >= mN Then Ch = -1 Else Ch = mB(2 * mP) + 256& * mB(2 * mP + 1)
End Function

Private Sub SkipWs()
    Dim c As Long
    Do While mP < mN
        c = mB(2 * mP) + 256& * mB(2 * mP + 1)
        If c = 32 Or c = 9 Or c = 10 Or c = 13 Then mP = mP + 1 Else Exit Do
    Loop
End Sub

Private Sub Fail(ByVal what As String)
    Err.Raise vbObjectError + 601, "JSON", "Invalid JSON from service (" & what & " at " & mP & ")."
End Sub

Private Sub ParseValue(ByRef v As Variant)
    SkipWs
    Select Case Ch()
        Case 123: Set v = ParseObject()            ' {
        Case 91: v = ParseArray()                  ' [
        Case 34: v = ParseString()                 ' "
        Case 116: Expect "true": v = True
        Case 102: Expect "false": v = False
        Case 110: Expect "null": v = Null
        Case Else: v = ParseNumber()
    End Select
End Sub

Private Sub Expect(ByVal word As String)
    If mP + Len(word) > mN Then Fail word
    Dim i As Long
    For i = 1 To Len(word)
        If Ch() <> AscW(Mid$(word, i, 1)) Then Fail word
        mP = mP + 1
    Next
End Sub

Private Function ParseObject() As Object
    Dim d As Object, k As String, v As Variant
    Set d = NewDict()
    mP = mP + 1
    SkipWs
    If Ch() = 125 Then mP = mP + 1: Set ParseObject = d: Exit Function
    Do
        SkipWs
        If Ch() <> 34 Then Fail "object key"
        k = ParseString()
        SkipWs
        If Ch() <> 58 Then Fail "colon"
        mP = mP + 1
        ParseValue v
        If IsObject(v) Then Set d(k) = v Else d(k) = v
        SkipWs
        Select Case Ch()
            Case 44: mP = mP + 1
            Case 125: mP = mP + 1: Exit Do
            Case Else: Fail "object"
        End Select
    Loop
    Set ParseObject = d
End Function

Private Function ParseArray() As Variant
    Dim a() As Variant, n As Long, v As Variant
    ReDim a(0 To 7)
    mP = mP + 1
    SkipWs
    If Ch() = 93 Then mP = mP + 1: ParseArray = Array(): Exit Function
    Do
        ParseValue v
        If n > UBound(a) Then ReDim Preserve a(0 To 2 * n + 1)
        If IsObject(v) Then Set a(n) = v Else a(n) = v
        n = n + 1
        SkipWs
        Select Case Ch()
            Case 44: mP = mP + 1
            Case 93: mP = mP + 1: Exit Do
            Case Else: Fail "array"
        End Select
    Loop
    ReDim Preserve a(0 To n - 1)
    ParseArray = a
End Function

Private Function ParseString() As String
    Dim sb As String, c As Long, start As Long, h As String
    mP = mP + 1
    start = mP
    Do
        If mP >= mN Then Fail "string"
        c = mB(2 * mP) + 256& * mB(2 * mP + 1)
        If c = 34 Then
            ParseString = sb & SubStr(start, mP - start)
            mP = mP + 1
            Exit Function
        ElseIf c = 92 Then
            sb = sb & SubStr(start, mP - start)
            mP = mP + 1
            c = Ch()
            Select Case c
                Case 98: sb = sb & vbBack
                Case 102: sb = sb & vbFormFeed
                Case 110: sb = sb & vbLf
                Case 114: sb = sb & vbCr
                Case 116: sb = sb & vbTab
                Case 117
                    h = SubStr(mP + 1, 4)
                    sb = sb & ChrW$(CLng("&H" & h))
                    mP = mP + 4
                Case Else: sb = sb & ChrW$(c)
            End Select
            mP = mP + 1
            start = mP
        Else
            mP = mP + 1
        End If
    Loop
End Function

Private Function SubStr(ByVal i0 As Long, ByVal n As Long) As String
    If n <= 0 Then Exit Function
    Dim b() As Byte
    ReDim b(0 To 2 * n - 1)
    Dim i As Long
    For i = 0 To 2 * n - 1
        b(i) = mB(2 * i0 + i)
    Next
    SubStr = b
End Function

Private Function ParseNumber() As Double
    Dim start As Long, c As Long
    start = mP
    Do While mP < mN
        c = Ch()
        If (c >= 48 And c <= 57) Or c = 45 Or c = 43 Or c = 46 Or c = 101 Or c = 69 Then
            mP = mP + 1
        Else
            Exit Do
        End If
    Loop
    If mP = start Then Fail "value"
    ParseNumber = Val(SubStr(start, mP - start))
End Function

' ---- access helpers -----------------------------------------------------------
' Value of key in a dictionary (Empty when missing, Null when JSON null)
Public Function JGet(ByVal d As Object, ByVal key As String) As Variant
    If d Is Nothing Then JGet = Empty: Exit Function
    If d.Exists(key) Then
        If IsObject(d(key)) Then Set JGet = d(key) Else JGet = d(key)
    Else
        JGet = Empty
    End If
End Function

' String value ("" for missing/null)
Public Function JStr(ByVal d As Object, ByVal key As String) As String
    Dim v As Variant
    If d Is Nothing Then Exit Function
    If Not d.Exists(key) Then Exit Function
    If IsObject(d(key)) Then Exit Function
    v = d(key)
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    JStr = CStr(v)
End Function

' Numeric value (dflt for missing/null/non-numeric)
Public Function JNum(ByVal d As Object, ByVal key As String, Optional ByVal dflt As Double = 0) As Double
    Dim v As Variant
    JNum = dflt
    If d Is Nothing Then Exit Function
    If Not d.Exists(key) Then Exit Function
    If IsObject(d(key)) Then Exit Function
    v = d(key)
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    If IsNumeric(v) Then JNum = CDbl(v)
End Function

Public Function JHas(ByVal d As Object, ByVal key As String) As Boolean
    Dim v As Variant
    If d Is Nothing Then Exit Function
    If Not d.Exists(key) Then Exit Function
    If IsObject(d(key)) Then JHas = True: Exit Function
    v = d(key)
    JHas = Not (IsNull(v) Or IsEmpty(v))
End Function

Public Function JObj(ByVal d As Object, ByVal key As String) As Object
    If d Is Nothing Then Exit Function
    If d.Exists(key) Then
        If IsObject(d(key)) Then Set JObj = d(key)
    End If
End Function

Public Function JArr(ByVal d As Object, ByVal key As String) As Variant
    JArr = Array()
    If d Is Nothing Then Exit Function
    If d.Exists(key) Then
        If IsArray(d(key)) Then JArr = d(key)
    End If
End Function

Public Function ArrLen(ByVal a As Variant) As Long
    If Not IsArray(a) Then Exit Function
    On Error Resume Next
    ArrLen = UBound(a) - LBound(a) + 1
    If Err.Number <> 0 Then ArrLen = 0
End Function

' Attributes dictionary of a feature
Public Function Attrs(ByVal f As Object) As Object
    Set Attrs = JObj(f, "attributes")
    If Attrs Is Nothing Then Set Attrs = NewDict()
End Function

' Geometry paths array of a feature
Public Function Paths(ByVal f As Object) As Variant
    Dim g As Object
    Set g = JObj(f, "geometry")
    Paths = JArr(g, "paths")
End Function

' ---- serializer -------------------------------------------------------------------
Public Function JsonStr(ByVal v As Variant, Optional ByVal indent As String = "", Optional ByVal level As Long = 0) As String
    Dim parts() As String, i As Long, k As Variant, n As Long, pad As String, pad2 As String, sep As String
    If indent <> "" Then
        pad = vbCrLf & String$(level * Len(indent), " ")
        pad2 = vbCrLf & String$((level + 1) * Len(indent), " ")
        sep = ": "
    Else
        sep = ":"
    End If
    If IsObject(v) Then
        If v Is Nothing Then JsonStr = "null": Exit Function
        n = v.Count
        If n = 0 Then JsonStr = "{}": Exit Function
        ReDim parts(0 To n - 1)
        i = 0
        For Each k In v.Keys
            parts(i) = pad2 & Quote(CStr(k)) & sep & JsonStr(v(k), indent, level + 1)
            i = i + 1
        Next
        JsonStr = "{" & Join(parts, ",") & pad & "}"
    ElseIf IsArray(v) Then
        n = ArrLen(v)
        If n = 0 Then JsonStr = "[]": Exit Function
        ReDim parts(0 To n - 1)
        For i = 0 To n - 1
            parts(i) = pad2 & JsonStr(v(LBound(v) + i), indent, level + 1)
        Next
        JsonStr = "[" & Join(parts, ",") & pad & "]"
    ElseIf IsNull(v) Or IsEmpty(v) Then
        JsonStr = "null"
    Else
        Select Case VarType(v)
            Case vbBoolean: JsonStr = IIf(v, "true", "false")
            Case vbString: JsonStr = Quote(CStr(v))
            Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
                JsonStr = NumStr(CDbl(v))
            Case Else: JsonStr = Quote(CStr(v))
        End Select
    End If
End Function

Public Function NumStr(ByVal d As Double) As String
    Dim s As String
    s = Trim$(Str$(d))
    If Left$(s, 1) = "." Then s = "0" & s
    If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
    NumStr = s
End Function

Private Function Quote(ByVal s As String) As String
    Dim i As Long, c As Long, out As String
    out = """"
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        Select Case c
            Case 34: out = out & "\"""
            Case 92: out = out & "\\"
            Case 10: out = out & "\n"
            Case 13: out = out & "\r"
            Case 9: out = out & "\t"
            Case Is < 32: out = out & "\u" & Right$("000" & Hex$(c), 4)
            Case Else: out = out & ChrW$(c)
        End Select
    Next
    Quote = out & """"
End Function
