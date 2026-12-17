Attribute VB_Name = "modHttp"
' HTTP access to the VDOT ArcGIS REST services (async MSXML so the form stays responsive).
Option Explicit

Public gCancel As Boolean          ' set by the Cancel buttons
Public gBusy As Boolean

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Public Sub CheckCancel()
    If gCancel Then Err.Raise vbObjectError + 700, "Cancel", "Cancelled; no DGN elements were changed."
End Sub

' Build "k=v&k=v" from alternating key/value arguments (Empty/Null values skipped)
Public Function Qs(ParamArray kv() As Variant) As String
    Dim i As Long, out As String, v As Variant
    For i = LBound(kv) To UBound(kv) - 1 Step 2
        v = kv(i + 1)
        If Not (IsEmpty(v) Or IsNull(v)) Then
            If VarType(v) = vbBoolean Then v = IIf(v, "true", "false")
            If Len(out) Then out = out & "&"
            out = out & UrlEnc(CStr(kv(i))) & "=" & UrlEnc(CStr(v))
        End If
    Next
    Qs = out
End Function

Public Function UrlEnc(ByVal s As String) As String
    Dim i As Long, c As Long, out As String, b As Long
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1)) And &HFFFF&
        Select Case c
            Case 48 To 57, 65 To 90, 97 To 122, 45, 46, 95, 126
                out = out & ChrW$(c)
            Case 32
                out = out & "+"
            Case Is < 128
                out = out & "%" & Right$("0" & Hex$(c), 2)
            Case Is < 2048
                out = out & "%" & Hex$(&HC0 Or (c \ 64)) & "%" & Hex$(&H80 Or (c And 63))
            Case Else
                out = out & "%" & Hex$(&HE0 Or (c \ 4096)) & "%" & Hex$(&H80 Or ((c \ 64) And 63)) & _
                      "%" & Hex$(&H80 Or (c And 63))
        End Select
    Next
    UrlEnc = out
End Function

' POST form-encoded params (f=json appended) and return the parsed JSON object.
Public Function HttpJson(ByVal url As String, ByVal body As String, Optional ByVal retries As Long = 3) As Object
    Dim attempt As Long, lastErr As String, x As Object, txt As String, res As Variant, t0 As Single
    If InStr(body, "f=json") = 0 Then
        If Len(body) Then body = body & "&"
        body = body & "f=json"
    End If
    For attempt = 1 To retries
        CheckCancel
        On Error GoTo netfail
        Set x = CreateObject("MSXML2.ServerXMLHTTP.6.0")
        x.setTimeouts 15000, 30000, 60000, 120000
        x.Open "POST", url, True
        x.setRequestHeader "Content-Type", "application/x-www-form-urlencoded"
        x.setRequestHeader "User-Agent", "MicroStation-VDOT-SpeedLimits-VBA/1.0"
        x.send body
        t0 = Timer
        Do While x.readyState <> 4
            x.waitForResponse 0.1
            DoEvents
            If gCancel Then
                x.abort
                On Error GoTo 0
                CheckCancel
            End If
            If Abs(Timer - t0) > 180 Then x.abort: Err.Raise vbObjectError + 701, "HTTP", "timed out"
        Loop
        If x.Status <> 200 Then Err.Raise vbObjectError + 702, "HTTP", "HTTP " & x.Status & " " & x.statusText
        txt = x.responseText
        On Error GoTo 0
        Set res = JsonParse(txt)
        If Not IsObject(res) Then Err.Raise vbObjectError + 703, "HTTP", "Unexpected response from " & url
        If res.Exists("error") Then
            Err.Raise vbObjectError + 704, "VDOT", "Service error: " & JStr(res("error"), "message")
        End If
        Set HttpJson = res
        Exit Function
netfail:
        lastErr = Err.Description
        If gCancel Then On Error GoTo 0: CheckCancel
        Resume nextTry
nextTry:
        On Error GoTo 0
        WaitMs 1500 * attempt
    Next
    Err.Raise vbObjectError + 705, "HTTP", "Could not reach VDOT service: " & lastErr
End Function

Public Sub WaitMs(ByVal ms As Long)
    Dim t As Single
    t = Timer
    Do While Abs(Timer - t) * 1000 < ms
        DoEvents
        Sleep 20
        If gCancel Then Exit Do
    Loop
End Sub
