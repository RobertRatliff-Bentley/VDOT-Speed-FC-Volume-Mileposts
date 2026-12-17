Attribute VB_Name = "modQuery"
' Query helpers: where clauses, route grouping, distinct values, paged downloads.
Option Explicit

Private mRe As Object

' ---- text helpers ---------------------------------------------------------------
Public Function SqlStr(ByVal s As String) As String
    SqlStr = "'" & Replace(s, "'", "''") & "'"
End Function

Public Function CollapseWs(ByVal s As String) As String
    Dim t As String
    t = Trim$(Replace(Replace(Replace(s, vbTab, " "), vbCr, " "), vbLf, " "))
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    CollapseWs = t
End Function

' 'City of Salem' / 'Salem city' -> 'salem city'
Public Function JurisKey(ByVal name As String) As String
    Dim n As String
    n = LCase$(CollapseWs(name))
    If Left$(n, 8) = "city of " Then
        n = Mid$(n, 9) & " city"
    ElseIf Left$(n, 8) = "town of " Then
        n = Mid$(n, 9) & " town"
    End If
    JurisKey = n
End Function

Public Function JurisGroup(ByVal name As String) As Long
    Dim n As String
    n = LCase$(name)
    If Left$(n, 7) = "city of" Then
        JurisGroup = 1
    ElseIf Left$(n, 7) = "town of" Then
        JurisGroup = 2
    ElseIf InStr(n, "county") > 0 Then
        JurisGroup = 0
    Else
        JurisGroup = 3
    End If
End Function

Public Function JurisSortKey(ByVal name As String) As String
    JurisSortKey = CStr(JurisGroup(name)) & "|" & JurisKey(name)
End Function

Private Function Re() As Object
    If mRe Is Nothing Then
        Set mRe = CreateObject("VBScript.RegExp")
        mRe.Pattern = "^((?:[A-Z]{2,4} )?)(I|US|VA|SC|FR)-(\d+)([NSEW]?)(.*)$"
        mRe.IgnoreCase = False
        mRe.Global = False
    End If
    Set Re = mRe
End Function

' 'BUS US-11N (2 City of Lexington)' -> prefix 'BUS ', typ 'US', num '11', dir 'N', rest ' (2 ...)'
Public Function RouteParts(ByVal name As String, ByRef prefix As String, ByRef typ As String, _
                           ByRef num As String, ByRef dirn As String, ByRef rest As String) As Boolean
    Dim m As Object
    If Not Re().Test(name) Then Exit Function
    Set m = Re().Execute(name)(0)
    prefix = m.SubMatches(0)
    typ = m.SubMatches(1)
    num = m.SubMatches(2)
    dirn = m.SubMatches(3)
    rest = m.SubMatches(4)
    RouteParts = True
End Function

' Collapse direction variants: returns labels() and members() (each a sorted string array)
Public Sub GroupRoutes(ByVal names As Variant, ByRef labels() As String, ByRef members() As Variant)
    Dim d As Object, keys As Object, i As Long, n As String, lab As String, k As String
    Dim prefix As String, typ As String, num As String, dirn As String, rest As String
    Set d = NewDict()
    Set keys = NewDict()
    For i = 0 To ArrLen(names) - 1
        n = CStr(names(i))
        If RouteParts(n, prefix, typ, num, dirn, rest) Then
            lab = prefix & typ & "-" & num & rest
            k = "0|" & TypeOrder(typ) & "|" & Format$(CLng(num), "0000000") & "|" & prefix & "|" & rest
        Else
            lab = n
            k = "1|0|0000000||" & LCase$(n)
        End If
        If Not d.Exists(lab) Then
            d(lab) = Array()
            keys(lab) = k
        End If
        Dim a As Variant
        a = d(lab)
        If ArrLen(a) = 0 Then ReDim a(0 To 0) Else ReDim Preserve a(0 To UBound(a) + 1)
        a(UBound(a)) = n
        d(lab) = a
    Next
    Dim cnt As Long
    cnt = d.Count
    If cnt = 0 Then
        Erase labels
        members = Array()
        Exit Sub
    End If
    Dim lk() As Variant, lv() As Variant, idx() As Long
    ReDim lk(0 To cnt - 1)
    ReDim lv(0 To cnt - 1)
    i = 0
    Dim key As Variant
    For Each key In d.Keys
        lk(i) = Array(keys(key))
        lv(i) = key
        i = i + 1
    Next
    idx = SortIndex(lk)
    ReDim labels(0 To cnt - 1)
    ReDim members(0 To cnt - 1)
    For i = 0 To cnt - 1
        labels(i) = lv(idx(i))
        Dim m As Variant
        m = d(lv(idx(i)))
        SortStrings m
        members(i) = m
    Next
End Sub

' 'is 81' -> 'I-81', 'SR7' -> 'VA-7'
Public Function NormalizeRoute(ByVal text As String) As String
    Dim t As String, r As Object, m As Object, p As String
    t = UCase$(CollapseWs(text))
    Set r = CreateObject("VBScript.RegExp")
    r.Pattern = "^(INTERSTATE|IS|I|US|SR|VA|SC|FR)\s*-?\s*(\d+[A-Z]?)$"
    If r.Test(t) Then
        Set m = r.Execute(t)(0)
        Select Case m.SubMatches(0)
            Case "INTERSTATE", "IS", "I": p = "I"
            Case "SR", "VA": p = "VA"
            Case Else: p = m.SubMatches(0)
        End Select
        NormalizeRoute = p & "-" & m.SubMatches(1)
    Else
        NormalizeRoute = t
    End If
End Function

Public Function RouteClause(ByVal routeText As String, ByVal routeNames As Variant) As String
    Dim i As Long, parts() As String, safe As String, sfx As Variant
    If ArrLen(routeNames) > 0 Then
        ReDim parts(0 To ArrLen(routeNames) - 1)
        For i = 0 To UBound(parts)
            parts(i) = SqlStr(CStr(routeNames(i)))
        Next
        RouteClause = "ROUTE_COMMON_NAME IN (" & Join(parts, ",") & ")"
        Exit Function
    End If
    If Len(Trim$(routeText)) = 0 Then Exit Function
    safe = Replace(NormalizeRoute(routeText), "'", "''")
    If Right$(safe, 1) Like "#" Then
        ReDim parts(0 To 6)
        i = 0
        For Each sfx In Array("N", "S", "E", "W", " ", "R")
            parts(i) = "UPPER(ROUTE_COMMON_NAME) LIKE '%" & safe & sfx & "%'"
            i = i + 1
        Next
        parts(6) = "UPPER(ROUTE_COMMON_NAME) LIKE '%" & safe & "'"
        RouteClause = "(" & Join(parts, " OR ") & ")"
    Else
        RouteClause = "UPPER(ROUTE_COMMON_NAME) LIKE '%" & safe & "%'"
    End If
End Function

Public Function BuildWhere(ByVal routeText As String, ByVal routeTypes As Variant, ByVal minSpeed As Long, _
                           ByVal maxSpeed As Long, ByVal jurisdiction As String, ByVal routeNames As Variant) As String
    Dim c As Collection, j As String, rc As String, i As Long, t() As String
    Set c = New Collection
    c.Add "CAR_SPEED_LIMIT >= " & minSpeed
    c.Add "CAR_SPEED_LIMIT <= " & maxSpeed
    If Len(jurisdiction) Then
        j = SqlStr(jurisdiction)
        c.Add "(FROM_JURISDICTION = " & j & " OR TO_JURISDICTION = " & j & ")"
    End If
    If ArrLen(routeTypes) > 0 Then
        ReDim t(0 To ArrLen(routeTypes) - 1)
        For i = 0 To UBound(t)
            t(i) = "'" & routeTypes(i) & "'"
        Next
        c.Add "RTE_TYPE_CD IN (" & Join(t, ",") & ")"
    End If
    rc = RouteClause(routeText, routeNames)
    If Len(rc) Then c.Add rc
    BuildWhere = JoinCol(c, " AND ")
End Function

Public Function VolWhere(ByVal jurisdiction As String, ByVal routeNames As Variant, ByVal routeText As String, _
                         ByVal mainOnly As Boolean) As String
    Dim c As Collection, j As String, rc As String
    Set c = New Collection
    If Len(jurisdiction) Then
        j = SqlStr(jurisdiction)
        c.Add "(FROM_JURISDICTION = " & j & " OR TO_JURISDICTION = " & j & ")"
    End If
    rc = RouteClause(routeText, routeNames)
    If Len(rc) Then c.Add rc
    If mainOnly Then
        c.Add "(LOC_COMP_DIRECTIONALITY_NAME IS NULL OR LOC_COMP_DIRECTIONALITY_NAME <> 'Master Non-Prime'" & _
              " OR ROUTE_COMMON_NAME LIKE '%Ramp%')"
    End If
    If c.Count = 0 Then VolWhere = "1=1" Else VolWhere = JoinCol(c, " AND ")
End Function

' FC RTE_NM clause for speed-service route names ("" when a name can't be mapped)
Public Function FcRouteWhere(ByVal routeNames As Variant) As String
    Dim d As Object, i As Long, prefix As String, typ As String, num As String, dirn As String, rest As String
    Set d = NewDict()
    For i = 0 To ArrLen(routeNames) - 1
        If Not RouteParts(CStr(routeNames(i)), prefix, typ, num, dirn, rest) Then Exit Function
        d("RTE_NM LIKE '%" & FcRouteCode(typ) & Format$(CLng(num), "00000") & "%'") = True
    Next
    If d.Count = 0 Then Exit Function
    Dim k As Variant, a As Variant
    a = d.Keys
    SortStrings a
    FcRouteWhere = "(" & Join(a, " OR ") & ")"
End Function

Public Function JoinCol(ByVal c As Collection, ByVal sep As String) As String
    Dim v As Variant, out As String
    For Each v In c
        If Len(out) Then out = out & sep
        out = out & v
    Next
    JoinCol = out
End Function

' ---- REST helpers ------------------------------------------------------------------
Public Function EnvelopeQs(ByVal env As Variant) As String
    If ArrLen(env) <> 4 Then Exit Function
    EnvelopeQs = Qs("geometry", "{""xmin"":" & NumStr(env(0)) & ",""ymin"":" & NumStr(env(1)) & _
                    ",""xmax"":" & NumStr(env(2)) & ",""ymax"":" & NumStr(env(3)) & _
                    ",""spatialReference"":{""wkid"":4326}}", _
                    "geometryType", "esriGeometryEnvelope", "inSR", "4326", _
                    "spatialRel", "esriSpatialRelIntersects")
End Function

' WGS84 (xmin, ymin, xmax, ymax) of the features matching where, or Empty
Public Function QueryExtent(ByVal url As String, ByVal where As String) As Variant
    Dim r As Object, e As Object
    Set r = HttpJson(url & "/query", Qs("where", where, "returnExtentOnly", "true", "outSR", "4326", "f", "json"))
    Set e = JObj(r, "extent")
    QueryExtent = Empty
    If e Is Nothing Then Exit Function
    If Not JHas(e, "xmin") Then Exit Function
    If Not IsNumeric(e("xmin")) Then Exit Function
    QueryExtent = Array(JNum(e, "xmin"), JNum(e, "ymin"), JNum(e, "xmax"), JNum(e, "ymax"))
End Function

Public Function DistinctValues(ByVal url As String, ByVal field As String, Optional ByVal where As String = "1=1") As Variant
    Dim vals As Collection, offset As Long, page As Object, feats As Variant, i As Long, v As Variant
    Set vals = New Collection
    Do
        Set page = HttpJson(url & "/query", Qs("where", where, "outFields", field, "returnDistinctValues", "true", _
                                                "returnGeometry", "false", "orderByFields", field, _
                                                "resultOffset", CStr(offset), "resultRecordCount", CStr(PAGE_SIZE), "f", "json"))
        feats = JArr(page, "features")
        For i = 0 To ArrLen(feats) - 1
            v = JStr(Attrs(feats(i)), field)
            If Len(v) Then vals.Add v
        Next
        offset = offset + ArrLen(feats)
        If ArrLen(feats) = 0 Then Exit Do
        If Not JBool(page, "exceededTransferLimit") Then Exit Do
    Loop
    DistinctValues = ColToArr(vals)
End Function

Public Function JBool(ByVal d As Object, ByVal key As String) As Boolean
    Dim v As Variant
    v = JGet(d, key)
    If VarType(v) = vbBoolean Then JBool = v
End Function

Public Function ColToArr(ByVal c As Collection) As Variant
    Dim a() As Variant, i As Long
    If c.Count = 0 Then ColToArr = Array(): Exit Function
    ReDim a(0 To c.Count - 1)
    For i = 1 To c.Count
        If IsObject(c(i)) Then Set a(i - 1) = c(i) Else a(i - 1) = c(i)
    Next
    ColToArr = a
End Function

' Job = Dictionary {url, where, env (array or Empty), fields, tag, label}
Public Function NewJob(ByVal url As String, ByVal where As String, ByVal env As Variant, ByVal fields As String, _
                       ByVal tag As Variant, ByVal label As String) As Object
    Dim j As Object
    Set j = NewDict()
    j("url") = url: j("where") = where: j("env") = env
    j("fields") = fields: j("tag") = tag: j("label") = label
    Set NewJob = j
End Function

' Download all features for the jobs (count first, then page). Reports progress to the form.
Public Function FetchJobs(ByVal jobs As Collection) As Variant
    Dim j As Object, counts() As Long, total As Long, k As Long, r As Object
    Dim feats As Collection, got As Long, offset As Long, page As Object, batch As Variant, i As Long
    ReDim counts(1 To jobs.Count)
    k = 0
    For Each j In jobs
        k = k + 1
        UiMessage "Counting " & j("label") & ChrW(8230)
        Set r = HttpJson(j("url") & "/query", Qs("where", j("where"), "f", "json", "returnCountOnly", "true") & _
                         AmpIf(EnvelopeQs(j("env"))))
        counts(k) = CLng(JNum(r, "count"))
        total = total + counts(k)
    Next
    UiProgress 0, IIf(total > 0, total, 1)
    Set feats = New Collection
    k = 0
    For Each j In jobs
        k = k + 1
        offset = 0
        Do While counts(k) > 0
            CheckCancel
            UiMessage "Downloading " & j("label") & " " & ChrW(8211) & " " & _
                      Format$(Application_Min(got + PAGE_SIZE, total), "#,##0") & " of " & Format$(total, "#,##0") & ChrW(8230)
            Set page = HttpJson(j("url") & "/query", Qs("where", j("where"), "f", "json", "outFields", j("fields"), _
                                "returnGeometry", "true", "outSR", "4326", "orderByFields", "OBJECTID", _
                                "resultOffset", CStr(offset), "resultRecordCount", CStr(PAGE_SIZE)) & _
                                AmpIf(EnvelopeQs(j("env"))))
            batch = JArr(page, "features")
            For i = 0 To ArrLen(batch) - 1
                batch(i)("_tag") = j("tag")
                feats.Add batch(i)
            Next
            offset = offset + ArrLen(batch)
            got = got + ArrLen(batch)
            UiProgress Application_Min(got, total), total
            If ArrLen(batch) = 0 Then Exit Do
            If Not JBool(page, "exceededTransferLimit") Then Exit Do
        Loop
    Next
    FetchJobs = ColToArr(feats)
End Function

Private Function AmpIf(ByVal s As String) As String
    If Len(s) Then AmpIf = "&" & s
End Function

Public Function Application_Min(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then Application_Min = a Else Application_Min = b
End Function

Public Function DMax(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then DMax = a Else DMax = b
End Function

Public Function DMin(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then DMin = a Else DMin = b
End Function

' ---- feature math ------------------------------------------------------------------
Public Function FeatureMiles(ByVal f As Object) As Double
    Dim ps As Variant, p As Long, path As Variant, i As Long, total As Double
    Dim p1 As Double, p2 As Double, dl As Double, a As Double
    ps = Paths(f)
    For p = 0 To ArrLen(ps) - 1
        path = ps(p)
        For i = 0 To ArrLen(path) - 2
            p1 = path(i)(1) * PI / 180#
            p2 = path(i + 1)(1) * PI / 180#
            dl = (path(i + 1)(0) - path(i)(0)) * PI / 180#
            a = Sin((p2 - p1) / 2) ^ 2 + Cos(p1) * Cos(p2) * Sin(dl / 2) ^ 2
            If a > 1 Then a = 1
            total = total + 7917.6 * ASin(Sqr(a))
        Next
    Next
    FeatureMiles = total
End Function

Public Function ASin(ByVal x As Double) As Double
    If x >= 1 Then
        ASin = PI / 2
    ElseIf x <= -1 Then
        ASin = -PI / 2
    Else
        ASin = Atn(x / Sqr(1 - x * x))
    End If
End Function

Public Function Atan2(ByVal y As Double, ByVal x As Double) As Double
    If x > 0 Then
        Atan2 = Atn(y / x)
    ElseIf x < 0 Then
        If y >= 0 Then Atan2 = Atn(y / x) + PI Else Atan2 = Atn(y / x) - PI
    Else
        If y > 0 Then
            Atan2 = PI / 2
        ElseIf y < 0 Then
            Atan2 = -PI / 2
        Else
            Atan2 = 0
        End If
    End If
End Function

Public Function Hypot(ByVal x As Double, ByVal y As Double) As Double
    Hypot = Sqr(x * x + y * y)
End Function

Public Function Log10(ByVal x As Double) As Double
    Log10 = Log(x) / Log(10#)
End Function

Public Function Floor(ByVal x As Double) As Double
    Floor = Int(x)
End Function

Public Function Ceil(ByVal x As Double) As Double
    Ceil = -Int(-x)
End Function

' Python round() replacement (half away from zero is fine for display)
Public Function RoundTo(ByVal x As Double, Optional ByVal digits As Long = 0) As Double
    Dim m As Double
    m = 10 ^ digits
    RoundTo = Sgn(x) * Int(Abs(x) * m + 0.5) / m
End Function

' "Nice" round number (1 significant figure)
Public Function Nice(ByVal v As Double) As Double
    Dim mag As Double
    If v <= 0 Then Nice = 1: Exit Function
    mag = 10 ^ Floor(Log10(v))
    Nice = RoundTo(v / mag) * mag
End Function

' Route without the '(Russell County)' suffix
Public Function VolRoute(ByVal a As Object) As String
    Dim s As String, p As Long
    s = Trim$(JStr(a, "ROUTE_COMMON_NAME"))
    If Right$(s, 1) = ")" Then
        p = InStrRev(s, "(")
        If p > 0 Then s = Trim$(Left$(s, p - 1))
    End If
    VolRoute = s
End Function

Public Function VolTruckPct(ByVal a As Object, ByRef has As Boolean) As Double
    Dim k As Variant, t As Double
    has = False
    For Each k In Array("PERCENT_TRUCK_2_AXLE", "PERCENT_TRUCK_3_AXLE", "PERCENT_TRUCK_1_TRAIL", "PERCENT_TRUCK_2_TRAIL")
        If JHas(a, CStr(k)) Then t = t + JNum(a, CStr(k)): has = True
    Next
    VolTruckPct = t
End Function

Public Function VolMiles(ByVal f As Object) As Double
    Dim a As Object
    Set a = Attrs(f)
    If JHas(a, "ROUTE_FROM_MEASURE") And JHas(a, "ROUTE_TO_MEASURE") Then
        If JNum(a, "ROUTE_TO_MEASURE") > JNum(a, "ROUTE_FROM_MEASURE") Then
            VolMiles = JNum(a, "ROUTE_TO_MEASURE") - JNum(a, "ROUTE_FROM_MEASURE")
            Exit Function
        End If
    End If
    VolMiles = FeatureMiles(f)
End Function

Public Function FcClassId(ByVal a As Object) As Long
    Dim d As String, base As Long, cid As Long
    If a.Exists("TMPD_FUNCTIONAL_CLASS_DSC") Then
        d = LCase$(Trim$(JStr(a, "TMPD_FUNCTIONAL_CLASS_DSC")))
        If Left$(d, 1) Like "#" Then
            base = CLng(Left$(d, 1))
        Else
            If InStr(d, vbLf) > 0 Then d = Left$(d, InStr(d, vbLf) - 1)
            base = FcNameToId(d)
        End If
        If base = 0 Then
            FcClassId = 19
        ElseIf base <= 4 Then
            FcClassId = 10 + base
        Else
            FcClassId = 15
        End If
        Exit Function
    End If
    If JHas(a, "STATE_FUNCT_CLASS_ID") Then
        If IsNumeric(a("STATE_FUNCT_CLASS_ID")) Then
            cid = CLng(a("STATE_FUNCT_CLASS_ID"))
            If FcExists(cid) Then FcClassId = cid: Exit Function
        End If
    End If
    cid = FcNameToId(JStr(a, "FUNCT_CLASS_DESC"))
    If cid = 0 Then cid = 7
    FcClassId = cid
End Function

' 'R-VA   US00019NB' -> 'US 19', 'S-VA060NP PRICES FORK RD' -> 'Prices Fork Rd'
Public Function FcRouteLabel(ByVal a As Object) As String
    Dim nm As String, r As Object, m As Object
    nm = Trim$(JStr(a, "RTE_NM"))
    Set r = CreateObject("VBScript.RegExp")
    r.Pattern = "^R-VA[\d ]*(IS|US|SR|SC|FR)0*(\d+)"
    If r.Test(nm) Then
        Set m = r.Execute(nm)(0)
        Select Case m.SubMatches(0)
            Case "IS": FcRouteLabel = "I-" & m.SubMatches(1)
            Case "US": FcRouteLabel = "US " & m.SubMatches(1)
            Case "SR": FcRouteLabel = "VA " & m.SubMatches(1)
            Case "SC": FcRouteLabel = "SC " & m.SubMatches(1)
            Case "FR": FcRouteLabel = "FR " & m.SubMatches(1)
        End Select
        Exit Function
    End If
    r.Pattern = "^S-VA\d*\w\w (.+)"
    If r.Test(nm) Then
        FcRouteLabel = StrConv(Trim$(r.Execute(nm)(0).SubMatches(0)), vbProperCase)
    End If
End Function

' ---- sorting -------------------------------------------------------------------------
' Stable merge sort; keys(i) is an array (tuple) of comparable values. Returns index order.
Public Function SortIndex(ByRef keys() As Variant) As Long()
    Dim n As Long, idx() As Long, tmp() As Long, i As Long
    n = UBound(keys) - LBound(keys) + 1
    If n <= 0 Then SortIndex = idx: Exit Function
    ReDim idx(0 To n - 1)
    ReDim tmp(0 To n - 1)
    For i = 0 To n - 1
        idx(i) = i + LBound(keys)
    Next
    MSort keys, idx, tmp, 0, n - 1
    SortIndex = idx
End Function

Private Sub MSort(ByRef keys() As Variant, ByRef idx() As Long, ByRef tmp() As Long, ByVal lo As Long, ByVal hi As Long)
    Dim md As Long, i As Long, j As Long, k As Long
    If hi - lo < 1 Then Exit Sub
    md = (lo + hi) \ 2
    MSort keys, idx, tmp, lo, md
    MSort keys, idx, tmp, md + 1, hi
    i = lo: j = md + 1: k = lo
    Do While i <= md And j <= hi
        If CmpTuple(keys(idx(j)), keys(idx(i))) < 0 Then
            tmp(k) = idx(j): j = j + 1
        Else
            tmp(k) = idx(i): i = i + 1
        End If
        k = k + 1
    Loop
    Do While i <= md: tmp(k) = idx(i): i = i + 1: k = k + 1: Loop
    Do While j <= hi: tmp(k) = idx(j): j = j + 1: k = k + 1: Loop
    For k = lo To hi
        idx(k) = tmp(k)
    Next
End Sub

Public Function CmpTuple(ByVal a As Variant, ByVal b As Variant) As Long
    Dim i As Long, x As Variant, y As Variant
    For i = 0 To UBound(a)
        x = a(i): y = b(i)
        If VarType(x) = vbString Or VarType(y) = vbString Then
            CmpTuple = StrComp(CStr(x), CStr(y), vbBinaryCompare)
        ElseIf x < y Then
            CmpTuple = -1
        ElseIf x > y Then
            CmpTuple = 1
        Else
            CmpTuple = 0
        End If
        If CmpTuple <> 0 Then Exit Function
    Next
End Function

Public Sub SortStrings(ByRef a As Variant)
    Dim i As Long, j As Long, t As Variant
    For i = LBound(a) + 1 To UBound(a)
        t = a(i)
        j = i - 1
        Do While j >= LBound(a)
            If StrComp(CStr(a(j)), CStr(t), vbBinaryCompare) <= 0 Then Exit Do
            a(j + 1) = a(j)
            j = j - 1
        Loop
        a(j + 1) = t
    Next
End Sub

' Natural sort key ("Route 10" after "Route 9")
Public Function NaturalKey(ByVal s As String) As String
    Dim i As Long, c As String, out As String, num As String
    s = LCase$(s)
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c Like "#" Then
            num = num & c
        Else
            If Len(num) Then out = out & Chr$(1) & Format$(Len(num), "00") & num: num = ""
            out = out & c
        End If
    Next
    If Len(num) Then out = out & Chr$(1) & Format$(Len(num), "00") & num
    NaturalKey = out
End Function

' ---- progress callbacks into the form --------------------------------------------------
Public Sub UiMessage(ByVal msg As String)
    On Error Resume Next
    If Not gForm Is Nothing Then gForm.SetStatus msg, ""
    DoEvents
End Sub

Public Sub UiProgress(ByVal cur As Double, ByVal total As Double)
    On Error Resume Next
    If Not gForm Is Nothing Then gForm.SetProgress cur, total
    DoEvents
End Sub
