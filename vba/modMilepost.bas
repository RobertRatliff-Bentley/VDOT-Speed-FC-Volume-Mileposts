Attribute VB_Name = "modMilepost"
' VDOT LRS milepost engine (port of the Python Client / clipped_roads / locate_events / Native).
' Source geometry is Web Mercator (EPSG:3857) XYM; measures are Official State Mileage (miles).
Option Explicit

Private Const R_EARTH As Double = 6378137#
Private Const XY_EPS As Double = 0#
Private Const NOM As Double = -1E+300          ' "no M value" sentinel

Private mRouteMeta As Object
Private mCountyMeta As Object
Private mSourceInfo As Object

' county polygon edge index (y-bands) used for clipping and point-in-polygon
Private EX0() As Double, EY0() As Double, EX1() As Double, EY1() As Double
Private mEdgeN As Long
Private mBandStart() As Long, mBandIdx() As Long, mBands As Long
Private mMinY As Double, mMaxY As Double, mBandH As Double
Private mStamp() As Long, mStampN As Long

' ---- small helpers ---------------------------------------------------------------------------------
Private Sub Fail(ByVal msg As String)
    Err.Raise vbObjectError + 900, "Mileposts", msg
End Sub

Public Function ValidM(ByVal m As Variant) As Boolean
    If IsNull(m) Or IsEmpty(m) Then Exit Function
    If Not IsNumeric(m) Then Exit Function
    ValidM = (CDbl(m) > -1E+30)
End Function

Private Function Dist(ByVal ax As Double, ByVal ay As Double, ByVal bx As Double, ByVal by As Double) As Double
    Dist = Sqr((ax - bx) ^ 2 + (ay - by) ^ 2)
End Function

Public Function MpFmt(ByVal v As Double) As String
    If Abs(v) < 0.0005 Then v = 0
    MpFmt = Replace(Format$(v, "0.000"), ",", ".")
End Function

Private Function F1(ByVal v As Double) As String
    F1 = Replace(Format$(v, "0.0"), ",", ".")
End Function

Public Function HalfMiles(ByVal b As Double, ByVal e As Double) As Variant
    Dim first As Long, last As Long, i As Long, out() As Double
    If b > e Then Fail "Invalid LRS measure range."
    first = -Int(-CDec(CStr(b)) * 2)
    last = Int(CDec(CStr(e)) * 2)
    If last < first Then HalfMiles = Array(): Exit Function
    ReDim out(0 To last - first)
    For i = first To last
        out(i - first) = i / 2
    Next
    HalfMiles = out
End Function

Private Function Interp(ByVal a As Variant, ByVal b As Variant, ByVal f As Double) As Variant
    Dim m As Variant
    If f = 0 Then Interp = Array(a(0), a(1), a(2)): Exit Function
    If f = 1 Then Interp = Array(b(0), b(1), b(2)): Exit Function
    If ValidM(a(2)) And ValidM(b(2)) Then m = a(2) + f * (b(2) - a(2)) Else m = Null
    Interp = Array(a(0) + f * (b(0) - a(0)), a(1) + f * (b(1) - a(1)), m)
End Function

' ---- county polygon --------------------------------------------------------------------------------
Private Sub BuildPolygon(ByVal rings As Variant)
    Dim r As Long, i As Long, ring As Variant, n As Long, k As Long, area As Double, ext As Boolean
    Dim b As Long, b0 As Long, b1 As Long, cnt() As Long, pos() As Long, y0 As Double, y1 As Double
    mEdgeN = 0
    mMinY = 1E+300: mMaxY = -1E+300
    For r = 0 To ArrLen(rings) - 1
        ring = rings(r)
        n = ArrLen(ring)
        If n < 4 Then Fail "County has an unclosed or incomplete polygon ring."
        If ring(0)(0) <> ring(n - 1)(0) Or ring(0)(1) <> ring(n - 1)(1) Then Fail "County has an unclosed or incomplete polygon ring."
        area = 0
        For i = 0 To n - 2
            area = area + ring(i)(0) * ring(i + 1)(1) - ring(i + 1)(0) * ring(i)(1)
        Next
        If area < 0 Then ext = True
        mEdgeN = mEdgeN + n - 1
    Next
    If Not ext Then Fail "No clockwise exterior ring in the official county geometry."
    ReDim EX0(0 To mEdgeN - 1): ReDim EY0(0 To mEdgeN - 1): ReDim EX1(0 To mEdgeN - 1): ReDim EY1(0 To mEdgeN - 1)
    ReDim mStamp(0 To mEdgeN - 1)
    k = 0
    For r = 0 To ArrLen(rings) - 1
        ring = rings(r)
        For i = 0 To ArrLen(ring) - 2
            EX0(k) = ring(i)(0): EY0(k) = ring(i)(1): EX1(k) = ring(i + 1)(0): EY1(k) = ring(i + 1)(1)
            If EY0(k) < mMinY Then mMinY = EY0(k)
            If EY0(k) > mMaxY Then mMaxY = EY0(k)
            k = k + 1
        Next
    Next
    mBands = 512
    mBandH = (mMaxY - mMinY) / mBands
    If mBandH <= 0 Then mBandH = 1
    ReDim cnt(0 To mBands)
    For k = 0 To mEdgeN - 1
        BandRange EY0(k), EY1(k), b0, b1
        For b = b0 To b1: cnt(b) = cnt(b) + 1: Next
    Next
    ReDim mBandStart(0 To mBands + 1)
    For b = 0 To mBands
        mBandStart(b + 1) = mBandStart(b) + cnt(b)
    Next
    ReDim mBandIdx(0 To mBandStart(mBands + 1))
    ReDim pos(0 To mBands)
    For b = 0 To mBands: pos(b) = mBandStart(b): Next
    For k = 0 To mEdgeN - 1
        BandRange EY0(k), EY1(k), b0, b1
        For b = b0 To b1
            mBandIdx(pos(b)) = k: pos(b) = pos(b) + 1
        Next
    Next
End Sub

Private Sub BandRange(ByVal ya As Double, ByVal yb As Double, ByRef b0 As Long, ByRef b1 As Long)
    Dim t As Double
    If ya > yb Then t = ya: ya = yb: yb = t
    b0 = Int((ya - mMinY) / mBandH): b1 = Int((yb - mMinY) / mBandH)
    If b0 < 0 Then b0 = 0
    If b0 > mBands Then b0 = mBands
    If b1 > mBands Then b1 = mBands
    If b1 < b0 Then b1 = b0
End Sub

' even-odd test across every ring (boundary counts as inside, like shapely covers)
Public Function InCounty(ByVal x As Double, ByVal y As Double) As Boolean
    Dim b As Long, j As Long, k As Long, inside As Boolean, xi As Double
    If y < mMinY Or y > mMaxY Then Exit Function
    b = Int((y - mMinY) / mBandH)
    If b > mBands Then b = mBands
    For j = mBandStart(b) To mBandStart(b + 1) - 1
        k = mBandIdx(j)
        If (EY0(k) > y) <> (EY1(k) > y) Then
            xi = EX0(k) + (y - EY0(k)) * (EX1(k) - EX0(k)) / (EY1(k) - EY0(k))
            If Abs(xi - x) < 0.000001 Then InCounty = True: Exit Function
            If xi > x Then inside = Not inside
        ElseIf EY0(k) = y And EY1(k) = y Then
            If (x - EX0(k)) * (x - EX1(k)) <= 0 Then InCounty = True: Exit Function
        End If
    Next
    InCounty = inside
End Function

' fractional pieces [f0,f1] of segment a-b that lie inside the county
Private Function SegPieces(ByVal ax As Double, ByVal ay As Double, ByVal bx As Double, ByVal by As Double) As Collection
    Dim ts() As Double, n As Long, b0 As Long, b1 As Long, b As Long, j As Long, k As Long
    Dim dx As Double, dy As Double, ex As Double, ey As Double, den As Double, t As Double, u As Double
    Dim i As Long, tm As Double, out As New Collection, cur0 As Double, cur1 As Double, open_ As Boolean
    ReDim ts(0 To 15)
    ts(0) = 0: ts(1) = 1: n = 2
    dx = bx - ax: dy = by - ay
    mStampN = mStampN + 1
    BandRange ay, by, b0, b1
    If Not ((ay < mMinY And by < mMinY) Or (ay > mMaxY And by > mMaxY)) Then
        For b = b0 To b1
            For j = mBandStart(b) To mBandStart(b + 1) - 1
                k = mBandIdx(j)
                If mStamp(k) <> mStampN Then
                    mStamp(k) = mStampN
                    ex = EX1(k) - EX0(k): ey = EY1(k) - EY0(k)
                    den = dx * ey - dy * ex
                    If den <> 0 Then
                        t = ((EX0(k) - ax) * ey - (EY0(k) - ay) * ex) / den
                        u = ((EX0(k) - ax) * dy - (EY0(k) - ay) * dx) / den
                        If t > 0 And t < 1 And u >= 0 And u <= 1 Then
                            If n > UBound(ts) Then ReDim Preserve ts(0 To n * 2)
                            ts(n) = t: n = n + 1
                        End If
                    End If
                End If
            Next
        Next
    End If
    For i = 1 To n - 1                 ' insertion sort (few crossings)
        t = ts(i): j = i - 1
        Do While j >= 0
            If ts(j) <= t Then Exit Do
            ts(j + 1) = ts(j): j = j - 1
        Loop
        ts(j + 1) = t
    Next
    For i = 0 To n - 2
        If ts(i + 1) - ts(i) > 0 Then
            tm = (ts(i) + ts(i + 1)) / 2
            If InCounty(ax + tm * dx, ay + tm * dy) Then
                If open_ And Abs(ts(i) - cur1) < 1E-15 Then
                    cur1 = ts(i + 1)
                Else
                    If open_ Then out.Add Array(cur0, cur1)
                    cur0 = ts(i): cur1 = ts(i + 1): open_ = True
                End If
            End If
        End If
    Next
    If open_ Then out.Add Array(cur0, cur1)
    Set SegPieces = out
End Function

' ---- route geometry -------------------------------------------------------------------------------
Private Function ParsePaths(ByVal g As Object) As Variant
    Dim ps As Variant, p As Long, v As Long, path As Variant, verts() As Variant, out As New Collection, m As Variant
    If Not JBool(g, "hasM") Then Fail "Route response contains no M-values. Request returnM=true; " & _
        "do not use GeoJSON. Official mileposts cannot be fabricated."
    If JBool(g, "hasZ") Then Fail "Unexpected XYZM schema; this version accepts authoritative XYM only."
    ps = JArr(g, "paths")
    For p = 0 To ArrLen(ps) - 1
        path = ps(p)
        If ArrLen(path) >= 2 Then
            ReDim verts(0 To ArrLen(path) - 1)
            For v = 0 To ArrLen(path) - 1
                If ArrLen(path(v)) <> 3 Then Fail "Unexpected route vertex schema; expected finite XYM."
                m = path(v)(2)
                If Not ValidM(m) Then m = Null
                verts(v) = Array(CDbl(path(v)(0)), CDbl(path(v)(1)), m)
            Next
            out.Add verts
        End If
    Next
    If out.Count = 0 Then Fail "Route has no usable multipart geometry."
    ParsePaths = ColToArr(out)
End Function

Private Function MergeIntervals(ByVal c As Collection) As Collection
    Dim keys() As Variant, idx() As Long, i As Long, out As New Collection, lo As Double, hi As Double, have As Boolean
    If c.Count = 0 Then Set MergeIntervals = out: Exit Function
    ReDim keys(0 To c.Count - 1)
    For i = 1 To c.Count: keys(i - 1) = c(i): Next
    idx = SortIndex(keys)
    For i = 0 To UBound(idx)
        If have And keys(idx(i))(0) <= hi + MEASURE_EPS Then
            hi = DMax(hi, keys(idx(i))(1))
        Else
            If have Then out.Add Array(lo, hi)
            lo = keys(idx(i))(0): hi = keys(idx(i))(1): have = True
        End If
    Next
    out.Add Array(lo, hi)
    Set MergeIntervals = out
End Function

Private Function WithinIntervals(ByVal v As Double, ByVal ivs As Collection) As Boolean
    Dim iv As Variant
    For Each iv In ivs
        If iv(0) - MEASURE_EPS <= v And v <= iv(1) + MEASURE_EPS Then WithinIntervals = True: Exit Function
    Next
End Function

Private Sub ClippedRoads(ByVal paths As Variant, ByVal useRange As Boolean, ByVal lo As Double, ByVal hi As Double, _
                         ByRef roads As Collection, ByRef intervals As Collection, ByRef issues As Object)
    Dim pi_ As Long, si As Long, path As Variant, a As Variant, b As Variant, cur As Collection
    Dim pcs As Collection, pc As Variant, f0 As Double, f1 As Double, q0 As Double, q1 As Double, t As Double
    Dim pieces As Collection, raw As New Collection, c0 As Variant, c1 As Variant, last As Variant, lastF1 As Double
    Set roads = New Collection
    Set issues = NewDict()
    For pi_ = 0 To ArrLen(paths) - 1
        path = paths(pi_)
        Set cur = Nothing
        For si = 0 To ArrLen(path) - 2
            If (si And 63) = 0 Then CheckCancel: DoEvents
            a = path(si): b = path(si + 1)
            Set pieces = New Collection
            If Dist(a(0), a(1), b(0), b(1)) > XY_EPS Then
                Set pcs = SegPieces(a(0), a(1), b(0), b(1))
                For Each pc In pcs
                    f0 = pc(0): f1 = pc(1)
                    If Not (ValidM(a(2)) And ValidM(b(2))) Then
                        issues("Path " & pi_ & ", segment " & si & ": missing calibration.") = True
                        If useRange Then Fail "Measure-range clipping crosses missing calibration. " & _
                                              "Use a calibrated route or obtain VDOT LRS data."
                    Else
                        c0 = Interp(a, b, f0): c1 = Interp(a, b, f1)
                        raw.Add Array(DMin(c0(2), c1(2)), DMax(c0(2), c1(2)))
                        If useRange Then
                            If Abs(b(2) - a(2)) <= MEASURE_EPS Then
                                If Not (lo <= a(2) And a(2) <= hi) Then GoTo nextPiece
                            Else
                                q0 = (lo - a(2)) / (b(2) - a(2)): q1 = (hi - a(2)) / (b(2) - a(2))
                                If q0 > q1 Then t = q0: q0 = q1: q1 = t
                                f0 = DMax(f0, q0): f1 = DMin(f1, q1)
                            End If
                        End If
                    End If
                    If f1 - f0 > 1E-12 Then pieces.Add Array(f0, f1, Interp(a, b, f0), Interp(a, b, f1))
nextPiece:
                Next
            End If
            lastF1 = -1
            For Each pc In pieces
                c0 = pc(2): c1 = pc(3)
                If Not cur Is Nothing Then
                    last = cur(cur.Count)
                    If Dist(last(0), last(1), c0(0), c0(1)) <= XY_EPS Then
                        cur.Add c1
                    Else
                        roads.Add ColToArr(cur)
                        Set cur = New Collection: cur.Add c0: cur.Add c1
                    End If
                Else
                    Set cur = New Collection: cur.Add c0: cur.Add c1
                End If
                lastF1 = pc(1)
            Next
            If pieces.Count = 0 Or lastF1 < 1 - 1E-12 Then
                If Not cur Is Nothing Then roads.Add ColToArr(cur): Set cur = Nothing
            End If
        Next
        If Not cur Is Nothing Then roads.Add ColToArr(cur)
    Next
    Set intervals = MergeIntervals(raw)
End Sub

Private Sub LocateEvents(ByVal paths As Variant, ByVal lo As Double, ByVal hi As Double, _
                         ByRef events As Collection, ByRef omissions As Collection)
    Dim ms As Variant, mi As Long, measure As Double, pi_ As Long, si As Long, path As Variant, a As Variant, b As Variant
    Dim cands As Collection, amb As Object, f As Double, pt As Variant, sgnV As Double, ev As Variant
    Dim uniq As Collection, c As Variant, j As Long, dup As Long, tmp As Collection, u As Variant, k As Variant, reason As String
    Set events = New Collection
    Set omissions = New Collection
    ms = HalfMiles(lo, hi)
    For mi = 0 To ArrLen(ms) - 1
        measure = ms(mi)
        CheckCancel
        If (mi And 7) = 0 Then UiMessage "Locating half-mile event " & (mi + 1) & "/" & ArrLen(ms) & "..."
        Set cands = New Collection
        Set amb = NewDict()
        For pi_ = 0 To ArrLen(paths) - 1
            path = paths(pi_)
            For si = 0 To ArrLen(path) - 2
                a = path(si): b = path(si + 1)
                If ValidM(a(2)) And ValidM(b(2)) Then
                    If DMin(a(2), b(2)) - MEASURE_EPS <= measure And measure <= DMax(a(2), b(2)) + MEASURE_EPS Then
                        If Abs(a(2) - b(2)) <= MEASURE_EPS Then
                            If Abs(measure - a(2)) <= MEASURE_EPS Then
                                If PlateauTouches(a, b) Then
                                    If Dist(a(0), a(1), b(0), b(1)) > XY_EPS Then
                                        amb("repeated-measure plateau") = True
                                    Else
                                        cands.Add Array(measure, a(0), a(1), 0#, 0#, pi_, si)
                                    End If
                                End If
                            End If
                        Else
                            f = (measure - a(2)) / (b(2) - a(2))
                            If f < 0 Then f = 0
                            If f > 1 Then f = 1
                            pt = Interp(a, b, f)
                            If InCounty(pt(0), pt(1)) Then
                                If Dist(a(0), a(1), b(0), b(1)) <= XY_EPS Then
                                    If f > 0 And f < 1 Then
                                        amb("coincident XY with changing M (calibration discontinuity)") = True
                                    Else
                                        cands.Add Array(measure, pt(0), pt(1), 0#, 0#, pi_, si)
                                    End If
                                Else
                                    If b(2) > a(2) Then sgnV = 1 Else sgnV = -1
                                    cands.Add Array(measure, pt(0), pt(1), sgnV * (b(0) - a(0)), sgnV * (b(1) - a(1)), pi_, si)
                                End If
                            End If
                        End If
                    End If
                End If
            Next
        Next
        If amb.Count > 0 Then
            Dim ks As Variant
            ks = amb.keys
            SortStrings ks
            omissions.Add Omission(measure, Join(ks, "; "))
        Else
            Set uniq = New Collection
            For Each c In cands
                dup = 0
                For j = 1 To uniq.Count
                    If Dist(uniq(j)(1), uniq(j)(2), c(1), c(2)) <= XY_EPS Then dup = j: Exit For
                Next
                If dup = 0 Then
                    uniq.Add c
                ElseIf uniq(dup)(3) = 0 And uniq(dup)(4) = 0 And (c(3) <> 0 Or c(4) <> 0) Then
                    Set tmp = New Collection
                    For j = 1 To uniq.Count
                        If j = dup Then tmp.Add c Else tmp.Add uniq(j)
                    Next
                    Set uniq = tmp
                End If
            Next
            If uniq.Count = 0 Then omissions.Add Omission(measure, "No calibrated location inside county; " & _
                                                    "route gap, outside county, or missing M-values.")
            For Each u In uniq
                If u(3) = 0 And u(4) = 0 Then
                    omissions.Add Omission(measure, "No valid tangent for offset at repeated vertex.")
                Else
                    events.Add u
                End If
            Next
            If uniq.Count > 1 Then omissions.Add Omission(measure, "Multiple distinct calibrated locations (" & _
                                                 uniq.Count & "); retained separately, not merged by road number.")
        End If
    Next
End Sub

Private Function PlateauTouches(ByVal a As Variant, ByVal b As Variant) As Boolean
    Dim pcs As Collection
    If InCounty(a(0), a(1)) Or InCounty(b(0), b(1)) Then PlateauTouches = True: Exit Function
    If Dist(a(0), a(1), b(0), b(1)) > 0 Then
        Set pcs = SegPieces(a(0), a(1), b(0), b(1))
        PlateauTouches = pcs.Count > 0
    End If
End Function

Private Function Omission(ByVal measure As Variant, ByVal reason As String) As Object
    Dim d As Object
    Set d = NewDict()
    d("measure") = measure
    d("reason") = reason
    Set Omission = d
End Function

' ---- REST client -------------------------------------------------------------------------------------
Private Sub ValidateMeta(ByVal meta As Object, ByVal fields As String, ByVal geomType As String)
    Dim have As Object, fs As Variant, i As Long, f As Variant, missing As String, sr As Object, wk As Double
    Set have = NewDict()
    fs = JArr(meta, "fields")
    For i = 0 To ArrLen(fs) - 1
        have(JStr(fs(i), "name")) = True
    Next
    For Each f In Split(fields, ",")
        If Not have.Exists(f) Then missing = missing & IIf(Len(missing), ", ", "") & f
    Next
    If Len(missing) > 0 Or JStr(meta, "geometryType") <> geomType Then
        Fail "Official schema changed; missing fields [" & missing & "], geometry " & JStr(meta, "geometryType") & _
             ". Reverify field mappings."
    End If
    Set sr = Nothing
    If JHas(meta, "extent") Then Set sr = JObj(JObj(meta, "extent"), "spatialReference")
    If Not sr Is Nothing Then
        If JHas(sr, "latestWkid") Then wk = JNum(sr, "latestWkid") Else wk = JNum(sr, "wkid")
    End If
    If wk <> 3857 Then Fail "Source spatial reference changed; reverify transformation."
End Sub

Public Sub MpInspect()
    Dim svc As Object, item As Object, loc As Object, d As Object
    UiMessage "Verifying official route and county service schemas..."
    Set mRouteMeta = HttpJson(ROUTES_URL, "")
    Set mCountyMeta = HttpJson(COUNTIES_URL, "")
    ValidateMeta mRouteMeta, ROUTE_FIELDS, "esriGeometryPolyline"
    ValidateMeta mCountyMeta, COUNTY_FIELDS, "esriGeometryPolygon"
    If Not JBool(mRouteMeta, "hasM") Or JBool(mRouteMeta, "hasZ") Then
        Fail "Official Route Master no longer supplies supported XYM calibration."
    End If
    Set svc = HttpJson(Left$(ROUTES_URL, InStrRev(ROUTES_URL, "/") - 1), "")
    On Error Resume Next
    Set item = HttpJson("https://www.arcgis.com/sharing/rest/content/items/f0fab44361e342298880d1d848a4e720", "")
    Set loc = HttpJson("https://www.arcgis.com/sharing/rest/content/items/d28169c81fd94122a858f47e6607d29b", "")
    On Error GoTo 0
    Set d = NewDict()
    d("portal") = PORTAL
    d("route_url") = ROUTES_URL
    d("county_url") = COUNTIES_URL
    d("route_description") = JGet(svc, "serviceDescription")
    If item Is Nothing Then d("route_item_modified") = Null Else d("route_item_modified") = JGet(item, "modified")
    If loc Is Nothing Then d("county_item_modified") = Null Else d("county_item_modified") = JGet(loc, "modified")
    Set d("spatial_reference") = JObj(JObj(mRouteMeta, "extent"), "spatialReference")
    d("measure_system") = "OSM"
    d("measure_units") = "miles"
    d("measure_authority") = GUIDE
    d("accessed_utc") = UtcNow()
    d("locate_method") = "Interpolation between original calibrated XYM vertices; no length scaling"
    d("endpoint_identity_tolerance_source_metres") = XY_EPS
    Set mSourceInfo = d
End Sub

Private Function OidField(ByVal meta As Object) As String
    Dim fs As Variant, i As Long
    fs = JArr(meta, "fields")
    For i = 0 To ArrLen(fs) - 1
        If JStr(fs(i), "type") = "esriFieldTypeOID" Then OidField = JStr(fs(i), "name"): Exit Function
    Next
    OidField = "OBJECTID"
End Function

' params: where, geometry(json), geometryType, inSR, spatialRel, outFields, returnGeometry, returnM
Private Function QueryAll(ByVal url As String, ByVal meta As Object, ByVal where As String, ByVal geomJson As String, _
                          ByVal outFields As String, ByVal retGeom As Boolean, ByVal retM As Boolean) As Collection
    Dim body As String, res As Object, ids As Variant, n As Long, i As Long, sz As Long, s As Long
    Dim idl() As Double, j As Long, t As Double, out As New Collection, oid As String, batch() As Double
    oid = OidField(meta)
    If Len(geomJson) Then
        body = Qs("where", where, "geometry", geomJson, "geometryType", "esriGeometryPolygon", "inSR", "3857", _
                  "spatialRel", "esriSpatialRelIntersects", "returnIdsOnly", True)
    Else
        body = Qs("where", where, "returnIdsOnly", True)
    End If
    Set res = HttpJson(url & "/query", body)
    If JBool(res, "exceededTransferLimit") Then Fail "Object-ID query was truncated; refusing incomplete route list."
    ids = JArr(res, "objectIds")
    n = ArrLen(ids)
    If n = 0 Then Set QueryAll = out: Exit Function
    ReDim idl(0 To n - 1)
    For i = 0 To n - 1: idl(i) = CDbl(ids(i)): Next
    For i = 1 To n - 1
        t = idl(i): j = i - 1
        Do While j >= 0
            If idl(j) <= t Then Exit Do
            idl(j + 1) = idl(j): j = j - 1
        Loop
        idl(j + 1) = t
    Next
    sz = JNum(meta, "maxRecordCount", 1000)
    If sz > 250 Then sz = 250
    For s = 0 To n - 1 Step sz
        UiMessage "Retrieving official features " & (s + 1) & "-" & DMin(s + sz, n) & " of " & n & "..."
        ReDim batch(0 To DMin(s + sz, n) - s - 1)
        For i = 0 To UBound(batch): batch(i) = idl(s + i): Next
        FetchBatch url, batch, oid, outFields, retGeom, retM, out
    Next
    Set QueryAll = out
End Function

Private Sub FetchBatch(ByVal url As String, ByRef batch() As Double, ByVal oid As String, ByVal outFields As String, _
                       ByVal retGeom As Boolean, ByVal retM As Boolean, ByVal out As Collection)
    Dim s As String, i As Long, res As Object, fs As Variant, got As Object, ok As Boolean, md As Long
    Dim a() As Double, b() As Double, sr As Object, wk As Double
    CheckCancel
    For i = 0 To UBound(batch)
        s = s & IIf(i, ",", "") & CStr(batch(i))
    Next
    Set res = HttpJson(url & "/query", Qs("objectIds", s, "outFields", outFields, "returnGeometry", retGeom, _
                                          "returnM", IIf(retM, True, Empty)))
    fs = JArr(res, "features")
    Set got = NewDict()
    For i = 0 To ArrLen(fs) - 1
        got(CStr(JNum(Attrs(fs(i)), oid))) = True
    Next
    ok = Not JBool(res, "exceededTransferLimit") And got.Count = UBound(batch) + 1
    If ok Then
        For i = 0 To UBound(batch)
            If Not got.Exists(CStr(batch(i))) Then ok = False: Exit For
        Next
    End If
    If Not ok Then
        If UBound(batch) = 0 Then Fail "Incomplete query for " & url & ", object " & batch(0) & _
                                       "; data may have changed during this run."
        md = (UBound(batch) + 1) \ 2
        ReDim a(0 To md - 1): ReDim b(0 To UBound(batch) - md)
        For i = 0 To md - 1: a(i) = batch(i): Next
        For i = md To UBound(batch): b(i - md) = batch(i): Next
        FetchBatch url, a, oid, outFields, retGeom, retM, out
        FetchBatch url, b, oid, outFields, retGeom, retM, out
        Exit Sub
    End If
    If retGeom Then
        Set sr = JObj(res, "spatialReference")
        If Not sr Is Nothing Then
            If JHas(sr, "latestWkid") Then wk = JNum(sr, "latestWkid") Else wk = JNum(sr, "wkid")
        End If
        If wk <> 3857 Then Fail "Unexpected query spatial reference."
    End If
    For i = 0 To ArrLen(fs) - 1
        out.Add fs(i)
    Next
End Sub

' counties: Variant array of attribute dictionaries, naturally sorted by NAME
Public Function MpCounties() As Variant
    Dim fs As Collection, keys() As Variant, idx() As Long, i As Long, out() As Variant
    If mCountyMeta Is Nothing Then MpInspect
    Set fs = QueryAll(COUNTIES_URL, mCountyMeta, "JURISTYPE='CO'", "", COUNTY_FIELDS, False, False)
    If fs.Count = 0 Then MpCounties = Array(): Exit Function
    ReDim keys(0 To fs.Count - 1)
    For i = 1 To fs.Count
        keys(i - 1) = Array(NaturalKey(JStr(Attrs(fs(i)), "NAME")))
    Next
    idx = SortIndex(keys)
    ReDim out(0 To fs.Count - 1)
    For i = 0 To UBound(idx)
        Set out(i) = Attrs(fs(idx(i) + 1))
    Next
    MpCounties = out
End Function

Private Function CountyGeometry(ByVal county As Object) As Object
    Dim fs As Collection
    If mCountyMeta Is Nothing Then MpInspect
    Set fs = QueryAll(COUNTIES_URL, mCountyMeta, "OBJECTID=" & CLng(JNum(county, "OBJECTID")), "", "*", True, False)
    If fs.Count <> 1 Then Fail "County selection no longer resolves to exactly one feature."
    Set CountyGeometry = JObj(fs(1), "geometry")
    BuildPolygon JArr(CountyGeometry, "rings")
End Function

Public Function MpRoutesInCounty(ByVal county As Object) As Collection
    Dim g As Object, gj As String
    If mRouteMeta Is Nothing Then MpInspect
    Set g = CountyGeometry(county)
    gj = "{""rings"":" & JsonStr(JGet(g, "rings")) & ",""spatialReference"":{""wkid"":3857}}"
    Set MpRoutesInCounty = QueryAll(ROUTES_URL, mRouteMeta, "RTE_NBR IS NOT NULL", gj, ROUTE_FIELDS, False, False)
End Function

' group routes by (RTE_NBR, RTE_CATEGORY_NM, RTE_TYPE_NM): labels(i) and members(i) = array of attribute dicts
Public Sub MpRoadGroups(ByVal feats As Collection, ByRef labels() As String, ByRef members() As Variant, _
                        ByRef keyParts() As Variant)
    Dim g As Object, order As Collection, f As Variant, a As Object, k As String, c As Collection
    Dim keys() As Variant, idx() As Long, i As Long, kv As Variant
    Set g = NewDict()
    Set order = New Collection
    For Each f In feats
        Set a = Attrs(f)
        k = CStr(Nz(JGet(a, "RTE_NBR"))) & Chr$(0) & CStr(Nz(JGet(a, "RTE_CATEGORY_NM"))) & Chr$(0) & CStr(Nz(JGet(a, "RTE_TYPE_NM")))
        If Not g.Exists(k) Then
            Set c = New Collection
            g.Add k, c
            order.Add k
        End If
        g(k).Add a
    Next
    If order.Count = 0 Then
        ReDim labels(-1 To -1): ReDim members(-1 To -1): ReDim keyParts(-1 To -1)
        Exit Sub
    End If
    ReDim keys(0 To order.Count - 1)
    For i = 1 To order.Count
        kv = Split(order(i), Chr$(0))
        keys(i - 1) = Array(NaturalKey(kv(0)), NaturalKey(kv(1)), NaturalKey(kv(2)))
    Next
    idx = SortIndex(keys)
    ReDim labels(0 To UBound(idx)): ReDim members(0 To UBound(idx)): ReDim keyParts(0 To UBound(idx))
    For i = 0 To UBound(idx)
        k = order(idx(i) + 1)
        kv = Split(k, Chr$(0))
        keyParts(i) = kv
        members(i) = ColToArr(g(k))
        labels(i) = kv(0) & "  " & ChrW$(183) & "  " & kv(1) & " / " & kv(2) & "  (" & g(k).Count & " LRS variant" & _
                    IIf(g(k).Count = 1, "", "s") & ")"
    Next
End Sub

Private Function Nz(ByVal v As Variant) As Variant
    If IsNull(v) Or IsEmpty(v) Then Nz = "None" Else Nz = v
End Function

Public Function MpIsNonPrime(ByVal a As Object) As Boolean
    Dim d As String, p As String
    d = JStr(a, "RTE_DIRECTION_CD"): p = JStr(a, "RTE_PRIME_DIRECTION_CD")
    MpIsNonPrime = (Len(d) > 0 And Len(p) > 0 And d <> p)
End Function

Public Function MpVariantLabel(ByVal a As Object) As String
    Dim d As String, p As String, note As String, nm As String, dirn As String, md As String, sep As String
    sep = "  " & ChrW$(183) & "  "
    d = JStr(a, "RTE_DIRECTION_CD"): p = JStr(a, "RTE_PRIME_DIRECTION_CD")
    If Len(d) > 0 And Len(p) > 0 And d <> p Then
        note = sep & "non-prime (generation blocked)"
    ElseIf Len(d) > 0 And Len(p) > 0 Then
        note = sep & "prime direction"
    End If
    nm = JStr(a, "RTE_COMMON_NM"): If Len(nm) = 0 Then nm = "(unnamed)"
    dirn = JStr(a, "RTE_SIGNED_DIRECTION_CD"): If Len(dirn) = 0 Then dirn = d
    If Len(dirn) = 0 Then dirn = "(no direction)"
    md = JStr(a, "RTE_TYPE_MODIFIER_NM"): If Len(md) = 0 Then md = "main"
    MpVariantLabel = nm & sep & dirn & sep & md & sep & JStr(a, "RTE_NM") & note
End Function

' Build the plan (no DGN edits). useRange=False -> whole county portion.
Public Function MpPrepare(ByVal county As Object, ByVal route As Object, ByVal useB As Boolean, ByVal b As Double, _
                          ByVal useE As Boolean, ByVal e As Double) As Object
    Dim g As Object, fs As Collection, attrs_ As Object, paths As Variant, roads As Collection, ivs As Collection
    Dim issues As Object, lo As Double, hi As Double, events As Collection, oms As Collection, plan As Object
    Dim srcs As Object, k As Variant, msg As String, dirn As String, prime As String, spans As String, iv As Variant
    If mRouteMeta Is Nothing Then MpInspect
    Set g = CountyGeometry(county)
    Set fs = QueryAll(ROUTES_URL, mRouteMeta, "RTE_NM=" & SqlStr(JStr(route, "RTE_NM")), "", "*", True, True)
    If fs.Count <> 1 Then Fail "Route ID resolves to multiple/no records; selection is ambiguous."
    Set attrs_ = Attrs(fs(1))
    If JStr(attrs_, "RTE_MEASURE_SYSTEM_CD") <> "OSM" Then
        Fail "Route measure system is " & JStr(attrs_, "RTE_MEASURE_SYSTEM_CD") & _
             ", not verified Official State Mileage. Choose an OSM route."
    End If
    dirn = JStr(attrs_, "RTE_DIRECTION_CD"): prime = JStr(attrs_, "RTE_PRIME_DIRECTION_CD")
    If Len(dirn) > 0 And Len(prime) > 0 And dirn <> prime Then
        Fail "Route " & JStr(attrs_, "RTE_NM") & " is " & dirn & "; its official prime direction is " & prime & _
             ". VDOT says non-prime-direction measures are not fully validated." & vbLf & _
             "Select the " & prime & " prime-direction variant for this road. If it is not listed, " & _
             "obtain authoritative validation from VDOT for the selected route." & vbLf & "No DGN edits have been made."
    End If
    UiMessage "Clipping calibrated route to the county boundary..."
    paths = ParsePaths(JObj(fs(1), "geometry"))
    ClippedRoads paths, False, 0, 0, roads, ivs, issues
    If roads.Count = 0 Or ivs.Count = 0 Then
        Fail "No calibrated route portion inside selected county. Obtain " & _
             "VDOT calibrated LRS data; geometric distance is not official mileage."
    End If
    If useB Then lo = b Else lo = ivs(1)(0)
    If useE Then hi = e Else hi = ivs(ivs.Count)(1)
    If lo > hi Or Not WithinIntervals(lo, ivs) Or Not WithinIntervals(hi, ivs) Then
        For Each iv In ivs
            spans = spans & IIf(Len(spans), ", ", "") & MpFmt(iv(0)) & "-" & MpFmt(iv(1))
        Next
        Fail "Beginning/end must lie in available county LRS intervals: " & spans
    End If
    If useB Or useE Then
        Dim ivs2 As Collection, iss2 As Object
        ClippedRoads paths, True, lo, hi, roads, ivs2, iss2
    End If
    UiMessage "Locating original calibrated half-mile events, then filtering to county..."
    LocateEvents paths, lo, hi, events, oms
    For Each k In issues.keys
        oms.Add Omission(Null, CStr(k))
    Next
    If events.Count = 0 And ArrLen(HalfMiles(lo, hi)) > 0 Then
        Fail "No usable authoritative half-mile calibration in selected portion. " & _
             "Generation stopped; obtain valid VDOT LRS calibration."
    End If
    Set srcs = NewDict()
    For Each k In mSourceInfo.keys
        If IsObject(mSourceInfo(k)) Then Set srcs(k) = mSourceInfo(k) Else srcs(k) = mSourceInfo(k)
    Next
    srcs("route_retrieved_utc") = UtcNow()
    srcs("route_currency_date") = JGet(attrs_, "LRM_CURRENCY_DT")
    srcs("county_last_update") = JGet(county, "LASTUPDATE")
    Set plan = NewDict()
    Set plan("county") = county
    Set plan("route") = attrs_
    Set plan("roads") = roads
    Set plan("events") = events
    Set plan("intervals") = ivs
    plan("begin") = lo
    plan("end") = hi
    Set plan("sources") = srcs
    Set plan("omissions") = oms
    plan("county_rings") = JGet(g, "rings")
    Set MpPrepare = plan
End Function

' ---- native output -------------------------------------------------------------------------------
Private Sub Merc(ByVal x As Double, ByVal y As Double, ByRef mx As Double, ByRef my As Double)
    Dim lon As Double, lat As Double, p As Point3d
    lon = x / R_EARTH * 180 / PI
    lat = (2 * Atn(Exp(y / R_EARTH)) - PI / 2) * 180 / PI
    If Not LLToMaster(lon, lat, p) Then
        Fail "Horizontal datum/GCS transformation failed at (" & x & ", " & y & "). " & _
             "Check installed datum grids and coordinate-system compatibility."
    End If
    mx = p.X: my = p.Y
End Sub

Private Sub RoadSeg(ByVal ax As Double, ByVal ay As Double, ByVal bx As Double, ByVal by As Double, _
                    ByVal pax As Double, ByVal pay As Double, ByVal pbx As Double, ByVal pby As Double, _
                    ByVal depth As Long, ByVal out As Collection)
    Dim mx As Double, my As Double, tx As Double, ty As Double, dev As Double
    mx = (ax + bx) / 2: my = (ay + by) / 2
    Merc mx, my, tx, ty
    dev = Dist(tx, ty, (pax + pbx) / 2, (pay + pby) / 2) / MasterPerMetre()
    If dev > REPROJECT_TOLERANCE_METRES Then
        If depth >= 20 Then Fail "Road reprojection could not meet 0.05-metre chord tolerance."
        RoadSeg ax, ay, mx, my, pax, pay, tx, ty, depth + 1, out
        RoadSeg mx, my, bx, by, tx, ty, pbx, pby, depth + 1, out
    Else
        out.Add P3(pbx, pby)
    End If
End Sub

Private Function RoadVertices(ByVal path As Variant) As Point3d()
    Dim out As New Collection, i As Long, x0 As Double, y0 As Double, x1 As Double, y1 As Double, pts() As Point3d
    Merc path(0)(0), path(0)(1), x0, y0
    out.Add P3(x0, y0)
    For i = 0 To ArrLen(path) - 2
        Merc path(i + 1)(0), path(i + 1)(1), x1, y1
        RoadSeg path(i)(0), path(i)(1), path(i + 1)(0), path(i + 1)(1), x0, y0, x1, y1, 0, out
        x0 = x1: y0 = y1
    Next
    ReDim pts(0 To out.Count - 1)
    For i = 1 To out.Count: pts(i - 1) = out(i): Next
    RoadVertices = pts
End Function

Private Function StyleRgb(ByVal st As Object, ByVal key As String) As Long
    StyleRgb = ColorIdx(HexToRgb(st(key & "_color")))
End Function

Public Sub MpValidateStyle(ByVal st As Object)
    Dim k As Variant
    If st("width_feet") <= 0 Or st("offset_feet") < 0 Or st("text_feet") <= 0 Then
        Fail "Symbol/text size must be positive; offset must be nonnegative."
    End If
    If st("text_feet") > st("width_feet") / 3 Then Fail "Text height must be no more than one third of panel width."
    If st("side") <> "Left" And st("side") <> "Right" Then Fail "Placement side must be Left or Right relative to increasing LRS M."
    For Each k In Array("road", "tick", "county")
        If Len(Trim$(st(k & "_level"))) = 0 Or st(k & "_level") <> Trim$(st(k & "_level")) Then
            Fail "Line level names must be nonempty with no outer whitespace."
        End If
        If Not IsHexColor(st(k & "_color")) Then Fail "Line color must be a six-digit hex color, for example #FFFFFF."
        If st(k & "_weight") < 0 Or st(k & "_weight") > 31 Or st(k & "_weight") <> Int(st(k & "_weight")) Then
            Fail "MicroStation line weight must be an integer from 0 to 31."
        End If
    Next
End Sub

' returns Array(cellElement, tickElement, anchorDict)
Private Function Marker(ByVal ev As Variant, ByVal st As Object) As Variant
    Dim ax As Double, ay As Double, sx As Double, sy As Double, dx As Double, dy As Double, ln As Double
    Dim tx As Double, ty As Double, nrm As Double, sgnV As Double, f2u As Double, off As Double, cx As Double, cy As Double
    Dim w As Double, t As Double, v As String, whole As String, dec As String, gap As Double, h As Double
    Dim lft As Double, rgt As Double, bot As Double, top As Double, rad As Double, outline() As Point3d
    Dim i As Long, s As Long, ang As Double, n As Long, kids As New Collection, white As Long, green As Long
    Dim lvM As Object, cell As Object, arr() As Element, vx As Double, vy As Double, frac As Double
    Dim ex As Double, ey As Double, tick As Object, anchor As Object, sz As Double, dvy As Double
    Merc ev(1), ev(2), ax, ay
    dx = ev(3): dy = ev(4): ln = Sqr(dx * dx + dy * dy)
    If ln <= 0 Then Fail "A valid route tangent is required for marker offset placement."
    Merc ev(1) + dx / ln, ev(2) + dy / ln, sx, sy
    tx = sx - ax: ty = sy - ay: nrm = Sqr(tx * tx + ty * ty)
    If nrm <= 0 Then Fail "Transformed route tangent is degenerate."
    If st("side") = "Left" Then sgnV = 1 Else sgnV = -1
    f2u = METRES_PER_FOOT * MasterPerMetre()
    off = st("offset_feet") * f2u
    cx = ax - sgnV * ty / nrm * off: cy = ay + sgnV * tx / nrm * off
    w = st("width_feet") * f2u: t = st("text_feet") * f2u
    v = F1(ev(0))
    whole = Split(v, ".")(0): dec = Split(v, ".")(1)
    gap = t * 0.25
    h = (Len(whole) + 2.8) * t + (Len(whole) - 1) * gap
    lft = cx - w / 2: rgt = cx + w / 2: bot = cy - h / 2: top = cy + h / 2
    rad = DMin(w * 0.12, t * 0.5)
    ReDim outline(0 To 52)
    For s = 0 To 3
        Select Case s
            Case 0: sx = rgt - rad: sy = top - rad
            Case 1: sx = lft + rad: sy = top - rad
            Case 2: sx = lft + rad: sy = bot + rad
            Case 3: sx = rgt - rad: sy = bot + rad
        End Select
        For i = 0 To 12
            ang = (s * 90 + i * 90 / 12) * PI / 180
            outline(n) = P3(sx + rad * Cos(ang), sy + rad * Sin(ang)): n = n + 1
        Next
    Next
    outline(52) = outline(0)
    white = ColorIdx(RGB(255, 255, 255)): green = ColorIdx(RGB(0, 100, 55))
    Set lvM = GetLevel(MARKER_LEVEL)
    kids.Add MkShape(outline, white, 2, lvM, green)
    kids.Add MkText("MILE", cx, top - t * 0.65, t * 0.55, white, lvM, False, False, 0, 0.8)
    For i = 1 To Len(whole)
        kids.Add MkText(Mid$(whole, i, 1), cx, top - t * 1.55 - (i - 1) * (t + gap), t, white, lvM, False, False, 0, 0.8)
    Next
    dvy = bot + t * 1.25
    kids.Add MkLine2(lft + rad, dvy, rgt - rad, dvy, white, 1, lvM)
    kids.Add MkText("." & dec, cx, bot + t * 0.65, t * 0.8, white, lvM, False, False, 0, 0.8)
    ReDim arr(0 To kids.Count - 1)
    For i = 1 To kids.Count: Set arr(i - 1) = kids(i): Next
    Set cell = CreateCellElement1("VDOT_LRS_" & v, arr, P3(cx, cy), False)
    On Error Resume Next
    cell.Description = "LRS reference annotation " & v & "; not an existing roadside sign"
    On Error GoTo 0
    ' The anchor/tick is a separate element and never moves with the displayed cell.
    vx = cx - ax: vy = cy - ay
    If vx <> 0 Or vy <> 0 Then
        frac = 1
        If vx <> 0 Then frac = DMin(frac, w / 2 / Abs(vx))
        If vy <> 0 Then frac = DMin(frac, h / 2 / Abs(vy))
        ex = cx - vx * frac: ey = cy - vy * frac
    Else
        ex = ax: ey = ay
    End If
    If ex <> ax Or ey <> ay Then
        Set tick = MkLine2(ax, ay, ex, ey, StyleRgb(st, "tick"), st("tick_weight"), GetLevel(st("tick_level")))
    Else
        sz = t * 0.2
        Set tick = MkLine2(ax - sz, ay, ax + sz, ay, StyleRgb(st, "tick"), st("tick_weight"), GetLevel(st("tick_level")))
    End If
    Set anchor = NewDict()
    anchor("source_xy") = Array(ev(1), ev(2))
    anchor("model_uor") = Array(ax, ay)
    anchor("display_centre_uor") = Array(cx, cy)
    Marker = Array(cell, tick, anchor, h)
End Function

Private Function CoordLabel(ByVal ev As Variant, ByVal st As Object, ByVal anchor As Object) As Variant
    Dim g As Object, desc As String, lon As Double, lat As Double, e As Double, n As Double, lines(0 To 4) As String
    Dim sz As Double, cx As Double, cy As Double, x As Double, mx As Long, i As Long, arr() As Element, cell As Object
    Dim white As Long, lv As Object, md As Object
    Set g = Gcs()
    desc = g.Description
    If Not (InStr(desc, "Virginia State Plane") > 0 And InStr(desc, "US Foot") > 0) Then
        Fail "Coordinate labels require a Virginia State Plane GCS in US survey feet. " & _
             "Assign the correct State Plane zone to the active model, or uncheck " & _
             "the coordinate-label option. No coordinate system is assumed."
    End If
    lon = ev(1) / R_EARTH * 180 / PI
    lat = (2 * Atn(Exp(ev(2) / R_EARTH)) - PI / 2) * 180 / PI
    Merc ev(1), ev(2), e, n
    lines(0) = "WGS84 (decimal degrees)"
    lines(1) = "Lat: " & Replace(Format$(lat, "0.000"), ",", ".") & "   Lon: " & Replace(Format$(lon, "0.000"), ",", ".")
    lines(2) = "State Plane: " & g.Name & " / " & g.DatumName & " (ftUS)"
    lines(3) = "E: " & Replace(Format$(e, "0.000"), ",", ".")
    lines(4) = "N: " & Replace(Format$(n, "0.000"), ",", ".")
    For i = 0 To 4
        If Len(lines(i)) > mx Then mx = Len(lines(i))
    Next
    sz = st("text_feet") * METRES_PER_FOOT * MasterPerMetre() * 0.4
    cx = anchor("display_centre_uor")(0): cy = anchor("display_centre_uor")(1)
    x = cx + st("width_feet") * METRES_PER_FOOT * MasterPerMetre() / 2 + sz * (1 + mx * 0.65 / 2)
    white = ColorIdx(RGB(255, 255, 255))
    Set lv = GetLevel(COORD_LEVEL)
    ReDim arr(0 To 4)
    For i = 0 To 4
        Set arr(i) = MkText(lines(i), x, cy + (2 - i) * sz * 1.4, sz, white, lv, False, False, 0, 0.8)
    Next
    Set cell = CreateCellElement1("VDOT_COORD_" & F1(ev(0)), arr, P3(x, cy), False)
    On Error Resume Next
    cell.Description = "Coordinates of LRS anchor " & F1(ev(0)) & "; not offset sign position"
    On Error GoTo 0
    Set md = NewDict()
    Dim k As Variant
    For Each k In anchor.keys: md(k) = anchor(k): Next
    md("longitude_wgs84") = lon: md("latitude_wgs84") = lat
    md("state_plane_easting") = e: md("state_plane_northing") = n
    md("state_plane_gcs") = g.Name: md("state_plane_datum") = g.DatumName
    md("state_plane_units") = "US survey feet"
    CoordLabel = Array(cell, md)
End Function

' IDs (Collection of ID64) of elements this tool generated earlier for the county/route
Public Function MpExisting(ByVal countyId As String, ByVal routeId As String) As Collection
    Dim out As New Collection, lib As Object, it As Object, sc As ElementScanCriteria, en As ElementEnumerator
    Dim el As Element, h As Object
    Set MpExisting = out
    On Error Resume Next
    Set lib = ActiveDesignFile.ItemTypeLibraries.FindByName(MP_LIBRARY)
    If lib Is Nothing Then Exit Function
    Set it = lib.GetItemTypeByName(MP_ITEM)
    If it Is Nothing Then Exit Function
    On Error GoTo 0
    Set sc = New ElementScanCriteria
    sc.ExcludeNonGraphical
    Set en = ActiveModelReference.Scan(sc)
    Do While en.MoveNext
        Set el = en.Current
        Set h = Nothing
        On Error Resume Next
        Set h = it.FindItem(el)
        If Not h Is Nothing Then
            If CStr(h.GetPropertyValue("ToolId")) = TOOL_ID And CStr(h.GetPropertyValue("CountyId")) = countyId _
               And CStr(h.GetPropertyValue("RouteId")) = routeId Then out.Add el.ID64
        End If
        On Error GoTo 0
    Loop
End Function

Private Function IdSet(ByVal c As Collection) As String
    Dim keys() As Variant, idx() As Long, i As Long, s As String
    If c.Count = 0 Then Exit Function
    ReDim keys(0 To c.Count - 1)
    For i = 1 To c.Count: keys(i - 1) = Array(CStr(c(i))): Next
    idx = SortIndex(keys)
    For i = 0 To UBound(idx): s = s & "|" & keys(idx(i))(0): Next
    IdSet = s
End Function

' Prepare native elements, confirm replacement, add + tag, delete previous, verify. Returns report Dictionary.
Public Function MpGenerate(ByVal plan As Object, ByVal st As Object) As Object
    Dim els As New Collection, rings As Variant, r As Long, road As Variant, i As Long, ev As Variant, mk As Variant
    Dim pts() As Point3d, v As String, cl As Variant, prev As Collection, ans As VbMsgBoxResult
    Dim added As New Collection, item As Object, e As Variant, el As Element, county As Object, route As Object
    Dim src As Object, k As Variant, runId As String, cur As Collection, nCounty As Long, nCoord As Long
    Dim rep As Object, skipped As Object, o As Variant, actual As Collection, roads As Collection, events As Collection
    If Not HasGcs() Then Fail "Active model has no valid geographic coordinate system. " & _
                             "Assign a verified GCS in MicroStation, then reopen the Mileposts tab."
    If ActiveModelReference.IsReadOnly Then Fail "Active DGN/model is read-only."
    MpValidateStyle st
    Set county = plan("county"): Set route = plan("route")
    Set roads = plan("roads"): Set events = plan("events")
    If st("draw_county") Then
        rings = plan("county_rings")
        If ArrLen(rings) = 0 Then Fail "Authoritative county boundary geometry is missing; generation stopped."
        For r = 0 To ArrLen(rings) - 1
            CheckCancel
            UiMessage "Preparing native county boundary " & (r + 1) & "/" & ArrLen(rings) & "..."
            Dim rv() As Variant, j As Long
            ReDim rv(0 To ArrLen(rings(r)) - 1)
            For j = 0 To UBound(rv): rv(j) = Array(CDbl(rings(r)(j)(0)), CDbl(rings(r)(j)(1)), Null): Next
            pts = RoadVertices(rv)
            AddPrepared els, pts, StyleRgb(st, "county"), st("county_weight"), st("county_level"), "CountyBoundary", "", rings(r), Nothing
        Next
    End If
    For i = 1 To roads.Count
        CheckCancel
        UiMessage "Preparing native road " & i & "/" & roads.Count & "..."
        pts = RoadVertices(roads(i))
        AddPrepared els, pts, StyleRgb(st, "road"), st("road_weight"), st("road_level"), "Road", "", roads(i), Nothing
    Next
    For i = 1 To events.Count
        CheckCancel
        UiMessage "Preparing native annotation " & i & "/" & events.Count & "..."
        ev = events(i)
        mk = Marker(ev, st)
        v = F1(ev(0))
        els.Add Array(mk(0), MARKER_LEVEL, "Marker", v, Array(), mk(2))
        els.Add Array(mk(1), st("tick_level"), "Tick", v, Array(), mk(2))
        If st("label_coordinates") Then
            cl = CoordLabel(ev, st, mk(2))
            els.Add Array(cl(0), COORD_LEVEL, "Coordinates", v, Array(), cl(1))
        End If
    Next
    UiMessage "Inspecting previous tool-owned output..."
    Set prev = MpExisting(JStr(county, "GEOID"), JStr(route, "RTE_NM"))
    If prev.Count > 0 Then
        ans = MsgBox("Replace " & prev.Count & " elements this tool generated earlier for " & JStr(county, "NAMELSAD") & _
                     " / " & JStr(route, "RTE_NM") & "?" & vbLf & vbLf & _
                     "Other counties, routes and unrelated DGN content are not touched.", _
                     vbYesNo + vbQuestion, "Replace previous mileposts?")
        If ans <> vbYes Then Err.Raise vbObjectError + 700, "Cancel", "Replacement declined - previous mileposts kept, no DGN edits."
    End If
    CheckCancel
    Set cur = MpExisting(JStr(county, "GEOID"), JStr(route, "RTE_NM"))
    If IdSet(cur) <> IdSet(prev) Then Fail "Tool-owned output changed while preparing; regenerate for a fresh confirmation."
    Set src = NewDict()
    For Each k In plan("sources").keys
        If IsObject(plan("sources")(k)) Then Set src(k) = plan("sources")(k) Else src(k) = plan("sources")(k)
    Next
    src("dgn_gcs") = GcsName()
    On Error Resume Next
    src("dgn_datum") = Gcs().DatumName
    On Error GoTo 0
    src("dgn_master_per_metre") = MasterPerMetre()
    src("road_reprojection_chord_tolerance_metres") = REPROJECT_TOLERANCE_METRES
    runId = src("route_retrieved_utc")
    On Error GoTo rollback
    UiMessage "Creating/checking tool Item Type Library"
    GetItemType MP_ITEM, MP_LIBRARY, MP_PROPERTIES
    For Each e In els
        UiMessage "Adding " & e(2) & " " & e(3) & " and ownership metadata"
        Set el = e(0)
        SetLevelDeep el, GetLevel(CStr(e(1)))
        ActiveModelReference.AddElement el
        added.Add el.ID64
        Set item = MkItem(MP_ITEM, "ToolId", TOOL_ID, "CountyId", JStr(county, "GEOID"), _
                          "CountyName", JStr(county, "NAMELSAD"), "RouteId", JStr(route, "RTE_NM"), _
                          "Measure", e(3), "Kind", e(2), "RunId", runId, "SourceJSON", JsonStr(src), _
                          "SourceVerticesJSON", JsonStr(e(4)), "AnchorJSON", JsonStr(e(5)))
        TagEl el, item, MP_LIBRARY, MP_PROPERTIES
        If e(2) = "CountyBoundary" Then nCounty = nCounty + 1
        If e(2) = "Coordinates" Then nCoord = nCoord + 1
    Next
    ' Old output stays intact until every new element and ownership record exists.
    DeleteIds cur
    Set actual = MpExisting(JStr(county, "GEOID"), JStr(route, "RTE_NM"))
    If IdSet(actual) <> IdSet(added) Then Fail "Post-generation ownership verification failed; refusing duplicate output."
    On Error GoTo 0
    Set rep = NewDict()
    rep("road_elements") = roads.Count
    rep("county_boundary_elements") = nCounty
    rep("coordinate_labels") = nCoord
    rep("markers") = events.Count
    rep("tick_elements") = events.Count
    rep("replaced_elements") = cur.Count
    rep("omissions") = ColToArr(plan("omissions"))
    Set skipped = NewDict()
    For Each o In plan("omissions")
        If Not IsNull(o("measure")) And InStr(o("reason"), "retained separately") = 0 Then skipped(CStr(o("measure"))) = True
    Next
    rep("skipped_measure_count") = skipped.Count
    Set rep("element_ids") = added
    Set MpGenerate = rep
    Exit Function
rollback:
    Dim msg As String
    msg = Err.Description
    On Error Resume Next
    DeleteIds added
    On Error GoTo 0
    Fail "Generation failed and new elements were removed: " & msg & _
         ". New tool levels/Item Type definitions may remain."
End Function

Private Sub AddPrepared(ByVal els As Collection, ByRef pts() As Point3d, ByVal color As Long, ByVal weight As Long, _
                        ByVal lvName As String, ByVal kind As String, ByVal measure As String, ByVal verts As Variant, _
                        ByVal anchor As Object)
    Dim n As Long, s As Long, chunk() As Point3d, a As Object
    Set a = NewDict()
    n = UBound(pts) + 1
    If n <= MAX_LINESTRING_PTS Then
        els.Add Array(MkLine(pts, color, weight, GetLevel(lvName)), lvName, kind, measure, verts, a)
    Else
        For s = 0 To n - 2 Step MAX_LINESTRING_PTS - 1
            chunk = Slice(pts, s, MAX_LINESTRING_PTS)
            If UBound(chunk) >= 1 Then els.Add Array(MkLine(chunk, color, weight, GetLevel(lvName)), lvName, kind, measure, verts, a)
        Next
    End If
End Sub

Private Sub SetLevelDeep(ByVal el As Object, ByVal lv As Object)
    On Error Resume Next
    el.Level = lv
    If Err.Number <> 0 Then Err.Clear: Set el.Level = lv
End Sub
