Attribute VB_Name = "modPlot"
' Speed-limit, functional-class and traffic-volume plotters (ports of the Python classes).
Option Explicit

Public gCreated As Collection        ' element IDs of the last plot (for Undo)
Private sW As Double, sH As Double
Private sBoxes As Collection, sPlaced As Collection
Private sLvStart As Object, sLvEnd As Object
Private sOpt As Object
Private vBox(0 To 3) As Double, vHasBox As Boolean
Private vPaths As Collection

' ---- item builders ---------------------------------------------------------------------
Public Function SpeedItem(ByVal a As Object, ByVal feature As String) As Object
    Set SpeedItem = MkItem("VDOT_SpeedLimit", "Feature", feature, "Route", JGet(a, "ROUTE_COMMON_NAME"), _
        "Direction", JGet(a, "LOC_COMP_DIRECTIONALITY_NAME"), "CarSpeedLimit_MPH", JGet(a, "CAR_SPEED_LIMIT"), _
        "TruckSpeedLimit_MPH", JGet(a, "TRUCK_SPEED_LIMIT"), "RouteType", JGet(a, "RTE_TYPE_NM"), _
        "SpeedZoneType", JGet(a, "SPEEDZONE_TYPE_DSC"), "Authority", JGet(a, "AUTHORITY_DSC"), _
        "FromLocation", JGet(a, "START_LABEL"), "ToLocation", JGet(a, "END_LABEL"), _
        "Jurisdiction", JGet(a, "FROM_JURISDICTION"), "District", JGet(a, "FROM_DISTRICT"), _
        "SourceObjectId", JGet(a, "OBJECTID"), "Source", SERVICE_URL)
End Function

Public Function FcItem(ByVal a As Object, ByVal cid As Long, ByVal feature As String) As Object
    Dim desc As String
    desc = JStr(a, "FUNCT_CLASS_DESC")
    If Len(desc) = 0 Then desc = JStr(a, "TMPD_FUNCTIONAL_CLASS_DSC")
    Set FcItem = MkItem("VDOT_FunctionalClass", "Feature", feature, "Route", FcRouteLabel(a), _
        "RouteId", JGet(a, "RTE_NM"), "FunctionalClassId", cid, "FunctionalClass", FcName(cid), _
        "SourceDescription", desc, "JurisdictionNo", JGet(a, "JURIS_NO"), "SourceObjectId", JGet(a, "OBJECTID"), _
        "Source", FC_URL)
End Function

Public Function VolItem(ByVal f As Object, ByVal feature As String, ByVal year As String) As Object
    Dim a As Object, adt As Double, dt As Variant, has As Boolean, tp As Double, adtV As Variant
    Set a = Attrs(f)
    adt = JNum(a, "ADT")
    dt = JGet(a, "DATA_DATE")
    If IsNumeric(dt) And Not IsEmpty(dt) And Not IsNull(dt) Then
        dt = Format$(DateAdd("s", CDbl(dt) / 1000#, #1/1/1970#), "yyyy-mm-dd")
    End If
    tp = VolTruckPct(a, has)
    If adt > 0 Then adtV = adt Else adtV = Null
    Set VolItem = MkItem("VDOT_TrafficVolume", "Feature", feature, "Route", VolRoute(a), _
        "Direction", JGet(a, "LOC_COMP_DIRECTIONALITY_NAME"), "ADT", adtV, "AAWDT", JGet(a, "AAWDT"), _
        "ADTQuality", JGet(a, "ADT_QUALITY"), "VolumeClass", VolLabel(VolClass(adt)), _
        "TruckPercent", IIf(has, tp, Null), "FromMP", JGet(a, "ROUTE_FROM_MEASURE"), "ToMP", JGet(a, "ROUTE_TO_MEASURE"), _
        "Miles", RoundTo(VolMiles(f), 3), "FromLocation", JGet(a, "START_LABEL"), "ToLocation", JGet(a, "END_LABEL"), _
        "Jurisdiction", JGet(a, "FROM_JURISDICTION"), "DataYear", year, "DataDate", dt, _
        "SourceObjectId", JGet(a, "OBJECTID"), "Source", VolUrl(year))
End Function

Private Function OptN(ByVal o As Object, ByVal k As String, Optional ByVal dflt As Double = 0) As Double
    If o.Exists(k) Then OptN = CDbl(o(k)) Else OptN = dflt
End Function

Private Function OptB(ByVal o As Object, ByVal k As String) As Boolean
    If o.Exists(k) Then OptB = CBool(o(k))
End Function

Private Function OptS(ByVal o As Object, ByVal k As String, ByVal dflt As String) As String
    If o.Exists(k) Then OptS = Trim$(CStr(o(k)))
    If Len(OptS) = 0 Then OptS = dflt
End Function

Private Function Clamp(ByVal v As Long, ByVal lo As Long, ByVal hi As Long) As Long
    If v < lo Then v = lo
    If v > hi Then v = hi
    Clamp = v
End Function

' =========================================================================================
' Speed limits
' =========================================================================================

Private Sub SlotPos(ByVal px As Double, ByVal py As Double, ByVal isEnd As Boolean, ByRef cx As Double, ByRef cy As Double)
    Dim gap As Double, pref As Double, cols As Variant, row As Long, k As Variant, b As Variant, hit As Boolean
    Dim box As Variant
    gap = sW * 0.15
    pref = IIf(isEnd, -1#, 1#)
    If OptB(sOpt, "stagger") Then
        cols = Array(0.6 * pref, -0.6 * pref, 1.8 * pref, -1.8 * pref, 3# * pref, -3# * pref)
    Else
        cols = Array(0#, 1.2, -1.2, 2.4, -2.4)
    End If
    For row = 0 To 4
        cy = py + sW * 0.6 + sH / 2# + row * (sH + gap)
        For Each k In cols
            cx = px + k * sW
            box = Array(cx - sW / 2 - gap / 2, cy - sH / 2 - gap / 2, cx + sW / 2 + gap / 2, cy + sH / 2 + gap / 2)
            hit = False
            For Each b In sBoxes
                If box(0) < b(2) And box(2) > b(0) And box(1) < b(3) And box(3) > b(1) Then hit = True: Exit For
            Next
            If Not hit Then sBoxes.Add box: Exit Sub
        Next
    Next
    sBoxes.Add box
End Sub

Private Sub Sign(ByVal px As Double, ByVal py As Double, ByVal speed As Long, ByVal isEnd As Boolean, ByVal a As Object)
    Dim p As Variant, cx As Double, cy As Double, lv As Object, kids As Collection, B As Long, Wh As Long
    For Each p In sPlaced
        If p(0) = isEnd And p(1) = speed And Hypot(p(2) - px, p(3) - py) < sW * 1.5 Then Exit Sub
    Next
    sPlaced.Add Array(isEnd, speed, px, py)
    B = ColorIdx(RGB(0, 0, 0)): Wh = ColorIdx(RGB(255, 255, 255))
    If isEnd Then Set lv = sLvEnd Else Set lv = sLvStart
    SlotPos px, py, isEnd, cx, cy
    Set kids = New Collection
    kids.Add MkLine2(px, py, cx, cy - sH / 2#, Wh, 3, lv)
    kids.Add MkShape(CirclePts(px, py, sW * 0.07), B, 1, lv, Wh)
    kids.Add MkShape(RoundedRect(cx, cy, sW, sH, sW * 0.06), B, 1, lv, Wh)
    kids.Add MkShape(RoundedRect(cx, cy, sW * 0.92, sH * 0.935, sW * 0.04), B, 3, lv)
    If isEnd Then
        kids.Add MkShape(RoundedRect(cx, cy + sH * 0.32, sW * 0.8, sH * 0.2, sW * 0.02), B, 0, lv, B)
        kids.Add MkText("END", cx, cy + sH * 0.32, sH * 0.13, Wh, lv)
        kids.Add MkText("SPEED LIMIT", cx, cy + sH * 0.12, sH * 0.09, B, lv)
        kids.Add MkText(CStr(speed), cx, cy - sH * 0.18, sH * 0.32, B, lv)
    Else
        kids.Add MkText("SPEED", cx, cy + sH * 0.3, sH * 0.14, B, lv)
        kids.Add MkText("LIMIT", cx, cy + sH * 0.1, sH * 0.14, B, lv)
        kids.Add MkText(CStr(speed), cx, cy - sH * 0.2, sH * 0.34, B, lv)
    End If
    gCreated.Add AddCell(IIf(isEnd, "VDOT_SPD_END", "VDOT_SPD_START"), kids, px, py, _
                         SpeedItem(a, IIf(isEnd, "END sign", "START sign")))
End Sub

' Point dist along a polyline from its first vertex (capped at 40% of its length)
Private Sub Inward(ByRef pts() As Point3d, ByVal dist As Double, ByRef x As Double, ByRef y As Double)
    Dim i As Long, total As Double, L As Double, t As Double
    For i = LBound(pts) To UBound(pts) - 1
        total = total + Hypot(pts(i + 1).X - pts(i).X, pts(i + 1).Y - pts(i).Y)
    Next
    dist = DMin(dist, total * 0.4)
    For i = LBound(pts) To UBound(pts) - 1
        L = Hypot(pts(i + 1).X - pts(i).X, pts(i + 1).Y - pts(i).Y)
        If L >= dist And L > 0 Then
            t = dist / L
            x = pts(i).X + (pts(i + 1).X - pts(i).X) * t
            y = pts(i).Y + (pts(i + 1).Y - pts(i).Y) * t
            Exit Sub
        End If
        dist = dist - L
    Next
    x = pts(LBound(pts)).X: y = pts(LBound(pts)).Y
End Sub

Private Function Reversed(ByRef pts() As Point3d) As Point3d()
    Dim out() As Point3d, i As Long, n As Long
    n = UBound(pts) - LBound(pts)
    ReDim out(0 To n)
    For i = 0 To n
        out(i) = pts(UBound(pts) - i)
    Next
    Reversed = out
End Function

Private Function RKey(ByVal a As Object) As String
    RKey = JStr(a, "ROUTE_COMMON_NAME") & "|" & JStr(a, "LOC_COMP_DIRECTIONALITY_NAME")
End Function

Private Function NodeKey(ByVal rk As String, ByVal kx As Long, ByVal ky As Long) As String
    NodeKey = rk & "|" & kx & "|" & ky
End Function

Public Function PlotSpeed(ByVal feats As Variant, ByVal o As Object) As Long
    Dim prefix As String, lvZone As Object, lvLabel As Object, n As Long, i As Long
    Dim A() As Object, P() As Variant, cnt As Long, ps As Variant
    Set sOpt = o
    sW = OptN(o, "sign_width", 120)
    sH = sW * SIGN_ASPECT
    prefix = OptS(o, "level_prefix", "VDOT_SPEED")
    Set lvZone = GetLevel(prefix & "_ZONES")
    Set sLvStart = GetLevel(prefix & "_SIGN_START")
    Set sLvEnd = GetLevel(prefix & "_SIGN_END")
    Set lvLabel = GetLevel(prefix & "_LABELS")
    Set sBoxes = New Collection
    Set sPlaced = New Collection

    n = ArrLen(feats)
    If n = 0 Then Exit Function
    ReDim A(0 To n - 1): ReDim P(0 To n - 1)
    For i = 0 To n - 1
        ps = ProjectPaths(feats(i))
        If ArrLen(ps) > 0 Then
            Set A(cnt) = Attrs(feats(i))
            P(cnt) = ps
            cnt = cnt + 1
        End If
        If i Mod 50 = 0 Then UiProgress i, n * 2: CheckCancel
    Next
    If cnt = 0 Then Exit Function

    ' zone end-point index (same route + direction only)
    Dim snap As Double, nodes As Object, ends(0 To 1) As Point3d, e As Long, k As String, pth() As Point3d
    snap = 30#
    Set nodes = NewDict()
    For i = 0 To cnt - 1
        pth = P(i)(0): ends(0) = pth(LBound(pth))
        pth = P(i)(UBound(P(i))): ends(1) = pth(UBound(pth))
        For e = 0 To 1
            k = NodeKey(RKey(A(i)), CLng(ends(e).X / snap), CLng(ends(e).Y / snap))
            If Not nodes.Exists(k) Then nodes.Add k, New Collection
            nodes(k).Add Array(i, CLng(JNum(A(i), "CAR_SPEED_LIMIT")))
        Next
    Next

    Dim speed As Long, lineCol As Long, j As Long, mid_ As Point3d, longest As Long, lbl As String
    For i = 0 To cnt - 1
        speed = CLng(JNum(A(i), "CAR_SPEED_LIMIT"))
        If OptB(o, "color_by_speed") Then lineCol = ColorIdx(SpeedRgb(speed)) Else lineCol = ColorIdx(RGB(255, 255, 255))
        If OptB(o, "draw_lines") Then
            For j = 0 To UBound(P(i))
                pth = P(i)(j)
                AddPolyline pth, lineCol, CLng(OptN(o, "line_weight", 4)), lvZone, 0, SpeedItem(A(i), "Speed zone"), gCreated
            Next
        End If
        If OptB(o, "labels") Then
            longest = 0
            For j = 1 To UBound(P(i))
                If PtCount(P(i)(j)) > PtCount(P(i)(longest)) Then longest = j
            Next
            pth = P(i)(longest)
            mid_ = pth((UBound(pth) + 1) \ 2)
            lbl = JStr(A(i), "ROUTE_COMMON_NAME") & " - " & speed & " MPH"
            gCreated.Add AddEl(MkText(lbl, mid_.X, mid_.Y + sH * 0.25, sH * 0.12, lineCol, lvLabel, False), _
                               SpeedItem(A(i), "Label"))
        End If
        If i Mod 10 = 0 Or i = cnt - 1 Then UiProgress cnt + i + 1, cnt * 2: CheckCancel
    Next

    ' signs: START just inside each side of a limit change; END where a zone ends with nothing after it
    Dim inset As Double, isLast As Long, nb As Collection, x As Double, y As Double, sameSpeed As Boolean
    Dim dx As Long, dy As Long, kx As Long, ky As Long, rk As String, it As Variant
    inset = sW * 0.35
    For i = 0 To cnt - 1
        speed = CLng(JNum(A(i), "CAR_SPEED_LIMIT"))
        rk = RKey(A(i))
        For isLast = 0 To 1
            If isLast = 0 Then
                pth = P(i)(0)
            Else
                pth = P(i)(UBound(P(i)))
                pth = Reversed(pth)
            End If
            Set nb = New Collection
            sameSpeed = False
            kx = CLng(pth(0).X / snap): ky = CLng(pth(0).Y / snap)
            For dx = -1 To 1
                For dy = -1 To 1
                    k = NodeKey(rk, kx + dx, ky + dy)
                    If nodes.Exists(k) Then
                        For Each it In nodes(k)
                            If it(0) <> i Then
                                nb.Add it(1)
                                If it(1) = speed Then sameSpeed = True
                            End If
                        Next
                    End If
                Next
            Next
            If Not sameSpeed Then
                Inward pth, inset, x, y
                If nb.Count > 0 Then
                    If OptB(o, "start_signs") Then Sign x, y, speed, False, A(i)
                    If isLast = 1 And OptB(o, "end_signs") And Not OptB(o, "skip_end_at_start") Then Sign x, y, speed, True, A(i)
                ElseIf isLast = 1 Then
                    If OptB(o, "end_signs") Then Sign x, y, speed, True, A(i)
                ElseIf OptB(o, "start_signs") Then
                    Sign x, y, speed, False, A(i)
                End If
            End If
        Next
    Next
    PlotSpeed = cnt
End Function

' =========================================================================================
' Label placement along a path
' =========================================================================================
' (x, y, angle) for text just above the middle of the longest path; False if it doesn't fit or
' the same text was already placed within spacing * h.
Public Function AlongLabelPos(ByVal paths As Variant, ByVal txt As String, ByVal h As Double, ByVal placed As Object, _
                              ByVal spacing As Double, ByRef x As Double, ByRef y As Double, ByRef ang As Double) As Boolean
    Dim j As Long, i As Long, L As Double, bestLen As Double, best As Long, pts() As Point3d, half As Double
    Dim sl As Double, t As Double, q As Variant
    best = -1
    For j = 0 To ArrLen(paths) - 1
        pts = paths(j)
        L = 0
        For i = 0 To UBound(pts) - 1
            L = L + Hypot(pts(i + 1).X - pts(i).X, pts(i + 1).Y - pts(i).Y)
        Next
        If L > bestLen Then bestLen = L: best = j
    Next
    If best < 0 Then Exit Function
    If bestLen < Len(txt) * h * 0.6 Then Exit Function
    pts = paths(best)
    half = bestLen / 2#
    i = 0
    Do
        sl = Hypot(pts(i + 1).X - pts(i).X, pts(i + 1).Y - pts(i).Y)
        If i >= UBound(pts) - 1 Or half <= sl Then Exit Do
        half = half - sl
        i = i + 1
    Loop
    If sl > 0 Then t = half / sl Else t = 0
    x = pts(i).X + (pts(i + 1).X - pts(i).X) * t
    y = pts(i).Y + (pts(i + 1).Y - pts(i).Y) * t
    If placed.Exists(txt) Then
        For Each q In placed(txt)
            If Hypot(q(0) - x, q(1) - y) < h * spacing Then Exit Function
        Next
    Else
        placed.Add txt, New Collection
    End If
    placed(txt).Add Array(x, y)
    ang = Atan2(pts(i + 1).Y - pts(i).Y, pts(i + 1).X - pts(i).X)
    If ang > PI / 2 Then
        ang = ang - PI
    ElseIf ang <= -PI / 2 Then
        ang = ang + PI
    End If
    x = x - Sin(ang) * h * 1.1
    y = y + Cos(ang) * h * 1.1
    AlongLabelPos = True
End Function

' =========================================================================================
' Functional classification
' =========================================================================================
Private Function SafeName(ByVal s As String) As String
    Dim i As Long, c As String, out As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c Like "[A-Za-z0-9]" Then
            out = out & c
        ElseIf Right$(out, 1) <> "_" Then
            out = out & "_"
        End If
    Next
    Do While Left$(out, 1) = "_": out = Mid$(out, 2): Loop
    Do While Right$(out, 1) = "_": out = Left$(out, Len(out) - 1): Loop
    SafeName = out
End Function

Public Function PlotFc(ByVal feats As Variant, ByVal o As Object) As Long
    Dim prefix As String, n As Long, i As Long, k As Long, keys() As Variant, idx() As Long, a As Object, cid As Long
    Dim w As Long, col As Long, lv As Object, ps As Variant, j As Long, pth() As Point3d, used As Object
    Dim placed As Object, h As Double, lvLabel As Object, drawn As Long, route As String, txt As String
    Dim x As Double, y As Double, ang As Double, item As Object, base As Long
    prefix = OptS(o, "level_prefix", "VDOT_FC")
    h = OptN(o, "text_size", 0)
    Set used = NewDict()
    Set placed = NewDict()
    vHasBox = False
    Set vPaths = New Collection
    n = ArrLen(feats)
    If n = 0 Then Exit Function
    ReDim keys(0 To n - 1)
    For i = 0 To n - 1
        base = FcClassId(Attrs(feats(i))) Mod 10
        If base = 0 Then base = 9
        keys(i) = Array(-base)
    Next
    idx = SortIndex(keys)
    For k = 0 To n - 1
        i = idx(k)
        Set a = Attrs(feats(i))
        cid = FcClassId(a)
        If OptB(o, "weight_by_class") Then w = FcWeight(cid) + CLng(OptN(o, "weight_offset")) Else w = CLng(OptN(o, "line_weight", 3))
        col = ColorIdx(FcRgb(cid))
        Set lv = GetLevel(prefix & "_" & Format$(cid, "00") & "_" & SafeName(FcName(cid)))
        Set item = FcItem(a, cid, "Line")
        ps = ProjectPaths(feats(i))
        For j = 0 To ArrLen(ps) - 1
            pth = ps(j)
            Grow pth
            vPaths.Add ps(j)
            AddPolyline pth, col, Clamp(w, 0, 31), lv, IIf(OptB(o, "dash_ramps"), FcStyle(cid), 0), item, gCreated
        Next
        If ArrLen(ps) > 0 Then
            drawn = drawn + 1
            used(cid) = used(cid) + 1
            If OptB(o, "labels") And h > 0 Then
                route = FcRouteLabel(a)
                If Len(route) Then txt = route & "  " & FcName(cid) Else txt = FcName(cid)
                If AlongLabelPos(ps, txt, h, placed, 60, x, y, ang) Then
                    If lvLabel Is Nothing Then Set lvLabel = GetLevel(prefix & "_LABELS")
                    gCreated.Add AddEl(MkText(txt, x, y, h, col, lvLabel, False, False, ang), FcItem(a, cid, "Label"))
                End If
            End If
        End If
        If k Mod 25 = 0 Or k = n - 1 Then UiProgress k + 1, n: CheckCancel
    Next
    If OptB(o, "legend") And used.Count > 0 Then FcLegend used, prefix, OptB(o, "dash_ramps"), h
    PlotFc = drawn
End Function

' Legend cell in the open space nearest the plotted roads (sized from the text size).
Private Sub FcLegend(ByVal used As Object, ByVal prefix As String, ByVal dash As Boolean, ByVal th As Double)
    Dim x0 As Double, y0 As Double, u As Double, row As Double
    Dim bw As Double, bh As Double, lv As Object, white As Long, black As Long, kids As Collection
    Dim cids As Variant, r As Long, cid As Long, y As Double, names As String, i As Long, ks() As Variant, idx() As Long
    If Not vHasBox Then Exit Sub
    If th <= 0 Then th = DMax(vBox(2) - vBox(0), vBox(3) - vBox(1)) / 250#
    cids = used.Keys
    ReDim ks(0 To UBound(cids))
    For i = 0 To UBound(cids): ks(i) = Array(CDbl(cids(i))): Next
    idx = SortIndex(ks)
    u = th / 0.55
    row = u * 1.6
    bw = u * 17: bh = row * (used.Count + 1.6)
    Set lv = GetLevel(prefix & "_LEGEND")
    white = ColorIdx(RGB(255, 255, 255)): black = ColorIdx(RGB(0, 0, 0))
    PlaceBlock bw, bh, th, x0, y0
    Set kids = New Collection
    kids.Add MkShape(RoundedRect(x0 + bw / 2, y0 - bh / 2, bw, bh, u * 0.4), black, 1, lv, white)
    kids.Add MkText("FUNCTIONAL CLASSIFICATION", x0 + bw / 2, y0 - row * 0.7, u * 0.62, black, lv)
    For r = 0 To UBound(idx)
        cid = CLng(cids(idx(r)))
        y = y0 - row * (r + 1.7)
        kids.Add MkLine2(x0 + u, y, x0 + u * 4, y, ColorIdx(FcRgb(cid)), IIf(FcWeight(cid) > 2, FcWeight(cid), 2), lv, _
                         IIf(dash, FcStyle(cid), 0))
        kids.Add MkText(FcName(cid), x0 + u * 4.8, y, u * 0.55, black, lv, False, True)
        names = names & IIf(r, "; ", "") & FcName(cid)
    Next
    gCreated.Add AddCell("VDOT_FC_LEGEND", kids, x0, y0, MkItem("VDOT_FunctionalClass", "Feature", "Legend", _
                         "FunctionalClass", names, "Source", FC_URL))
End Sub

' =========================================================================================
' Traffic volume
' =========================================================================================

Private Sub Grow(ByRef pts() As Point3d)
    Dim i As Long
    For i = LBound(pts) To UBound(pts)
        If Not vHasBox Then
            vBox(0) = pts(i).X: vBox(2) = pts(i).X: vBox(1) = pts(i).Y: vBox(3) = pts(i).Y
            vHasBox = True
        Else
            vBox(0) = DMin(vBox(0), pts(i).X): vBox(2) = DMax(vBox(2), pts(i).X)
            vBox(1) = DMin(vBox(1), pts(i).Y): vBox(3) = DMax(vBox(3), pts(i).Y)
        End If
    Next
End Sub

Private Function FmtN(ByVal v As Double) As String
    FmtN = Format$(v, "#,##0")
End Function

Public Function PlotVolume(ByVal feats As Variant, ByVal o As Object) As Long
    Dim prefix As String, n As Long, i As Long, k As Long, keys() As Variant, idx() As Long, a As Object
    Dim adt As Double, ci As Long, w As Long, col As Long, lv As Object, item As Object, ps As Variant, j As Long
    Dim pth() As Point3d, used As Object, rows As Collection, placed As Object, h As Double, drawn As Long
    Dim lvLabel As Object, txt As String, x As Double, y As Double, ang As Double, year As String
    prefix = OptS(o, "level_prefix", "VDOT_VOL")
    year = OptS(o, "year", "")
    h = OptN(o, "text_size", 0)
    vHasBox = False
    Set vPaths = New Collection
    Set used = NewDict()
    Set rows = New Collection
    Set placed = NewDict()
    n = ArrLen(feats)
    If n = 0 Then Exit Function
    ReDim keys(0 To n - 1)
    For i = 0 To n - 1
        keys(i) = Array(JNum(Attrs(feats(i)), "ADT"))
    Next
    idx = SortIndex(keys)
    For k = 0 To n - 1
        i = idx(k)
        Set a = Attrs(feats(i))
        adt = JNum(a, "ADT")
        ci = VolClass(adt)
        If OptB(o, "weight_by_volume") Then w = VolWeight(ci) + CLng(OptN(o, "weight_offset")) Else w = CLng(OptN(o, "line_weight", 3))
        col = ColorIdx(VolRgb(ci))
        Set lv = GetLevel(prefix & "_" & VolLevelName(ci))
        Set item = VolItem(feats(i), "Line", year)
        ps = ProjectPaths(feats(i))
        For j = 0 To ArrLen(ps) - 1
            pth = ps(j)
            Grow pth
            vPaths.Add ps(j)
            AddPolyline pth, col, Clamp(w, 0, 31), lv, 0, item, gCreated
        Next
        If ArrLen(ps) > 0 Then
            drawn = drawn + 1
            used(ci) = True
            rows.Add feats(i)
            If OptB(o, "labels") And h > 0 Then
                If adt > 0 Then txt = Trim$(VolRoute(a) & "  " & FmtN(adt) & " ADT") Else txt = Trim$(VolRoute(a) & "  no count")
                If AlongLabelPos(ps, txt, h, placed, 40, x, y, ang) Then
                    If lvLabel Is Nothing Then Set lvLabel = GetLevel(prefix & "_LABELS")
                    gCreated.Add AddEl(MkText(txt, x, y, h, col, lvLabel, False, False, ang), VolItem(feats(i), "Label", year))
                End If
            End If
        End If
        If k Mod 25 = 0 Or k = n - 1 Then UiProgress k + 1, n: CheckCancel
    Next
    Dim cids As Collection, cks() As Variant, cidx() As Long, ck As Variant
    Set cids = New Collection
    If OptB(o, "legend") And used.Count > 0 Then
        ReDim cks(0 To used.Count - 1)
        i = 0
        For Each ck In used.Keys
            cks(i) = Array(IIf(ck < 0, 1, 0), CDbl(ck)): i = i + 1
        Next
        cidx = SortIndex(cks)
        For i = 0 To UBound(cidx)
            cids.Add CLng(cks(cidx(i))(1))
        Next
    End If
    If Not OptB(o, "table") Then Set rows = New Collection
    KeyBlock cids, rows, h, year, prefix
    PlotVolume = drawn
End Function

Private Function MpStr(ByVal a As Object, ByVal k As String) As String
    If JHas(a, k) Then MpStr = Format$(JNum(a, k), "0.00") Else MpStr = "-"
End Function

' ADT legend + milepost table as one block, placed in the nearest open space beside the roads.
Private Sub KeyBlock(ByVal cids As Collection, ByVal feats As Collection, ByVal h As Double, ByVal year As String, _
                     ByVal prefix As String)
    Dim rh As Double, lrh As Double, colW As Variant, colN As Variant, tw As Double, ncol As Long, lrows As Long
    Dim legH As Double, rows() As Variant, keys() As Variant, idx() As Long, i As Long, per As Long, nch As Long
    Dim gap As Double, x0 As Double, y0 As Double, maxH As Double, b As Long, s As Long, e As Long
    If Not vHasBox Then Exit Sub
    If cids.Count = 0 And feats.Count = 0 Then Exit Sub
    If h <= 0 Then h = DMax(vBox(2) - vBox(0), vBox(3) - vBox(1)) / 250#
    rh = h * 2#: lrh = h * 1.7
    colN = Array("ROUTE", "FROM MP", "TO MP", "MILES", "ADT", "TRUCK %")
    colW = Array(14, 6.5, 6.5, 5.5, 8.5, 6.5)
    If feats.Count > 0 Then tw = 47.5 * h Else tw = h * 20
    If feats.Count > 0 And cids.Count > 1 Then ncol = 2 Else ncol = 1
    lrows = -Int(-cids.Count / ncol)
    If cids.Count > 0 Then legH = lrows * lrh + h * 0.8

    ' rows sorted by (route, from measure)
    If feats.Count > 0 Then
        ReDim rows(0 To feats.Count - 1): ReDim keys(0 To feats.Count - 1)
        For i = 1 To feats.Count
            Set rows(i - 1) = feats(i)
            keys(i - 1) = Array(VolRoute(Attrs(feats(i))), JNum(Attrs(feats(i)), "ROUTE_FROM_MEASURE"))
        Next
        idx = SortIndex(keys)
    End If
    per = Int((vBox(3) - vBox(1) - legH) / rh) - 2
    If per < 20 Then per = 20
    If feats.Count > 0 Then nch = -Int(-feats.Count / per) Else nch = 1
    Dim heights() As Double, cnt As Long
    ReDim heights(0 To nch - 1)
    For b = 0 To nch - 1
        cnt = 0
        If feats.Count > 0 Then cnt = Application_Min(per, feats.Count - b * per)
        heights(b) = rh + IIf(b = 0, legH, 0) + IIf(cnt > 0, (cnt + 1) * rh, 0)
        maxH = DMax(maxH, heights(b))
    Next
    gap = h * 3
    PlaceBlock nch * tw + (nch - 1) * gap, maxH, h, x0, y0

    Dim lv As Object, white As Long, black As Long, grid As Long, title As String, kids As Collection
    Dim bx As Double, by As Double, bottom As Double, ty As Double, k As Long, lx As Double, ly As Double
    Dim cx As Double, c As Long, r As Long, y As Double, a As Object, adt As Double, vals As Variant, has As Boolean
    Dim tp As Double, f As Object, routes As Object, minMp As Variant, maxMp As Variant, miles As Double, ci As Long, col As Long
    Set lv = GetLevel(prefix & "_TABLE")
    white = ColorIdx(RGB(255, 255, 255)): black = ColorIdx(RGB(0, 0, 0)): grid = ColorIdx(RGB(170, 170, 170))
    title = "TRAFFIC VOLUME - ADT " & year
    For b = 0 To nch - 1
        bx = x0 + b * (tw + gap): by = y0
        bottom = by - heights(b)
        Set kids = New Collection
        kids.Add MkShape(RectPts(bx, bottom, bx + tw, by), black, 2, lv, white)
        kids.Add MkText(title & IIf(b > 0, "  (cont.)", ""), bx + tw / 2, by - rh * 0.5, h, black, lv)
        ty = by - rh
        If b = 0 And cids.Count > 0 Then
            kids.Add MkLine2(bx, ty, bx + tw, ty, grid, 0, lv)
            For k = 0 To cids.Count - 1
                ci = cids(k + 1)
                lx = bx + (k \ lrows) * (tw / ncol) + h * 0.8
                ly = ty - h * 0.4 - lrh * ((k Mod lrows) + 0.5)
                kids.Add MkLine2(lx, ly, lx + h * 3, ly, ColorIdx(VolRgb(ci)), IIf(VolWeight(ci) > 2, VolWeight(ci), 2), lv)
                kids.Add MkText(VolLabel(ci), lx + h * 3.8, ly, h * 0.8, black, lv, False, True)
            Next
            ty = ty - legH
        End If
        s = b * per: e = -1
        If feats.Count > 0 Then e = Application_Min(s + per, feats.Count) - 1
        If e >= s Then
            kids.Add MkShape(RectPts(bx, ty - rh, bx + tw, ty), black, 0, lv, black)
            cx = bx
            For c = 0 To 5
                kids.Add MkText(CStr(colN(c)), cx + colW(c) * h / 2, ty - rh * 0.5, h * 0.8, white, lv)
                If c > 0 Then kids.Add MkLine2(cx, ty - rh, cx, bottom, grid, 0, lv)
                cx = cx + colW(c) * h
            Next
        End If
        Set routes = NewDict()
        minMp = Null: maxMp = Null: miles = 0
        For r = s To e
            Set f = rows(idx(r))
            Set a = Attrs(f)
            y = ty - rh * (r - s + 1.5)
            adt = JNum(a, "ADT")
            tp = VolTruckPct(a, has)
            vals = Array(VolRoute(a), MpStr(a, "ROUTE_FROM_MEASURE"), MpStr(a, "ROUTE_TO_MEASURE"), _
                         Format$(VolMiles(f), "0.00"), IIf(adt > 0, FmtN(adt), "-"), IIf(has, Format$(tp, "0.0"), "-"))
            If r > s Then kids.Add MkLine2(bx, y + rh / 2, bx + tw, y + rh / 2, grid, 0, lv)
            cx = bx
            For c = 0 To 5
                If c = 0 Then
                    kids.Add MkText(CStr(vals(c)), cx + h * 0.5, y, h * 0.8, black, lv, False, True)
                ElseIf c = 4 Then
                    col = ColorIdx(VolRgb(VolClass(adt)))
                    kids.Add MkShape(RectPts(cx + h * 0.5, y - h * 0.45, cx + h * 1.9, y + h * 0.45), col, 0, lv, col)
                    kids.Add MkText(CStr(vals(c)), cx + (colW(c) * h + h * 2#) / 2, y, h * 0.8, black, lv, False)
                Else
                    kids.Add MkText(CStr(vals(c)), cx + colW(c) * h / 2, y, h * 0.8, black, lv, False)
                End If
                cx = cx + colW(c) * h
            Next
            routes(VolRoute(a)) = True
            If JHas(a, "ROUTE_FROM_MEASURE") Then
                If IsNull(minMp) Then minMp = JNum(a, "ROUTE_FROM_MEASURE") Else minMp = DMin(minMp, JNum(a, "ROUTE_FROM_MEASURE"))
            End If
            If JHas(a, "ROUTE_TO_MEASURE") Then
                If IsNull(maxMp) Then maxMp = JNum(a, "ROUTE_TO_MEASURE") Else maxMp = DMax(maxMp, JNum(a, "ROUTE_TO_MEASURE"))
            End If
            miles = miles + VolMiles(f)
        Next
        Dim rl As Variant
        rl = routes.Keys
        If routes.Count > 0 Then SortStrings rl
        gCreated.Add AddCell("VDOT_VOL_TABLE", kids, bx, by, MkItem("VDOT_TrafficVolume", "Feature", "Table", _
            "Route", IIf(routes.Count > 0, Join(rl, "; "), Null), "FromMP", minMp, "ToMP", maxMp, _
            "Miles", IIf(e >= s, RoundTo(miles, 3), Null), "DataYear", year, "Source", VolUrl(year)))
    Next
End Sub

' Top-left corner for a W x H block in the open space nearest the plotted roads.
Private Sub PlaceBlock(ByVal W As Double, ByVal H As Double, ByVal th As Double, ByRef rx As Double, ByRef ry As Double)
    Dim m As Double, pad As Double, X0 As Double, Y0 As Double, cs As Double, nx As Long, ny As Long
    Dim occ() As Byte, anyOcc As Boolean, pv As Variant, pts() As Point3d, p As Long, steps As Long, k As Long
    Dim t As Double, i As Long, j As Long, ax As Double, ay As Double, qx As Double, qy As Double
    m = th * 3
    rx = vBox(2) + m: ry = vBox(3)
    pad = DMax(W, H) + m * 2
    X0 = vBox(0) - pad: Y0 = vBox(1) - pad
    cs = DMax(th, DMax(DMax(vBox(2) - vBox(0), vBox(3) - vBox(1)), 1#) / 400# + 2 * pad / 400#)
    nx = Int((vBox(2) - vBox(0) + 2 * pad) / cs) + 2
    ny = Int((vBox(3) - vBox(1) + 2 * pad) / cs) + 2
    ReDim occ(0 To nx * ny - 1)
    For Each pv In vPaths
        pts = pv
        For p = LBound(pts) To UBound(pts)
            ax = pts(p).X: ay = pts(p).Y
            If p < UBound(pts) Then qx = pts(p + 1).X: qy = pts(p + 1).Y Else qx = ax: qy = ay
            steps = Int(Hypot(qx - ax, qy - ay) / (cs * 0.5))
            If steps < 1 Then steps = 1
            For k = 0 To steps
                t = k / steps
                i = Int((ax + (qx - ax) * t - X0) / cs)
                j = Int((ay + (qy - ay) * t - Y0) / cs)
                If i >= 0 And i < nx And j >= 0 And j < ny Then occ(j * nx + i) = 1: anyOcc = True
            Next
        Next
    Next
    If Not anyOcc Then Exit Sub

    ' prefix sums
    Dim S() As Long, run As Long
    ReDim S(0 To ny, 0 To nx)
    For j = 0 To ny - 1
        run = 0
        For i = 0 To nx - 1
            run = run + occ(j * nx + i)
            S(j + 1, i + 1) = S(j, i + 1) + run
        Next
    Next
    ' grid distance to nearest road (8-connected BFS)
    Dim dist() As Long, q() As Long, qh As Long, qt As Long, c As Long, d As Long, di As Long, dj As Long, ii As Long, jj As Long
    ReDim dist(0 To nx * ny - 1)
    ReDim q(0 To nx * ny - 1)
    For c = 0 To nx * ny - 1
        If occ(c) Then
            dist(c) = 0: q(qt) = c: qt = qt + 1
        Else
            dist(c) = -1
        End If
    Next
    Do While qh < qt
        c = q(qh): qh = qh + 1
        i = c Mod nx: j = c \ nx: d = dist(c) + 1
        For di = -1 To 1
            For dj = -1 To 1
                If di <> 0 Or dj <> 0 Then
                    ii = i + di: jj = j + dj
                    If ii >= 0 And ii < nx And jj >= 0 And jj < ny Then
                        If dist(jj * nx + ii) < 0 Then dist(jj * nx + ii) = d: q(qt) = jj * nx + ii: qt = qt + 1
                    End If
                End If
            Next
        Next
    Loop
    Dim wc As Long, hc As Long, mc As Long, stp As Long, bs As Long, cx0 As Double, cy0 As Double
    Dim i0 As Long, j0 As Long, i1 As Long, j1 As Long, dd As Long, bestD As Long, bestR As Double, r As Double
    Dim bi As Long, bj As Long, found As Boolean
    wc = -Int(-W / cs): hc = -Int(-H / cs): mc = -Int(-m / cs)
    stp = IIf(nx > ny, nx, ny) \ 90: If stp < 1 Then stp = 1
    bs = (wc + hc) \ 60: If bs < 1 Then bs = 1
    cx0 = ((vBox(0) + vBox(2)) / 2 - X0) / cs: cy0 = ((vBox(1) + vBox(3)) / 2 - Y0) / cs
    For j = mc To ny - hc - mc - 1 Step stp
        For i = mc To nx - wc - mc - 1 Step stp
            i0 = i - mc: j0 = j - mc: i1 = i + wc + mc: j1 = j + hc + mc
            If S(j1, i1) - S(j0, i1) - S(j1, i0) + S(j0, i0) = 0 Then
                dd = 2147483647
                For ii = i To i + wc - 1 Step bs
                    dd = Application_Min(dd, Application_Min(dist(j * nx + ii), dist((j + hc - 1) * nx + ii)))
                Next
                For jj = j To j + hc - 1 Step bs
                    dd = Application_Min(dd, Application_Min(dist(jj * nx + i), dist(jj * nx + i + wc - 1)))
                Next
                r = Hypot(i + wc / 2 - cx0, j + hc / 2 - cy0)
                If Not found Or dd < bestD Or (dd = bestD And r < bestR) Then
                    found = True: bestD = dd: bestR = r: bi = i: bj = j
                End If
            End If
        Next
    Next
    If found Then rx = X0 + bi * cs: ry = Y0 + (bj + hc) * cs
End Sub
