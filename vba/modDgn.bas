Attribute VB_Name = "modDgn"
' Thin wrapper around the active model: coordinates, symbology, primitives, item types, views.
Option Explicit

Private mGcs As GeographicCoordinateSystem
Private mColors As Object
Private mLevels As Object
Private mItems As Object
Private mMasterPerMetre As Double
Public gTagged As Long
Public gTagErrors As Collection
Public gRunUtc As String

' saved active text style values
Private mTsSaved As Boolean
Private mTsH As Double, mTsW As Double, mTsJ As Long, mTsB As Boolean, mTsC As Long
' annotation scale lock (would multiply text by the model annotation scale, e.g. 300x)
Private mAnnSaved As Boolean, mAnnWas As Boolean

' ---- session --------------------------------------------------------------------------
Public Sub DgnBegin()
    Set mColors = NewDict()
    Set mLevels = NewDict()
    Set mItems = NewDict()
    Set gTagErrors = New Collection
    Set mGcs = Nothing
    mMasterPerMetre = 0
    gTagged = 0
    gRunUtc = UtcNow()
    SaveTextStyle
End Sub

Public Sub DgnEnd()
    RestoreTextStyle
    AnnScaleRestore
    On Error Resume Next
    ActiveDesignFile.RewriteLevels
End Sub

Public Function UtcNow() As String
    Dim dt As Object
    On Error Resume Next
    Set dt = CreateObject("WbemScripting.SWbemDateTime")
    dt.SetVarDate Now, True
    UtcNow = Format$(dt.GetVarDate(False), "yyyy-mm-dd\Thh:nn:ss\Z")
    If Err.Number <> 0 Or Len(UtcNow) = 0 Then UtcNow = Format$(Now, "yyyy-mm-dd\Thh:nn:ss")
End Function

Public Function Gcs() As GeographicCoordinateSystem
    If mGcs Is Nothing Then
        On Error Resume Next
        Set mGcs = ActiveModelReference.GetGCS(True)
        On Error GoTo 0
    End If
    Set Gcs = mGcs
End Function

Public Function HasGcs() As Boolean
    Dim g As GeographicCoordinateSystem
    On Error Resume Next
    Set mGcs = Nothing
    Set g = Gcs()
    HasGcs = Not g Is Nothing
End Function

Public Function GcsName() As String
    On Error Resume Next
    If HasGcs() Then GcsName = Gcs().Name
End Function

Public Function Is3dModel() As Boolean
    On Error Resume Next
    Is3dModel = ActiveModelReference.Is3D
End Function

' master units per metre (US ft model -> 3.2808...)
Public Function MasterPerMetre() As Double
    Dim mu As MeasurementUnit, num As Double, den As Double
    If mMasterPerMetre > 0 Then MasterPerMetre = mMasterPerMetre: Exit Function
    On Error Resume Next
    mu = ActiveModelReference.MasterUnit
    num = mu.UnitsPerBaseNumerator
    den = mu.UnitsPerBaseDenominator
    If Err.Number = 0 And num > 0 And den > 0 And mu.Base = msdMeasurementBaseMeter Then
        mMasterPerMetre = num / den
    Else
        mMasterPerMetre = 1 / METRES_PER_FOOT
    End If
    On Error GoTo 0
    MasterPerMetre = mMasterPerMetre
End Function

' ---- coordinates -------------------------------------------------------------------------
Public Function LLToMaster(ByVal lon As Double, ByVal lat As Double, ByRef pt As Point3d) As Boolean
    Dim gp As GeoPoint2D, p2 As Point2d
    On Error GoTo bad
    gp.Longitude = lon
    gp.Latitude = lat
    p2 = Gcs().MasterUnitsFromLatLong2d(gp)
    pt.X = p2.X: pt.Y = p2.Y: pt.Z = 0
    LLToMaster = True
    Exit Function
bad:
    LLToMaster = False
End Function

Public Sub MasterToLL(ByVal x As Double, ByVal y As Double, ByRef lon As Double, ByRef lat As Double)
    Dim gp As GeoPoint2D, p2 As Point2d
    p2.X = x: p2.Y = y
    gp = Gcs().LatLongFromMasterUnits2d(p2)
    lon = gp.Longitude
    lat = gp.Latitude
End Sub

Public Function P3(ByVal x As Double, ByVal y As Double) As Point3d
    P3.X = x: P3.Y = y: P3.Z = 0
End Function

' Projected paths of a feature: Variant array of Point3d() arrays (only those with >= 2 points)
Public Function ProjectPaths(ByVal f As Object) As Variant
    Dim ps As Variant, path As Variant, out As Collection, i As Long, p As Long, n As Long
    Dim pts() As Point3d, q As Point3d
    Set out = New Collection
    ps = Paths(f)
    For p = 0 To ArrLen(ps) - 1
        path = ps(p)
        If ArrLen(path) >= 2 Then
            ReDim pts(0 To ArrLen(path) - 1)
            n = 0
            For i = 0 To ArrLen(path) - 1
                If LLToMaster(path(i)(0), path(i)(1), q) Then pts(n) = q: n = n + 1
            Next
            If n >= 2 Then
                ReDim Preserve pts(0 To n - 1)
                out.Add pts
            End If
        End If
    Next
    ProjectPaths = ColToArr(out)
End Function

' ---- views ------------------------------------------------------------------------------------
Public Function ActiveView() As View
    Dim v As View, i As Long
    On Error Resume Next
    Set v = CommandState.LastView
    If Not v Is Nothing Then
        If v.IsOpen Then Set ActiveView = v: Exit Function
    End If
    For i = 1 To 8
        Set v = Nothing
        Set v = ActiveDesignFile.Views(i)
        If Not v Is Nothing Then
            If v.IsOpen Then Set ActiveView = v: Exit Function
        End If
    Next
End Function

' corners(0..3) (x,y) of the active view and its width; False when no view
Public Function ViewCorners(ByRef xs() As Double, ByRef ys() As Double, ByRef vw As Double) As Boolean
    Dim v As View, o As Point3d, e As Point3d, r As Matrix3d, i As Long, a As Variant
    Set v = ActiveView()
    If v Is Nothing Then Exit Function
    On Error GoTo bad
    o = v.Origin
    e = v.Extents
    r = v.Rotation
    ReDim xs(0 To 3): ReDim ys(0 To 3)
    a = Array(0, 0, 1, 0, 1, 1, 0, 1)
    For i = 0 To 3
        xs(i) = o.X + r.RowX.X * e.X * a(2 * i) + r.RowY.X * e.Y * a(2 * i + 1)
        ys(i) = o.Y + r.RowX.Y * e.X * a(2 * i) + r.RowY.Y * e.Y * a(2 * i + 1)
    Next
    vw = e.X
    ViewCorners = True
    Exit Function
bad:
    ViewCorners = False
End Function

' WGS84 envelope Array(xmin, ymin, xmax, ymax) of the active view, or Empty
Public Function ViewEnvelopeLL() As Variant
    Dim xs() As Double, ys() As Double, w As Double, i As Long, lon As Double, lat As Double
    Dim x0 As Double, y0 As Double, x1 As Double, y1 As Double
    ViewEnvelopeLL = Empty
    If Not HasGcs() Then Exit Function
    If Not ViewCorners(xs, ys, w) Then Exit Function
    x0 = 1E+30: y0 = 1E+30: x1 = -1E+30: y1 = -1E+30
    On Error GoTo bad
    For i = 0 To 3
        MasterToLL xs(i), ys(i), lon, lat
        x0 = DMin(x0, lon): x1 = DMax(x1, lon)
        y0 = DMin(y0, lat): y1 = DMax(y1, lat)
    Next
    ViewEnvelopeLL = Array(x0, y0, x1, y1)
bad:
End Function

Public Function ViewWidthMaster() As Double
    Dim xs() As Double, ys() As Double, w As Double
    If ViewCorners(xs, ys, w) Then ViewWidthMaster = w Else ViewWidthMaster = 1000
End Function

' Largest side of the features' bounding box in master units (0 when unknown)
Public Function ExtentMaster(ByVal feats As Variant) As Double
    Dim i As Long, p As Long, k As Long, ps As Variant, path As Variant
    Dim x0 As Double, y0 As Double, x1 As Double, y1 As Double, a As Point3d, b As Point3d, any_ As Boolean
    x0 = 1E+30: y0 = 1E+30: x1 = -1E+30: y1 = -1E+30
    For i = 0 To ArrLen(feats) - 1
        ps = Paths(feats(i))
        For p = 0 To ArrLen(ps) - 1
            path = ps(p)
            For k = 0 To ArrLen(path) - 1
                x0 = DMin(x0, path(k)(0)): x1 = DMax(x1, path(k)(0))
                y0 = DMin(y0, path(k)(1)): y1 = DMax(y1, path(k)(1))
                any_ = True
            Next
        Next
    Next
    If Not any_ Then Exit Function
    If Not LLToMaster(x0, y0, a) Then Exit Function
    If Not LLToMaster(x1, y1, b) Then Exit Function
    ExtentMaster = DMax(Abs(b.X - a.X), Abs(b.Y - a.Y))
End Function

Public Function ZoomToIds(ByVal ids As Collection, Optional ByVal margin As Double = 1.12) As Boolean
    Dim v As View, id As Variant, el As Element, r As Range3d, any_ As Boolean
    Dim x0 As Double, y0 As Double, x1 As Double, y1 As Double, w As Double, h As Double, aspect As Double
    Dim o As Point3d, e As Point3d
    Set v = ActiveView()
    If v Is Nothing Or ids Is Nothing Then Exit Function
    x0 = 1E+30: y0 = 1E+30: x1 = -1E+30: y1 = -1E+30
    On Error Resume Next
    For Each id In ids
        Set el = Nothing
        Set el = ActiveModelReference.GetElementByID64(CLngLng(id))
        If Not el Is Nothing Then
            r = el.Range
            x0 = DMin(x0, r.Low.X): y0 = DMin(y0, r.Low.Y)
            x1 = DMax(x1, r.High.X): y1 = DMax(y1, r.High.Y)
            any_ = True
        End If
    Next
    If Not any_ Then Exit Function
    o = v.Origin: e = v.Extents
    w = DMax((x1 - x0) * margin, 1)
    h = DMax((y1 - y0) * margin, 1)
    If e.Y <> 0 Then aspect = e.X / e.Y Else aspect = 1
    If w / h > aspect Then h = w / aspect Else w = h * aspect
    v.Origin = Point3dFromXYZ((x0 + x1) / 2 - w / 2, (y0 + y1) / 2 - h / 2, o.Z)
    v.Extents = Point3dFromXYZ(w, h, e.Z)
    v.Redraw
    ZoomToIds = (Err.Number = 0)
End Function

Public Function DeleteIds(ByVal ids As Collection) As Long
    Dim id As Variant, el As Element, n As Long
    If ids Is Nothing Then Exit Function
    On Error Resume Next
    For Each id In ids
        Set el = Nothing
        Set el = ActiveModelReference.GetElementByID64(CLngLng(id))
        If Not el Is Nothing Then
            Err.Clear
            ActiveModelReference.RemoveElement el
            If Err.Number = 0 Then n = n + 1
        End If
    Next
    DeleteIds = n
End Function

' ---- symbology ----------------------------------------------------------------------------------
Public Function ColorIdx(ByVal rgbVal As Long) As Long
    Dim k As String
    k = CStr(rgbVal)
    If mColors Is Nothing Then Set mColors = NewDict()
    If Not mColors.Exists(k) Then
        On Error Resume Next
        Dim c As Long
        c = ActiveModelReference.InternalColorFromRGBColor(rgbVal)
        If Err.Number <> 0 Then
            Err.Clear
            c = ActiveDesignFile.ExtractColorTable.FindClosestColor(rgbVal)
        End If
        On Error GoTo 0
        mColors(k) = c
    End If
    ColorIdx = mColors(k)
End Function

Public Function GetLevel(ByVal name As String) As Object
    Dim lv As Object
    If mLevels Is Nothing Then Set mLevels = NewDict()
    If mLevels.Exists(name) Then Set GetLevel = mLevels(name): Exit Function
    On Error Resume Next
    Set lv = ActiveDesignFile.Levels(name)
    On Error GoTo 0
    If lv Is Nothing Then
        Set lv = ActiveDesignFile.AddNewLevel(name)
        On Error Resume Next
        ActiveDesignFile.RewriteLevels
        On Error GoTo 0
    End If
    Set mLevels(name) = lv
    Set GetLevel = lv
End Function

Private Sub Symb(ByVal el As Object, ByVal color As Long, ByVal weight As Long, ByVal lv As Object, Optional ByVal style As Long = 0)
    On Error Resume Next
    el.Color = color
    el.LineWeight = weight
    Err.Clear
    el.Level = lv
    If Err.Number <> 0 Then Err.Clear: Set el.Level = lv
    If style <> 0 Then
        Dim ls As Object
        Set ls = ActiveDesignFile.LineStyles(CStr(style))
        If ls Is Nothing Then Set ls = ActiveDesignFile.LineStyles.Find(CStr(style))
        If Not ls Is Nothing Then
            Err.Clear
            el.LineStyle = ls
            If Err.Number <> 0 Then Err.Clear: Set el.LineStyle = ls
        End If
    End If
End Sub

' ---- primitives ---------------------------------------------------------------------------------
Public Function MkLine(ByRef pts() As Point3d, ByVal color As Long, ByVal weight As Long, ByVal lv As Object, _
                       Optional ByVal style As Long = 0) As Object
    Dim el As Object
    Set el = CreateLineElement1(Nothing, pts)
    Symb el, color, weight, lv, style
    Set MkLine = el
End Function

Public Function MkLine2(ByVal x0 As Double, ByVal y0 As Double, ByVal x1 As Double, ByVal y1 As Double, _
                        ByVal color As Long, ByVal weight As Long, ByVal lv As Object, Optional ByVal style As Long = 0) As Object
    Dim pts(0 To 1) As Point3d
    pts(0) = P3(x0, y0): pts(1) = P3(x1, y1)
    Set MkLine2 = MkLine(pts, color, weight, lv, style)
End Function

' fill = -1 for none, else colour index
Public Function MkShape(ByRef pts() As Point3d, ByVal color As Long, ByVal weight As Long, ByVal lv As Object, _
                        Optional ByVal fill As Long = -1) As Object
    Dim el As Object
    Set el = CreateShapeElement1(Nothing, pts, msdFillModeNotFilled)
    Symb el, color, weight, lv
    ' Colour must be set before the fill: changing Color afterwards overwrites the fill colour,
    ' and creating with msdFillModeOutlined does not produce a fill on its own.
    If fill >= 0 Then
        On Error Resume Next
        el.FillMode = msdFillModeOutlined
        el.FillColor = fill
        If Err.Number <> 0 Then
            Err.Clear
            el.AsClosedElement.FillMode = msdFillModeOutlined
            el.AsClosedElement.FillColor = fill
        End If
        On Error GoTo 0
    End If
    Set MkShape = el
End Function

Public Function MkText(ByVal s As String, ByVal x As Double, ByVal y As Double, ByVal h As Double, ByVal color As Long, _
                       ByVal lv As Object, Optional ByVal bold As Boolean = True, Optional ByVal leftJust As Boolean = False, _
                       Optional ByVal angle As Double = 0, Optional ByVal wf As Double = 0.85) As Object
    Dim ts As TextStyle, el As Object, rot As Matrix3d
    Set ts = ActiveSettings.TextStyle
    ts.Height = h
    ts.Width = h * wf
    ts.Justification = IIf(leftJust, msdTextJustificationLeftCenter, msdTextJustificationCenterCenter)
    ts.IsBold = bold
    On Error Resume Next
    ts.Color = color
    On Error GoTo 0
    ActiveSettings.TextStyle = ts
    AnnScaleOff
    If angle <> 0 Then rot = Matrix3dFromAxisAndRotationAngle(2, angle) Else rot = Matrix3dIdentity
    Set el = CreateTextElement1(Nothing, s, P3(x, y), rot)
    FixAnnScale el, P3(x, y)
    Symb el, color, 0, lv
    Set MkText = el
End Function

Private Sub SaveTextStyle()
    Dim ts As TextStyle
    On Error GoTo bad
    Set ts = ActiveSettings.TextStyle
    mTsH = ts.Height: mTsW = ts.Width: mTsJ = ts.Justification: mTsB = ts.IsBold: mTsC = ts.Color
    mTsSaved = True
    Exit Sub
bad:
    mTsSaved = False
End Sub

Private Sub RestoreTextStyle()
    Dim ts As TextStyle
    If Not mTsSaved Then Exit Sub
    On Error Resume Next
    Set ts = ActiveSettings.TextStyle
    ts.Height = mTsH: ts.Width = mTsW: ts.Justification = mTsJ: ts.IsBold = mTsB: ts.Color = mTsC
    ActiveSettings.TextStyle = ts
    mTsSaved = False
End Sub

Private Sub AnnScaleOff()
    On Error Resume Next
    If Not mAnnSaved Then
        mAnnWas = ActiveSettings.AnnotationScaleEnabled
        If Err.Number = 0 Then mAnnSaved = True
        Err.Clear
    End If
    If ActiveSettings.AnnotationScaleEnabled Then ActiveSettings.AnnotationScaleEnabled = False
End Sub

Private Sub AnnScaleRestore()
    On Error Resume Next
    If mAnnSaved Then ActiveSettings.AnnotationScaleEnabled = mAnnWas
    mAnnSaved = False
End Sub

' Safety net: if the text still picked up an annotation scale, shrink it back to true size.
Private Sub FixAnnScale(ByVal el As Element, ByRef org As Point3d)
    Dim f As Double
    On Error Resume Next
    f = el.AsTextElement.AnnotationScaleFactor
    If Err.Number = 0 And f > 1.000001 Then el.ScaleAll org, 1# / f, 1# / f, 1# / f
    Err.Clear
End Sub

' Add elements as a named cell at origin; returns its ID64
Public Function AddCell(ByVal name As String, ByVal kids As Collection, ByVal ox As Double, ByVal oy As Double, _
                        Optional ByVal item As Variant) As Variant
    Dim arr() As Element, i As Long, c As Object
    ReDim arr(0 To kids.Count - 1)
    For i = 1 To kids.Count
        Set arr(i - 1) = kids(i)
    Next
    Set c = CreateCellElement1(name, arr, P3(ox, oy), False)
    AddCell = AddEl(c, item)
End Function

' Add an element to the active model, tag it, return its ID64
Public Function AddEl(ByVal el As Element, Optional ByVal item As Variant) As Variant
    ActiveModelReference.AddElement el
    If Not IsMissing(item) Then
        If IsObject(item) Then TagEl el, item
    End If
    AddEl = el.ID64
End Function

' ---- item types ------------------------------------------------------------------------------------
' item = Dictionary with "_item" -> item type name, other keys -> property values
Public Function MkItem(ByVal itemName As String, ParamArray kv() As Variant) As Object
    Dim d As Object, i As Long
    Set d = NewDict()
    d("_item") = itemName
    For i = LBound(kv) To UBound(kv) - 1 Step 2
        d(CStr(kv(i))) = kv(i + 1)
    Next
    Set MkItem = d
End Function

Private Function PropType(ByVal code As String) As Long
    Select Case code
        Case "I": PropType = 3
        Case "D": PropType = 2
        Case Else: PropType = 5
    End Select
End Function

Public Function GetItemType(ByVal itemName As String, ByVal libName As String, ByVal schema As String) As Object
    Dim key As String, lib As Object, it As Object, parts As Variant, i As Long, pn As String, pt As String, dirty As Boolean
    key = libName & "|" & itemName
    If mItems Is Nothing Then Set mItems = NewDict()
    If mItems.Exists(key) Then Set GetItemType = mItems(key): Exit Function
    On Error Resume Next
    Set lib = ActiveDesignFile.ItemTypeLibraries.FindByName(libName)
    On Error GoTo 0
    If lib Is Nothing Then
        Set lib = ActiveDesignFile.ItemTypeLibraries.CreateLib(libName, False)
        dirty = True
    End If
    If lib Is Nothing Then Err.Raise vbObjectError + 800, "Items", "could not create Item Type library " & libName
    On Error Resume Next
    Set it = lib.GetItemTypeByName(itemName)
    On Error GoTo 0
    If it Is Nothing Then
        Set it = lib.AddItemType(itemName, False)
        dirty = True
    End If
    If it Is Nothing Then Err.Raise vbObjectError + 801, "Items", "could not create Item Type " & itemName
    parts = Split(schema, ",")
    For i = 0 To UBound(parts)
        pn = Split(parts(i), ":")(0)
        pt = "S"
        If InStr(parts(i), ":") > 0 Then pt = Split(parts(i), ":")(1)
        Dim p As Object
        Set p = Nothing
        On Error Resume Next
        Set p = it.GetPropertyByName(pn)
        On Error GoTo 0
        If p Is Nothing Then
            Set p = it.AddProperty(pn, PropType(pt), False)
            If p Is Nothing Then Err.Raise vbObjectError + 802, "Items", "could not add property " & itemName & "." & pn
            dirty = True
        End If
    Next
    If dirty Then lib.Write
    Set mItems(key) = it
    Set GetItemType = it
End Function

' Attach item-type values to an element already in the model (errors are collected, never raised)
Public Sub TagEl(ByVal el As Object, ByVal item As Object, Optional ByVal libName As String = ITEM_LIBRARY, _
                 Optional ByVal schema As String = "")
    Dim it As Object, h As Object, k As Variant, nm As String, types As Object, parts As Variant, i As Long, v As Variant
    On Error GoTo bad
    nm = item("_item")
    If Len(schema) = 0 Then schema = ItemSchema(nm)
    Set it = GetItemType(nm, libName, schema)
    Set types = NewDict()
    parts = Split(schema, ",")
    For i = 0 To UBound(parts)
        If InStr(parts(i), ":") > 0 Then types(Split(parts(i), ":")(0)) = Split(parts(i), ":")(1) Else types(parts(i)) = "S"
    Next
    Set h = it.FindItem(el)
    If h Is Nothing Then Set h = it.AttachItem(el)
    If h Is Nothing Then Err.Raise vbObjectError + 803, "Items", "AttachItem failed"
    If libName = ITEM_LIBRARY Then item("PlottedUTC") = gRunUtc
    For Each k In item.Keys
        If k <> "_item" And types.Exists(k) Then
            v = item(k)
            If Not (IsNull(v) Or IsEmpty(v)) Then
                If Not (VarType(v) = vbString And Len(v) = 0) Then
                    On Error Resume Next
                    Select Case types(k)
                        Case "I": v = CLng(v)
                        Case "D": v = CDbl(v)
                        Case Else: v = CStr(v)
                    End Select
                    If Err.Number = 0 Then h.SetPropertyValue CStr(k), v
                    Err.Clear
                    On Error GoTo bad
                End If
            End If
        End If
    Next
    el.Rewrite
    gTagged = gTagged + 1
    Exit Sub
bad:
    If Not gTagErrors Is Nothing Then
        If gTagErrors.Count < 5 Then gTagErrors.Add Err.Description
    End If
End Sub

' ---- shapes ------------------------------------------------------------------------------------------
Public Function RoundedRect(ByVal cx As Double, ByVal cy As Double, ByVal w As Double, ByVal h As Double, _
                            ByVal r As Double, Optional ByVal seg As Long = 4) As Point3d()
    Dim pts() As Point3d, c As Long, i As Long, n As Long, a As Double, ox As Double, oy As Double, a0 As Double
    ReDim pts(0 To 4 * (seg + 1))
    For c = 0 To 3
        Select Case c
            Case 0: ox = cx + w / 2 - r: oy = cy + h / 2 - r: a0 = 0
            Case 1: ox = cx - w / 2 + r: oy = cy + h / 2 - r: a0 = 90
            Case 2: ox = cx - w / 2 + r: oy = cy - h / 2 + r: a0 = 180
            Case 3: ox = cx + w / 2 - r: oy = cy - h / 2 + r: a0 = 270
        End Select
        For i = 0 To seg
            a = (a0 + 90# * i / seg) * PI / 180#
            pts(n) = P3(ox + r * Cos(a), oy + r * Sin(a))
            n = n + 1
        Next
    Next
    pts(n) = pts(0)
    RoundedRect = pts
End Function

Public Function CirclePts(ByVal cx As Double, ByVal cy As Double, ByVal r As Double, Optional ByVal seg As Long = 16) As Point3d()
    Dim pts() As Point3d, i As Long
    ReDim pts(0 To seg)
    For i = 0 To seg - 1
        pts(i) = P3(cx + r * Cos(2 * PI * i / seg), cy + r * Sin(2 * PI * i / seg))
    Next
    pts(seg) = pts(0)
    CirclePts = pts
End Function

Public Function RectPts(ByVal x0 As Double, ByVal y0 As Double, ByVal x1 As Double, ByVal y1 As Double) As Point3d()
    Dim pts(0 To 4) As Point3d
    pts(0) = P3(x0, y0): pts(1) = P3(x1, y0): pts(2) = P3(x1, y1): pts(3) = P3(x0, y1): pts(4) = P3(x0, y0)
    RectPts = pts
End Function

' Sub-array pts(s .. s+n-1)
Public Function Slice(ByRef pts() As Point3d, ByVal s As Long, ByVal n As Long) As Point3d()
    Dim out() As Point3d, i As Long
    If s + n - 1 > UBound(pts) Then n = UBound(pts) - s + 1
    ReDim out(0 To n - 1)
    For i = 0 To n - 1
        out(i) = pts(s + i)
    Next
    Slice = out
End Function

' Add a (possibly long) linestring split into MAX_LINESTRING_PTS chunks; IDs appended to ids
Public Sub AddPolyline(ByRef pts() As Point3d, ByVal color As Long, ByVal weight As Long, ByVal lv As Object, _
                       ByVal style As Long, ByVal item As Object, ByVal ids As Collection)
    Dim k As Long, n As Long, chunk() As Point3d
    n = UBound(pts) - LBound(pts) + 1
    For k = 0 To n - 2 Step MAX_LINESTRING_PTS - 1
        chunk = Slice(pts, k, MAX_LINESTRING_PTS)
        If UBound(chunk) >= 1 Then ids.Add AddEl(MkLine(chunk, color, weight, lv, style), item)
    Next
End Sub

Public Function PtCount(ByVal pts As Variant) As Long
    On Error Resume Next
    PtCount = UBound(pts) - LBound(pts) + 1
End Function
