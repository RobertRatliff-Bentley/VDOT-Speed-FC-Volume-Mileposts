Attribute VB_Name = "modConfig"
' =============================================================================
'  VDOT Speed Limits, Functional Class, Traffic Volume & Mileposts  (MVBA port)
'  Created by Robert Ratliff
'  Configuration tables - mirrors the Python tool's configuration section.
' =============================================================================
Option Explicit

Public Const AUTHOR As String = "Robert Ratliff"
Public Const BUILD_DATE As String = "2026-11-13"
Public Const APP_TITLE As String = "Speed Limits, Functional Class, Traffic Volume & Mileposts"

Public Const REST_ROOT As String = "https://services.arcgis.com/p5v98VHDX9Atv3l7/arcgis/rest/services/"
Public Const SERVICE_URL As String = REST_ROOT & "VDOT_Posted_Speed_Limits/FeatureServer/0"
Public Const JURIS_URL As String = REST_ROOT & "VA_Jurisdictions/FeatureServer/0"
Public Const FC_URL As String = REST_ROOT & "Functional_Classification_on_LRS_23_Feature_Service/FeatureServer"
Public Const ROUTES_URL As String = REST_ROOT & "LRS_Route_Master/FeatureServer/0"
Public Const COUNTIES_URL As String = REST_ROOT & "VA_Jurisdictions/FeatureServer/0"
Public Const PORTAL As String = "https://virginiaroads-vdot.opendata.arcgis.com/"
Public Const GUIDE As String = "https://storymaps.arcgis.com/stories/e510fe912a14445ea273a5269f8f9280"

Public Const OUT_FIELDS As String = "OBJECTID,CAR_SPEED_LIMIT,TRUCK_SPEED_LIMIT,ROUTE_COMMON_NAME,RTE_TYPE_CD,RTE_TYPE_NM,START_LABEL,END_LABEL,LENGTH,LOC_COMP_DIRECTIONALITY_NAME,SPEEDZONE_TYPE_DSC,AUTHORITY_DSC,FROM_JURISDICTION,FROM_DISTRICT"
Public Const FC_FIELDS_MAIN As String = "OBJECTID,RTE_NM,JURIS_NO,STATE_FUNCT_CLASS_ID,FUNCT_CLASS_DESC"
Public Const FC_FIELDS_RAMP As String = "OBJECTID,RTE_NM,TMPD_FUNCTIONAL_CLASS_DSC"
Public Const VOL_FIELDS As String = "OBJECTID,ROUTE_COMMON_NAME,RTE_TYPE_CD,START_LABEL,END_LABEL,ADT,ADT_QUALITY,AAWDT,K_FACTOR,DIRECTION_FACTOR,PERCENT_TRUCK_2_AXLE,PERCENT_TRUCK_3_AXLE,PERCENT_TRUCK_1_TRAIL,PERCENT_TRUCK_2_TRAIL,PERCENT_BUS,ROUTE_FROM_MEASURE,ROUTE_TO_MEASURE,FROM_JURISDICTION,LOC_COMP_DIRECTIONALITY_NAME,DATA_DATE"
Public Const ROUTE_FIELDS As String = "OBJECTID,RTE_NM,RTE_NBR,RTE_COMMON_NM,RTE_CATEGORY_NM,RTE_TYPE_NM,RTE_TYPE_MODIFIER_NM,RTE_DIRECTION_CD,RTE_SIGNED_DIRECTION_CD,RTE_PRIME_DIRECTION_CD,RTE_JURIS_PROPER_NM,RTE_MEASURE_SYSTEM_CD,LRM_CURRENCY_DT"
Public Const COUNTY_FIELDS As String = "OBJECTID,NAME,NAMELSAD,JURISTYPE,GEOID,JURIS_CODE,LASTUPDATE"

Public Const PAGE_SIZE As Long = 2000
Public Const MAX_LINESTRING_PTS As Long = 4000
Public Const LARGE_RESULT_WARNING As Long = 15000
Public Const SIGN_ASPECT As Double = 1.25

Public Const ITEM_LIBRARY As String = "VDOT_GIS_Data"
Public Const TOOL_ID As String = "VirginiaCountyLRS/1"
Public Const MP_LIBRARY As String = "VirginiaCountyLRS_v1"
Public Const MP_ITEM As String = "GeneratedElement"
Public Const MP_PROPERTIES As String = "ToolId,CountyId,CountyName,RouteId,Measure,Kind,SourceJSON,SourceVerticesJSON,AnchorJSON,RunId"
Public Const ROAD_LEVEL As String = "GIS_LRS_ROAD"
Public Const MARKER_LEVEL As String = "GIS_LRS_MILEPOST"
Public Const TICK_LEVEL As String = "GIS_LRS_MILEPOST_LEADER"
Public Const COUNTY_LEVEL As String = "GIS_LRS_MILEPOST_COUNTY"
Public Const COORD_LEVEL As String = "GIS_LRS_COORDINATES"
Public Const METRES_PER_FOOT As Double = 0.3048
Public Const MEASURE_EPS As Double = 0.00000001
Public Const REPROJECT_TOLERANCE_METRES As Double = 0.05

Public Const PI As Double = 3.14159265358979

' ---- route types (code, label) ---------------------------------------------
Public Function RouteTypeCodes() As Variant
    RouteTypeCodes = Array("IS", "US", "SR", "SC", "FR", "ST")
End Function

Public Function RouteTypeLabels() As Variant
    RouteTypeLabels = Array("Interstate", "US Route", "State Route", "Secondary", "Frontage", "Street")
End Function

' Speed-service route prefix -> functional-class RTE_NM type code
Public Function FcRouteCode(ByVal prefix As String) As String
    Select Case prefix
        Case "I": FcRouteCode = "IS"
        Case "US": FcRouteCode = "US"
        Case "VA": FcRouteCode = "SR"
        Case "SC": FcRouteCode = "SC"
        Case "FR": FcRouteCode = "FR"
    End Select
End Function

Public Function TypeOrder(ByVal t As String) As Long
    Select Case t
        Case "I": TypeOrder = 0
        Case "US": TypeOrder = 1
        Case "VA": TypeOrder = 2
        Case "SC": TypeOrder = 3
        Case Else: TypeOrder = 4
    End Select
End Function

' ---- speed ramp --------------------------------------------------------------
Public Function SpeedRgb(ByVal speed As Double) As Long
    If speed <= 15 Then
        SpeedRgb = RGB(46, 204, 113)
    ElseIf speed <= 25 Then
        SpeedRgb = RGB(39, 174, 96)
    ElseIf speed <= 35 Then
        SpeedRgb = RGB(163, 217, 119)
    ElseIf speed <= 45 Then
        SpeedRgb = RGB(241, 196, 15)
    ElseIf speed <= 55 Then
        SpeedRgb = RGB(243, 156, 18)
    ElseIf speed <= 65 Then
        SpeedRgb = RGB(231, 76, 60)
    Else
        SpeedRgb = RGB(155, 89, 182)
    End If
End Function

' ---- functional classes -------------------------------------------------------
Public Function FcIds() As Variant
    FcIds = Array(1, 2, 3, 4, 5, 6, 7, 11, 12, 13, 14, 15, 19)
End Function

Public Function FcExists(ByVal cid As Long) As Boolean
    Select Case cid
        Case 1 To 7, 11 To 15, 19: FcExists = True
    End Select
End Function

Public Function FcName(ByVal cid As Long) As String
    Select Case cid
        Case 1: FcName = "Interstate"
        Case 2: FcName = "Other Freeway / Expressway"
        Case 3: FcName = "Other Principal Arterial"
        Case 4: FcName = "Minor Arterial"
        Case 5: FcName = "Major Collector"
        Case 6: FcName = "Minor Collector"
        Case 7: FcName = "Local"
        Case 11: FcName = "Interstate Ramp"
        Case 12: FcName = "Freeway / Expressway Ramp"
        Case 13: FcName = "Principal Arterial Ramp"
        Case 14: FcName = "Minor Arterial Ramp"
        Case 15: FcName = "Collector / Local Ramp"
        Case Else: FcName = "Ramp (unclassified)"
    End Select
End Function

Public Function FcRgb(ByVal cid As Long) As Long
    Select Case cid
        Case 1: FcRgb = RGB(230, 57, 70)
        Case 2: FcRgb = RGB(247, 127, 0)
        Case 3: FcRgb = RGB(255, 196, 0)
        Case 4: FcRgb = RGB(176, 82, 201)
        Case 5: FcRgb = RGB(52, 140, 235)
        Case 6: FcRgb = RGB(46, 184, 114)
        Case 7: FcRgb = RGB(150, 160, 170)
        Case 11: FcRgb = RGB(241, 140, 148)
        Case 12: FcRgb = RGB(250, 179, 112)
        Case 13: FcRgb = RGB(255, 222, 122)
        Case 14: FcRgb = RGB(210, 160, 225)
        Case 15: FcRgb = RGB(150, 190, 235)
        Case Else: FcRgb = RGB(200, 200, 200)
    End Select
End Function

Public Function FcWeight(ByVal cid As Long) As Long
    Select Case cid
        Case 1: FcWeight = 7
        Case 2: FcWeight = 6
        Case 3: FcWeight = 5
        Case 4: FcWeight = 4
        Case 5: FcWeight = 3
        Case 6: FcWeight = 2
        Case 7: FcWeight = 1
        Case 11, 12: FcWeight = 3
        Case 13, 14: FcWeight = 2
        Case Else: FcWeight = 1
    End Select
End Function

Public Function FcStyle(ByVal cid As Long) As Long
    If cid >= 10 Then FcStyle = 2 Else FcStyle = 0
End Function

Public Function FcNameToId(ByVal s As String) As Long
    Select Case LCase$(Trim$(s))
        Case "interstate": FcNameToId = 1
        Case "other freeways and expressways": FcNameToId = 2
        Case "other principal arterial", "other pricipal arterial": FcNameToId = 3
        Case "minor arterial": FcNameToId = 4
        Case "major collector": FcNameToId = 5
        Case "minor collector": FcNameToId = 6
        Case "local": FcNameToId = 7
    End Select
End Function

' ---- traffic volume -----------------------------------------------------------
Public Function VolYears() As Variant
    VolYears = Array("2025", "2024", "Current")
End Function

Public Function VolUrl(ByVal year As String) As String
    Select Case year
        Case "2024": VolUrl = REST_ROOT & "VDOT_Traffic_Volume_2024/FeatureServer/0"
        Case "Current": VolUrl = REST_ROOT & "VDOT_Bidirectional_Traffic_Volume/FeatureServer/0"
        Case Else: VolUrl = REST_ROOT & "VDOT_Bidirectional_Traffic_Volume_2025/FeatureServer/0"
    End Select
End Function

' Class index for an ADT value (-1 = no count)
Public Function VolClass(ByVal adt As Double) As Long
    If adt <= 0 Then VolClass = -1: Exit Function
    If adt < 1000 Then
        VolClass = 0
    ElseIf adt < 5000 Then
        VolClass = 1
    ElseIf adt < 10000 Then
        VolClass = 2
    ElseIf adt < 20000 Then
        VolClass = 3
    ElseIf adt < 40000 Then
        VolClass = 4
    ElseIf adt < 80000 Then
        VolClass = 5
    Else
        VolClass = 6
    End If
End Function

Public Function VolLabel(ByVal ci As Long) As String
    Select Case ci
        Case 0: VolLabel = "< 1,000"
        Case 1: VolLabel = "1,000 - 5,000"
        Case 2: VolLabel = "5,000 - 10,000"
        Case 3: VolLabel = "10,000 - 20,000"
        Case 4: VolLabel = "20,000 - 40,000"
        Case 5: VolLabel = "40,000 - 80,000"
        Case 6: VolLabel = "80,000 +"
        Case Else: VolLabel = "No count"
    End Select
End Function

Public Function VolRgb(ByVal ci As Long) As Long
    Select Case ci
        Case 0: VolRgb = RGB(46, 184, 114)
        Case 1: VolRgb = RGB(163, 217, 119)
        Case 2: VolRgb = RGB(241, 196, 15)
        Case 3: VolRgb = RGB(247, 127, 0)
        Case 4: VolRgb = RGB(230, 57, 70)
        Case 5: VolRgb = RGB(190, 40, 130)
        Case 6: VolRgb = RGB(110, 60, 200)
        Case Else: VolRgb = RGB(150, 160, 170)
    End Select
End Function

Public Function VolWeight(ByVal ci As Long) As Long
    If ci < 0 Then VolWeight = 1 Else VolWeight = ci + 1
End Function

Public Function VolLevelName(ByVal ci As Long) As String
    Select Case ci
        Case 0: VolLevelName = "1_LT_1K"
        Case 1: VolLevelName = "2_1K_5K"
        Case 2: VolLevelName = "3_5K_10K"
        Case 3: VolLevelName = "4_10K_20K"
        Case 4: VolLevelName = "5_20K_40K"
        Case 5: VolLevelName = "6_40K_80K"
        Case 6: VolLevelName = "7_80K_PLUS"
        Case Else: VolLevelName = "0_NO_COUNT"
    End Select
End Function

' ---- Item Type schemas: "Property:Type" with S=string, I=integer, D=double ---
Public Function ItemSchema(ByVal itemName As String) As String
    Select Case itemName
        Case "VDOT_SpeedLimit"
            ItemSchema = "Feature:S,Route:S,Direction:S,CarSpeedLimit_MPH:I,TruckSpeedLimit_MPH:I,RouteType:S," & _
                         "SpeedZoneType:S,Authority:S,FromLocation:S,ToLocation:S,Jurisdiction:S,District:S," & _
                         "SourceObjectId:I,Source:S,PlottedUTC:S"
        Case "VDOT_FunctionalClass"
            ItemSchema = "Feature:S,Route:S,RouteId:S,FunctionalClassId:I,FunctionalClass:S,SourceDescription:S," & _
                         "JurisdictionNo:I,SourceObjectId:I,Source:S,PlottedUTC:S"
        Case "VDOT_TrafficVolume"
            ItemSchema = "Feature:S,Route:S,Direction:S,ADT:I,AAWDT:I,ADTQuality:S,VolumeClass:S,TruckPercent:D," & _
                         "FromMP:D,ToMP:D,Miles:D,FromLocation:S,ToLocation:S,Jurisdiction:S,DataYear:S,DataDate:S," & _
                         "SourceObjectId:I,Source:S,PlottedUTC:S"
    End Select
End Function

' ---- UI themes (same palettes as the Python tool) ------------------------------
Public Function ThemeColor(ByVal theme As String, ByVal key As String) As Long
    Dim hx As String
    If theme = "light" Then
        Select Case key
            Case "bg": hx = "#f3f5f9"
            Case "card": hx = "#ffffff"
            Case "cardhi": hx = "#f0f3f8"
            Case "border": hx = "#d8dde7"
            Case "text": hx = "#1b1f27"
            Case "muted": hx = "#5f6878"
            Case "accent": hx = "#2f6fec"
            Case "ok": hx = "#1e9e57"
            Case "warn": hx = "#c27c0e"
            Case "err": hx = "#d93c3c"
            Case "alt": hx = "#f7f9fc"
            Case "knob_off": hx = "#c3cad6"
            Case "prim_dis": hx = "#b9cdf5"
            Case "prim_dis_text": hx = "#f4f7ff"
            Case "chip_on": hx = "#e2ebfc"
            Case "seg_on": hx = "#dde7fb"
            Case "sel": hx = "#cfdcf9"
            Case "input": hx = "#ffffff"
            Case "danger_bg": hx = "#fbe5e5"
            Case Else: hx = "#ff00ff"
        End Select
    Else
        Select Case key
            Case "bg": hx = "#16181d"
            Case "card": hx = "#1f2229"
            Case "cardhi": hx = "#272b34"
            Case "border": hx = "#2f3440"
            Case "text": hx = "#e8eaef"
            Case "muted": hx = "#8b93a5"
            Case "accent": hx = "#4f8cff"
            Case "ok": hx = "#2ecc71"
            Case "warn": hx = "#f5a524"
            Case "err": hx = "#ff5d5d"
            Case "alt": hx = "#22262e"
            Case "knob_off": hx = "#3a3f4b"
            Case "prim_dis": hx = "#2c3d63"
            Case "prim_dis_text": hx = "#9fb3d9"
            Case "chip_on": hx = "#243552"
            Case "seg_on": hx = "#263a5c"
            Case "sel": hx = "#2c4677"
            Case "input": hx = "#272b34"
            Case "danger_bg": hx = "#3a2329"
            Case Else: hx = "#ff00ff"
        End Select
    End If
    ThemeColor = HexToRgb(hx)
End Function

Public Function HexToRgb(ByVal hx As String) As Long
    hx = Replace(Trim$(hx), "#", "")
    If Len(hx) <> 6 Then HexToRgb = -1: Exit Function
    On Error GoTo bad
    HexToRgb = RGB(CLng("&H" & Mid$(hx, 1, 2)), CLng("&H" & Mid$(hx, 3, 2)), CLng("&H" & Mid$(hx, 5, 2)))
    Exit Function
bad:
    HexToRgb = -1
End Function

Public Function IsHexColor(ByVal hx As String) As Boolean
    Dim i As Long, c As String
    If Len(hx) <> 7 Or Left$(hx, 1) <> "#" Then Exit Function
    For i = 2 To 7
        c = UCase$(Mid$(hx, i, 1))
        If InStr("0123456789ABCDEF", c) = 0 Then Exit Function
    Next
    IsHexColor = True
End Function
