Attribute VB_Name = "VDOT_Speed_FC_Vol_MP"
' Entry point:  vba run [VDOT_SpeedLimits_FC_Volume_Mileposts]VDOT_Speed_FC_Vol_MP.Main
' Speed Limits, Functional Class, Traffic Volume & Mileposts - Created by Robert Ratliff
Option Explicit

Public gForm As Object

Public Sub Main()
    Dim f As frmVDOT
    On Error Resume Next
    If Not gForm Is Nothing Then
        gForm.Show vbModeless
        If Err.Number = 0 Then Exit Sub
        Err.Clear
        Set gForm = Nothing
    End If
    On Error GoTo 0
    Set f = New frmVDOT
    Set gForm = f
    f.Show vbModeless
    f.Startup
End Sub

' Called by the form when it closes.
Public Sub FormClosed()
    Set gForm = Nothing
End Sub
