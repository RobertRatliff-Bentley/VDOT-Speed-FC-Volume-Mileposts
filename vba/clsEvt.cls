VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsEvt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Routes events from runtime-created MSForms controls back to frmVDOT.OnEvt(key, event).
Option Explicit

Public WithEvents Lbl As MSForms.Label
Attribute Lbl.VB_VarHelpID = -1
Public WithEvents Cmb As MSForms.ComboBox
Attribute Cmb.VB_VarHelpID = -1
Public WithEvents Txt As MSForms.TextBox
Attribute Txt.VB_VarHelpID = -1
Public WithEvents Lst As MSForms.ListBox
Attribute Lst.VB_VarHelpID = -1
Public WithEvents Spn As MSForms.SpinButton
Attribute Spn.VB_VarHelpID = -1
Public WithEvents Img As MSForms.Image
Attribute Img.VB_VarHelpID = -1
Public Key As String
Public Owner As Object

Private Sub Fire(ByVal evt As String)
    If Owner Is Nothing Then Exit Sub
    Owner.OnEvt Key, evt
End Sub

Private Sub Lbl_Click()
    Fire "click"
End Sub

Private Sub Img_Click()
    Fire "click"
End Sub

Private Sub Cmb_Change()
    Fire "change"
End Sub

Private Sub Cmb_Click()
    Fire "click"
End Sub

Private Sub Cmb_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then Fire "enter"
End Sub

Private Sub Txt_Change()
    Fire "change"
End Sub

Private Sub Txt_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then Fire "enter"
End Sub

Private Sub Lst_Change()
    Fire "change"
End Sub

Private Sub Lst_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Fire "dblclick"
End Sub

Private Sub Spn_SpinUp()
    Fire "up"
End Sub

Private Sub Spn_SpinDown()
    Fire "down"
End Sub
