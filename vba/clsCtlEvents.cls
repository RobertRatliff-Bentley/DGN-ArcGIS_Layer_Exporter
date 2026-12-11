VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCtlEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' Event sink for controls that frmExporter creates at run time.
Option Explicit

Public WithEvents Btn As MSForms.CommandButton
Attribute Btn.VB_VarHelpID = -1
Public WithEvents Cmb As MSForms.ComboBox
Attribute Cmb.VB_VarHelpID = -1
Public WithEvents Chk As MSForms.CheckBox
Attribute Chk.VB_VarHelpID = -1
Public WithEvents Txt As MSForms.TextBox
Attribute Txt.VB_VarHelpID = -1
Public Owner As Object
Public Key As String

Private Sub Btn_Click()
    Owner.OnCommand Key
End Sub

Private Sub Btn_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Owner.OnHover Key
End Sub

Private Sub Cmb_Change()
    Owner.OnChange Key
End Sub

Private Sub Chk_Click()
    Owner.OnChange Key
End Sub

Private Sub Txt_Change()
    Owner.OnChange Key
End Sub
