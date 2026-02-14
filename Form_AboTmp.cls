VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_AboTmp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub btnFiltre_Click()
On Error GoTo Err_btnFiltre_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "AboFiltre"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnFiltre_Click:
    Exit Sub

Err_btnFiltre_Click:
    MsgBox Err.Description
    Resume Exit_btnFiltre_Click
    
End Sub



Private Sub Ignorer_AfterUpdate()
    If Me.Dirty Then Me.Dirty = False
End Sub
