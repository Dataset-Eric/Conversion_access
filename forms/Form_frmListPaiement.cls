VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmListPaiement"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub btnOk_Click()
On Error GoTo Err_btnOk_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmPaiem"
    
    stLinkCriteria = "[id]=" & Me![Id]
    DoCmd.OpenForm stDocName, , , stLinkCriteria
    DoCmd.Close acForm, "frmListPaiement"

Exit_btnOk_Click:
    Exit Sub

Err_btnOk_Click:
    MsgBox Err.Description
    Resume Exit_btnOk_Click
    
End Sub

Private Sub Id_DblClick(Cancel As Integer)
    Call btnOk_Click
End Sub
Private Sub btnClose_Click()
On Error GoTo Err_btnClose_Click


    DoCmd.Close

Exit_btnClose_Click:
    Exit Sub

Err_btnClose_Click:
    MsgBox Err.Description
    Resume Exit_btnClose_Click
    
End Sub
