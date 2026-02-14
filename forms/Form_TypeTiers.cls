VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_TypeTiers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub btnPrec_Click()
On Error GoTo Err_btnPrec_Click


    DoCmd.GoToRecord , , acPrevious

Exit_btnPrec_Click:
    Exit Sub

Err_btnPrec_Click:
    MsgBox Err.Description
    Resume Exit_btnPrec_Click
    
End Sub
Private Sub btnSuivant_Click()
On Error GoTo Err_btnSuivant_Click


    DoCmd.GoToRecord , , acNext

Exit_btnSuivant_Click:
    Exit Sub

Err_btnSuivant_Click:
    MsgBox Err.Description
    Resume Exit_btnSuivant_Click
    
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
