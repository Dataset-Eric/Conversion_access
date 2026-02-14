VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmControlCaiss"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub btnOuvrirCaiss_Click()
On Error GoTo Err_btnOuvrirCaiss_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "FinPrinc"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnOuvrirCaiss_Click:
    Exit Sub

Err_btnOuvrirCaiss_Click:
    MsgBox Err.Description
    Resume Exit_btnOuvrirCaiss_Click
    
End Sub
