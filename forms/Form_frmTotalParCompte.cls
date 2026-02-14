VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmTotalParCompte"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub btnCat_Click()
On Error GoTo Err_btnCat_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmCat"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnCat_Click:
    Exit Sub

Err_btnCat_Click:
    MsgBox Err.Description
    Resume Exit_btnCat_Click
    
End Sub

Private Sub Cpte_Click()
    DoCmd.OpenForm "Cat", , , "cpte='" & Me.Cpte & "'"
End Sub
