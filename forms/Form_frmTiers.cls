VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmTiers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub btnFermer_Click()
On Error GoTo Err_btnFermer_Click


    DoCmd.Close

Exit_btnFermer_Click:
    Exit Sub

Err_btnFermer_Click:
    MsgBox Err.Description
    Resume Exit_btnFermer_Click
    
End Sub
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

Private Sub cboCat_Click()
    On Error GoTo erreur
    Me.cboCat.Requery
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub cboCat_Enter()
On Error GoTo erreur
    Me.cboCat.Requery
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub CboGroupeTiers_GotFocus()
    Me.CboGroupeTiers.Requery
End Sub

Private Sub GrTiers_Click()
On Error GoTo Err_GrTiers_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmGroupeTiers"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_GrTiers_Click:
    Exit Sub

Err_GrTiers_Click:
    MsgBox Err.Description
    Resume Exit_GrTiers_Click
    
End Sub
