VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_ListPieds"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub btnClose_Click()
On Error GoTo Err_btnClose_Click

    DoCmd.Close

Exit_btnClose_Click:
    Exit Sub

Err_btnClose_Click:
    MsgBox Err.Description
    Resume Exit_btnClose_Click
    
End Sub

Private Sub btnOk_Click()
    On Error GoTo erreur
    Dim fPiece As String
    Etat = EDITER
    fPiece = "piece=" & Me.Piece & " and journal='" & Me.JOURNAL & "'"
    'Forms!frmmenu.gTypeJou = Me.TypeJou
    DoCmd.OpenForm "frmPieds", acNormal, , fPiece
    DoCmd.Close acForm, "frmRech"
    DoCmd.Close acForm, "ListPieds"
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub Nom_DblClick(Cancel As Integer)
    Call btnOk_Click
End Sub
