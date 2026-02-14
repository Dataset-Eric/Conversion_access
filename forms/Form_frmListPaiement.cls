VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmListPaiement"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmListPaiement
' Description : Liste des paiements avec ouverture du
'               formulaire de paiement au double-clic
' Dependances : Form frmPaiem
'=============================================================
Option Compare Database
Option Explicit

' Ouvre le formulaire de paiement pour l'enregistrement selectionne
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

' Double-clic sur l'identifiant : ouvre le formulaire de paiement
Private Sub Id_DblClick(Cancel As Integer)
    Call btnOk_Click
End Sub
' Ferme le formulaire de liste des paiements
Private Sub btnClose_Click()
On Error GoTo Err_btnClose_Click


    DoCmd.Close

Exit_btnClose_Click:
    Exit Sub

Err_btnClose_Click:
    MsgBox Err.Description
    Resume Exit_btnClose_Click
    
End Sub
