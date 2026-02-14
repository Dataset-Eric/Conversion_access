VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmTerminalPaiement"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmTerminalPaiement
' Description : Gestion du terminal de paiement avec ajout
'               a la balance et suppression d'enregistrements
' Dependances : Form_frmLiqBalHisto, Requete BalanceAjout,
'               Form frmLiquideBalance
'=============================================================
Option Compare Database
Option Explicit

' Met a jour la date du ticket quand le champ recoit le focus
Private Sub DateTicket_GotFocus()
    majDateTicket
End Sub

' Procedure de mise a jour de la date du ticket (non implementee)
Private Sub majDateTicket()

End Sub

' Actualise la date du ticket lors du changement d'enregistrement
Private Sub Form_Current()
    majDateTicket
End Sub
' Execute la requete d'ajout a la balance et rafraichit l'historique
Private Sub btnAjout_Click()
On Error GoTo Err_btnAjout_Click

    Dim stDocName As String
    stDocName = "BalanceAjout"
    CurrentDb.Execute stDocName, dbFailOnError
    Form_frmLiqBalHisto.Requery
    
Exit_btnAjout_Click:
    Exit Sub

Err_btnAjout_Click:
    MsgBox Err.Description
    Resume Exit_btnAjout_Click
    
End Sub
' Supprime l'enregistrement selectionne
Private Sub BtnSupp_Click()
On Error GoTo Err_BtnSupp_Click

    DoCmd.RunCommand acCmdSelectRecord
    DoCmd.RunCommand acCmdDeleteRecord
    DoCmd.RunCommand acCmdUndo
    
Exit_BtnSupp_Click:
    Exit Sub

Err_BtnSupp_Click:
    MsgBox Err.Description
    Resume Exit_BtnSupp_Click
    
End Sub


' Ouvre le formulaire de balance des liquidites
Private Sub btnLiqBal_Click()
On Error GoTo Err_btnLiqBal_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmLiquideBalance"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnLiqBal_Click:
    Exit Sub

Err_btnLiqBal_Click:
    MsgBox Err.Description
    Resume Exit_btnLiqBal_Click
    
End Sub
