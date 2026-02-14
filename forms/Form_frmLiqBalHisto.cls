VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmLiqBalHisto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmLiqBalHisto
' Description : Historique des liquidites et balances
'               Ajout, suppression et consultation des tickets
' Dependances : requete BalanceAjout, formulaire frmLiquideBalance
'=============================================================
Option Compare Database
Option Explicit

' Mettre a jour la date du ticket lors de la prise de focus
Private Sub DateTicket_GotFocus()
    majDateTicket
End Sub

' Mettre a jour la date du ticket (non implemente)
Private Sub majDateTicket()

End Sub

' Rafraichir la date du ticket lors du changement d'enregistrement
Private Sub Form_Current()
    majDateTicket
End Sub
' Executer la requete d'ajout de balance et rafraichir le formulaire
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
' Supprimer l'enregistrement selectionne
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


' Ouvrir le formulaire de liquidites et balance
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
