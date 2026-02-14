VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FrmLiqBalJour"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_FrmLiqBalJour
' Description : Sous-formulaire journalier de liquidités et
'               balance, gérant la date et l'actualisation
' Dépendances : Form_frmLiqBal et ses sous-formulaires
'               (historique, terminal, comptage, contrôle)
'=============================================================
Option Compare Database
Option Explicit

' Vérifie que la date du ticket est renseignée lors de la perte de focus
Private Sub DateTicket_LostFocus()
    If IsNull(Me.DateTicket) Then
        Me.DateTicket.SetFocus
    End If
End Sub
' Actualise tous les sous-formulaires de liquidités et balance
Public Sub requeryFrm()
        Form_frmLiqBal.frmLiqBalHisto.Requery
        Form_frmLiqBal.frmTerminalPaiement.Requery
        Form_frmLiqBal.frmBalanceCredit.Requery
        Form_frmLiqBal.frmComptage1.Requery
        Form_frmLiqBal.frmControlCaisse.Requery
        Form_frmLiqBal.frmControlCaisseSynth.Requery
        Form_frmLiqBal.frmMvtReserve.Requery
        Form_frmLiqBal.frmComptageReserve.Requery
        Form_frmLiqBal.frmComptageFondCaisse.Requery
End Sub
' Actualise les sous-formulaires lors du changement d'enregistrement
Private Sub Form_Current()
    Dim ParentDocName As String

    On Error Resume Next
    ParentDocName = Me.Parent.Name

    If Err <> 0 Then
        GoTo Form_Current_Exit
    Else
        On Error GoTo Form_Current_Err
        requeryFrm
    End If
    
    
Form_Current_Exit:
    Exit Sub

Form_Current_Err:
    MsgBox Err.Description
    Resume Form_Current_Exit
End Sub

' Avertit l'utilisateur si la date est manquante lors de la perte de focus
Private Sub Form_LostFocus()
    If IsNull(Me.DateTicket) Then
        MsgBox "Attention, la date doit être remplie"
        Me.SetFocus
    End If
End Sub
