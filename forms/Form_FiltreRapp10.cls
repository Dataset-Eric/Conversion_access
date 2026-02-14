VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FiltreRapp10"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : FiltreRapp10
' Description : Filtre pour le rapport Groupe par tiers
' Dependances : Rapport rappGroupeTiers
'=============================================================
Option Compare Database
Option Explicit


' Ouverture du rapport rappGroupeTiers en apercu
Private Sub BtnRapport_Click()
On Error GoTo Err_BtnRapport_Click

    Dim stDocName As String
    Dim filtre As String
    
    If Me.Dirty Then Me.Dirty = False
    stDocName = "rappGroupeTiers"
    DoCmd.OpenReport stDocName, acPreview
    DoCmd.Maximize
Exit_BtnRapport_Click:
    Exit Sub

Err_BtnRapport_Click:
    MsgBox Err.Description
    Resume Exit_BtnRapport_Click
    
End Sub

' Calcul automatique des dates de debut et fin selon l'annee saisie
Private Sub txtAnnee_AfterUpdate()
    Me.txtDate1 = "01/01/" & Me.txtAnnee
    Me.txtDate2 = "31/12/" & Me.txtAnnee
End Sub
