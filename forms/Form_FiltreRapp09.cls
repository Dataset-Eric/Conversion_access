VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FiltreRapp09"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : FiltreRapp09
' Description : Filtre pour les rapports Balance tiers et Groupe tiers CA
' Dependances : Rapports BalTiers, RappGroupeTiersCa
'=============================================================
Option Compare Database
Option Explicit


' Ouverture du rapport BalTiers en apercu
Private Sub BtnRapport_Click()
On Error GoTo Err_BtnRapport_Click

    Dim stDocName As String
    Dim filtre As String
    
    If Me.Dirty Then Me.Dirty = False
    stDocName = "BalTiers"
    DoCmd.OpenReport stDocName, acPreview, , filtre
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
' Ouverture du rapport RappGroupeTiersCa en apercu
Private Sub btnrapp_Click()
    On Error GoTo Err_btnrapp_Click

    Dim stDocName As String

    stDocName = "RappGroupeTiersCa"
    If Me.Dirty Then Me.Dirty = False
    DoCmd.OpenReport stDocName, acPreview

Exit_btnrapp_Click:
    Exit Sub

Err_btnrapp_Click:
    MsgBox Err.Description
    Resume Exit_btnrapp_Click
    
End Sub
