VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FiltreRapp11"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : FiltreRapp11
' Description : Filtre pour le rapport Groupe tiers CA sur 2 ans
' Dependances : Rapport RappGroupeTiersCa2An, Requetes rappGroupeTiersCaAn
'=============================================================
Option Compare Database
Option Explicit


' Ouverture du rapport Groupe tiers CA 2 ans avec execution des requetes preparatoires
Private Sub BtnRapport_Click()
On Error GoTo Err_BtnRapport_Click

    Dim stDocName As String
    Dim filtre As String
    stDocName = "RappGroupeTiersCa2An"
    
    If Me.Dirty Then Me.Dirty = False
    CurrentDb.Execute "rappGroupeTiersCaAnSupp", dbFailOnError
    CurrentDb.Execute "rappGroupeTiersCaAn1", dbFailOnError
    CurrentDb.Execute "rappGroupeTiersCaAn2", dbFailOnError
    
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
On Error GoTo erreur
    Me.txtDate1 = "01/01/" & Me.txtAnnee
    Me.txtDate2 = "31/12/" & Me.txtAnnee
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
