VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FiltreRapp05"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : FiltreRapp05
' Description : Filtre pour le rapport Historique des tiers
' Dependances : Rapport HistoTiers, Fonction LireListe
'=============================================================
Option Compare Database
Option Explicit


' Ouverture du rapport HistoTiers avec filtres par annee, type et selection de tiers
Private Sub BtnRapport_Click()
On Error GoTo Err_BtnRapport_Click

    Dim stDocName As String
    Dim filtre As String
    Dim Selection As String
    
    If Not IsNull(Me.txtAnnee) Then
        filtre = "Annee=" & Me.txtAnnee & " and "
    End If
    
    If Not IsNull(Me.cboTypeTiers) Then
        filtre = filtre & " TypeTiers='" & Me.cboTypeTiers & "' and "
    End If
    
    Selection = LireListe(Me.lstTiers) & ""
    
    If Selection <> "" Then
        filtre = filtre & " TiersId in (" & Selection & ")"
    Else
        'on enlève le "and" à la fin du filtre
        If Len(filtre) >= 4 Then
            filtre = Left(filtre, Len(filtre) - 4)
        End If
    End If
        
    If Me.Dirty Then Me.Dirty = False
    
    stDocName = "HistoTiers"
    DoCmd.OpenReport stDocName, acPreview, , filtre
    DoCmd.Maximize
    
Exit_BtnRapport_Click:
    Exit Sub

Err_BtnRapport_Click:
    MsgBox Err.Description
    Resume Exit_BtnRapport_Click
    
End Sub

' Rafraichissement de la liste des tiers apres changement de type
Private Sub cboTypeTiers_AfterUpdate()
    On Error GoTo erreur
    Dim ssql As String
    Me.lstTiers.Requery
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Exit Sub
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
    Exit Sub
End Sub
