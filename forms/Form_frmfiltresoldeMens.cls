VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmfiltresoldeMens"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmfiltresoldeMens
' Description : Filtre pour les rapports de solde mensuel et total par tiers
' Dependances : Rapports rappSoldePaiem, TotalTiers, Fonction LireListe
'=============================================================
Option Compare Database
Option Explicit

' Fermeture du formulaire de filtre
Private Sub btnAnnuler_Click()
    DoCmd.Close
End Sub


' Ouverture du rapport de solde des paiements avec filtre sur les tiers selectionnes
Private Sub btnSoldePaiem_Click()
    Dim filtre As String
    If Me.Dirty Then Me.Dirty = False
    
    filtre = LireListe(Me.lstTiers) & ""
    
    If filtre <> "" Then
        DoCmd.OpenReport "rappSoldePaiem", acViewPreview, , "TiersId in (" & filtre & ")"
    Else
        DoCmd.OpenReport "rappSoldePaiem", acViewPreview
    End If
End Sub

' Ouverture du rapport Total par tiers avec filtre sur les tiers selectionnes
Private Sub BtnSoldeTiers_Click()
    Dim filtre As String
    If Me.Dirty Then Me.Dirty = False
    
    filtre = LireListe(Me.lstTiers) & ""
    
    If filtre <> "" Then
        DoCmd.OpenReport "TotalTiers", acViewPreview, , "TiersId in (" & filtre & ")"
    Else
        DoCmd.OpenReport "TotalTiers", acViewPreview
    End If
End Sub

' Rafraichissement de la liste des tiers apres changement de type
Private Sub cboType_AfterUpdate()
    Me.lstTiers.Requery
End Sub

