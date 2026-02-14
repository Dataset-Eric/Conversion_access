VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_MENU"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : MENU
' Description : Menu principal de l'application de gestion
'               Acces a tous les modules : ventes, achats, tiers,
'               articles, rapports, graphiques, caisse, etc.
' Dependances : Tous les formulaires et rapports de l'application
'=============================================================
Option Compare Database
Option Explicit

Public gTypeJou As String 'V, A, F pour le formulaire frmpieds
Public TypeTiers As String 'Filtre les clients ou les fournisseurs
Public nomRapport As String


' Ouvre le formulaire de gestion des abonnements
Private Sub btnAbo_Click()
    On Error GoTo erreur
    DoCmd.OpenForm "abonnement"
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Ouvre le formulaire des achats et ventes
Private Sub btnAchat_Click()
On Error GoTo Err_btnAchat_Click

    Dim stDocName As String
    Dim stLinkCriteria As String
    'Etat = AJOUTER
    'gTypeJou = "A"
    'TypeTiers = "typeTiers<>'C'"
    stDocName = "AchatsVentes"
    DoCmd.OpenForm stDocName, acNormal
    
Exit_btnAchat_Click:
    Exit Sub

Err_btnAchat_Click:
    MsgBox Err.Description
    Resume Exit_btnAchat_Click
    
End Sub

' Ouvre le formulaire de gestion des articles
Private Sub btnArticle_Click()
    On Error GoTo erreur
    
    DoCmd.OpenForm "frmArt"
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description & " " & Err.Description
    Resume Fin
End Sub

' Ouvre le formulaire de gestion des clients
Private Sub btnCli_Click()
    On Error GoTo erreur
    
    DoCmd.OpenForm "frmCli"
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description & " " & Err.Description
    Resume Fin
End Sub

' Ouvre le formulaire des coordonnees de la societe
Private Sub btnCoord_Click()
On Error GoTo erreur
    
    DoCmd.OpenForm "frmInfoSoc"
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description & " " & Err.Description
    Resume Fin
End Sub

' Ouvre le formulaire d'impression des etiquettes
Private Sub btnEtiquettes_Click()
    DoCmd.OpenForm "FrmEtiquettes", acNormal
End Sub

' Ouvre le formulaire des ventes
Private Sub btnFact_Click()
    On Error GoTo erreur
    
    DoCmd.OpenForm "frmventes"
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description & " " & Err.Description
    Resume Fin
End Sub

' Ouvre le formulaire des groupes de tiers
Private Sub btnGroupeTiers_Click()
    On Error GoTo erreur
    DoCmd.OpenForm "frmGroupeTiers", acNormal
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Ouvre le formulaire d'importation des donnees
Private Sub btnImport_Click()
    'DoCmd.TransferSpreadsheet acImport, acSpreadsheetTypeExcel5, "articleXls", "C:\Documents and Settings\Eric\Mes documents\DATASET\ProgGestion\articles.xls", True
    DoCmd.OpenForm "importation"
End Sub

' Ouvre le formulaire des journaux de factures
Private Sub btnJouFacture_Click()
    On Error GoTo erreur
    
    DoCmd.OpenForm "frmjou"
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description & " " & Err.Description
    Resume Fin
End Sub

' Ouvre le formulaire principal des paiements
Private Sub btnPaiement_Click()
    DoCmd.OpenForm "FINPRINC", acNormal
End Sub

' Ouvre le formulaire des ventes en mode ajout
Private Sub btnVentes_Click()
On Error GoTo Err_btnVentes_Click
    Etat = AJOUTER
    Dim stDocName As String
    gTypeJou = "V"
    TypeTiers = "TypeTiers='C'"
    stDocName = "frmPieds"
    DoCmd.OpenForm stDocName, , , , acFormAdd

Exit_btnVentes_Click:
    Exit Sub

Err_btnVentes_Click:
    MsgBox Err.Description
    Resume Exit_btnVentes_Click
    
End Sub


' Ouvre le filtre du rapport par categories
Private Sub btnCat_Click()
On Error GoTo Err_btnCat_Click

    Dim stDocName As String

    stDocName = "FiltreRapp03"
    DoCmd.OpenForm stDocName

Exit_btnCat_Click:
    Exit Sub

Err_btnCat_Click:
    MsgBox Err.Description
    Resume Exit_btnCat_Click
    
End Sub
' Ouvre le formulaire de gestion des categories
Private Sub btncategorie_Click()
On Error GoTo Err_btncategorie_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmCat"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btncategorie_Click:
    Exit Sub

Err_btncategorie_Click:
    MsgBox Err.Description
    Resume Exit_btncategorie_Click
    
End Sub

' Ouvre le formulaire de reouverture
Private Sub btnReport_Click()
    DoCmd.OpenForm "frmReouverture"
End Sub

' Ouvre les rapports de synthese par groupe de comptes
Private Sub btnResGroupe_Click()
    On Error GoTo erreur
    DoCmd.OpenReport "grpcptRapp", acViewPreview
    DoCmd.OpenReport "grpcptrappsynth", acViewPreview
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Ouvre le graphique en baton par groupe de tiers
Private Sub btnResultFinBaton_Click()
    DoCmd.OpenForm "frmGraphGroupeTiers2", acNormal
End Sub

' Ouvre le filtre de solde mensuel des paiements
Private Sub btnSoldePaiem_Click()
    DoCmd.OpenForm "frmfiltresoldeMens", acNormal
End Sub

' Ouvre le formulaire de selection du type de tiers
Private Sub btnTiers_Click()
On Error GoTo Err_btnTiers_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "typeTiers"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnTiers_Click:
    Exit Sub

Err_btnTiers_Click:
    MsgBox Err.Description
    Resume Exit_btnTiers_Click
    
End Sub
' Ouvre le formulaire de recherche
Private Sub btnRech_Click()
On Error GoTo Err_btnRech_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmRech"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnRech_Click:
    Exit Sub

Err_btnRech_Click:
    MsgBox Err.Description
    Resume Exit_btnRech_Click
    
End Sub
' Ouvre le filtre du rapport total par tiers
Private Sub btnTotalTiers_Click()
On Error GoTo Err_btnTotalTiers_Click

    Dim stDocName As String

    stDocName = "filtreRapp02"
    DoCmd.OpenForm stDocName

Exit_btnTotalTiers_Click:
    Exit Sub

Err_btnTotalTiers_Click:
    MsgBox Err.Description
    Resume Exit_btnTotalTiers_Click
    
End Sub
' Ouvre la liste des paiements
Private Sub btnRechPaiem_Click()
On Error GoTo Err_btnRechPaiem_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmListPaiement"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnRechPaiem_Click:
    Exit Sub

Err_btnRechPaiem_Click:
    MsgBox Err.Description
    Resume Exit_btnRechPaiem_Click
    
End Sub
' Ouvre le filtre du rapport historique des paiements
Private Sub btnHistPaiem_Click()
On Error GoTo Err_btnHistPaiem_Click

    Dim stDocName As String

    stDocName = "FiltreRapp04"
    DoCmd.OpenForm stDocName

Exit_btnHistPaiem_Click:
    Exit Sub

Err_btnHistPaiem_Click:
    MsgBox Err.Description
    Resume Exit_btnHistPaiem_Click
    
End Sub
' Ouvre le filtre de synthese par tiers
Private Sub btnSynthTiers_Click()
On Error GoTo Err_btnSynthTiers_Click

    DoCmd.OpenForm "frmfiltresoldeMens", acNormal

Exit_btnSynthTiers_Click:
    Exit Sub

Err_btnSynthTiers_Click:
    MsgBox Err.Description
    Resume Exit_btnSynthTiers_Click
    
End Sub
' Ouvre le filtre du rapport journal des factures
Private Sub btnJouFact_Click()
On Error GoTo Err_btnJouFact_Click

    Dim stDocName As String

    stDocName = "FiltreRapp01"
    DoCmd.OpenForm stDocName

Exit_btnJouFact_Click:
    Exit Sub

Err_btnJouFact_Click:
    MsgBox Err.Description
    Resume Exit_btnJouFact_Click
    
End Sub
' Ouvre le filtre du rapport historique par tiers
Private Sub btnHistoTiers_Click()
On Error GoTo Err_btnHistoTiers_Click

    Dim stDocName As String

    stDocName = "FiltreRapp05"
    DoCmd.OpenForm stDocName

Exit_btnHistoTiers_Click:
    Exit Sub

Err_btnHistoTiers_Click:
    MsgBox Err.Description
    Resume Exit_btnHistoTiers_Click
    
End Sub
' Ouvre le formulaire des journaux
Private Sub btnJou_Click()
On Error GoTo Err_btnJou_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "Journal"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnJou_Click:
    Exit Sub

Err_btnJou_Click:
    MsgBox Err.Description
    Resume Exit_btnJou_Click
    
End Sub
' Ouvre le formulaire des types de paiement
Private Sub btnTypePaiem_Click()
On Error GoTo Err_btnTypePaiem_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "TypePaiem"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnTypePaiem_Click:
    Exit Sub

Err_btnTypePaiem_Click:
    MsgBox Err.Description
    Resume Exit_btnTypePaiem_Click
    
End Sub
' Ouvre le formulaire de selection de date
Private Sub btndate_Click()
On Error GoTo Err_btndate_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "Date"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btndate_Click:
    Exit Sub

Err_btndate_Click:
    MsgBox Err.Description
    Resume Exit_btndate_Click
    
End Sub
' Ouvre le formulaire de controle de caisse
Private Sub btnCaisse_Click()
On Error GoTo Err_btnCaisse_Click

    Dim stDocName As String
    Dim stLinkCriteria As String
    nomRapport = "Historique caisse"
    stDocName = "frmDateCaisse"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnCaisse_Click:
    Exit Sub

Err_btnCaisse_Click:
    MsgBox Err.Description
    Resume Exit_btnCaisse_Click
    
End Sub

' Commande non implementee
Private Sub Commande42_Click()

End Sub

' Ouvre le formulaire des etiquettes
Private Sub Commande44_Click()
    DoCmd.OpenForm "frmEtiquettes"
End Sub

' Ouvre le graphique par tiers
Private Sub Commande46_Click()
    DoCmd.OpenForm "frmGraphTiers"
End Sub

' Ouvre le graphique par groupe de tiers
Private Sub Commande66_Click()
    DoCmd.OpenForm "frmGraphGroupeTiers", acNormal
End Sub

' Execute la requete de verification des annees de paiement
Private Sub Verif_annee_paiem_Click()
    DoCmd.OpenQuery "Verif_annee_paiem"
End Sub

' Restaure la fenetre a l'affichage de l'enregistrement courant
Private Sub Form_Current()
    DoCmd.Restore
End Sub

' Initialise la variable nomRapport au chargement
Private Sub Form_Load()
    nomRapport = ""
End Sub
' Ouvre le formulaire d'historique des tiers
Private Sub btnConsTiers_Click()
On Error GoTo Err_btnConsTiers_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmHistoTiers"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnConsTiers_Click:
    Exit Sub

Err_btnConsTiers_Click:
    MsgBox Err.Description
    Resume Exit_btnConsTiers_Click
    
End Sub
' Ouvre le formulaire de consultation des categories
Private Sub btnConsCat_Click()
On Error GoTo Err_btnConsCat_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "Cat"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnConsCat_Click:
    Exit Sub

Err_btnConsCat_Click:
    MsgBox Err.Description
    Resume Exit_btnConsCat_Click
    
End Sub
' Ouvre le formulaire des totaux par categorie et par mois
Private Sub btnTotCatMois_Click()
On Error GoTo Err_btnTotCatMois_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "CompteMois"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnTotCatMois_Click:
    Exit Sub

Err_btnTotCatMois_Click:
    MsgBox Err.Description
    Resume Exit_btnTotCatMois_Click
    
End Sub
' Ouvre le rapport des comptes par mois en apercu
Private Sub btnCatMois_Click()
On Error GoTo Err_btnCatMois_Click

    Dim stDocName As String

    stDocName = "CompteMois"
    DoCmd.OpenReport stDocName, acPreview

Exit_btnCatMois_Click:
    Exit Sub

Err_btnCatMois_Click:
    MsgBox Err.Description
    Resume Exit_btnCatMois_Click
    
End Sub
' Ouvre le graphique des comptes par mois
Private Sub btnGraphCpte_Click()
On Error GoTo Err_btnGraphCpte_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "CompteMoisGraph"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnGraphCpte_Click:
    Exit Sub

Err_btnGraphCpte_Click:
    MsgBox Err.Description
    Resume Exit_btnGraphCpte_Click
    
End Sub
' Ouvre le graphique en pourcentage du chiffre d'affaires
Private Sub btnGraphCa_Click()
On Error GoTo Err_btnGraphCa_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "Graph_pourc"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnGraphCa_Click:
    Exit Sub

Err_btnGraphCa_Click:
    MsgBox Err.Description
    Resume Exit_btnGraphCa_Click
    
End Sub
' Ouvre le formulaire de consultation des groupes
Private Sub btnGraphGroupe_Click()
On Error GoTo Err_btnGraphGroupe_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmConsGroupePrinc"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnGraphGroupe_Click:
    Exit Sub

Err_btnGraphGroupe_Click:
    MsgBox Err.Description
    Resume Exit_btnGraphGroupe_Click
    
End Sub
' Ouvre le formulaire des groupes de comptes
Private Sub btnGroupeCat_Click()
On Error GoTo Err_btnGroupeCat_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmGroupeCompte"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnGroupeCat_Click:
    Exit Sub

Err_btnGroupeCat_Click:
    MsgBox Err.Description
    Resume Exit_btnGroupeCat_Click
    
End Sub
' Ouvre le formulaire de balance agee
Private Sub btnBalAgee_Click()
On Error GoTo Err_btnBalAgee_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmBalAgee"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnBalAgee_Click:
    Exit Sub

Err_btnBalAgee_Click:
    MsgBox Err.Description
    Resume Exit_btnBalAgee_Click
    
End Sub
' Ouvre le formulaire de parametrage de la facturation automatique
Private Sub btnFactAuto_Click()
On Error GoTo Err_btnFactAuto_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmParamFactAuto"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnFactAuto_Click:
    Exit Sub

Err_btnFactAuto_Click:
    MsgBox Err.Description
    Resume Exit_btnFactAuto_Click
    
End Sub
' Ouvre le listing TVA
Private Sub btnListing_Click()
On Error GoTo Err_btnListing_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "Listing_Tva"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnListing_Click:
    Exit Sub

Err_btnListing_Click:
    MsgBox Err.Description
    Resume Exit_btnListing_Click
    
End Sub
' Ouvre le filtre du rapport par groupe de tiers
Private Sub btnResGrpTiers_Click()
On Error GoTo Err_btnResGrpTiers_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "FiltreRapp09"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnResGrpTiers_Click:
    Exit Sub

Err_btnResGrpTiers_Click:
    MsgBox Err.Description
    Resume Exit_btnResGrpTiers_Click
    
End Sub
' Ouvre le filtre du rapport resultat par groupe de tiers (doublon)
Private Sub btnResGroupeTiers_Click()
On Error GoTo Err_btnResGroupeTiers_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "FiltreRapp09"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnResGroupeTiers_Click:
    Exit Sub

Err_btnResGroupeTiers_Click:
    MsgBox Err.Description
    Resume Exit_btnResGroupeTiers_Click
    
End Sub
' Ouvre le formulaire de lettrage VCS
Private Sub btnVcs_Click()
On Error GoTo Err_btnVcs_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmLettrageVcs"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnVcs_Click:
    Exit Sub

Err_btnVcs_Click:
    MsgBox Err.Description
    Resume Exit_btnVcs_Click
    
End Sub
' Ouvre le filtre du rapport recettes/depenses
Private Sub btnRecDep_Click()
On Error GoTo Err_btnRecDep_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "FiltreRapp10"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnRecDep_Click:
    Exit Sub

Err_btnRecDep_Click:
    MsgBox Err.Description
    Resume Exit_btnRecDep_Click
    
End Sub
' Ouvre le formulaire de controle de caisse (balance liquidites)
Private Sub btnMnuControleCaisse_Click()
On Error GoTo Err_btnMnuControleCaisse_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmLiqBal"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnMnuControleCaisse_Click:
    Exit Sub

Err_btnMnuControleCaisse_Click:
    MsgBox Err.Description
    Resume Exit_btnMnuControleCaisse_Click
    
End Sub
