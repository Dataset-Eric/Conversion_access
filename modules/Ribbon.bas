Attribute VB_Name = "Ribbon"
Option Compare Database
Option Explicit

Public Function LoadRibbon()
    On Error GoTo erreur
    Dim strXML As String
    Dim oFso As New FileSystemObject
    Dim oFtxt As TextStream

    'Charge le fichier XML en m�moire
    Set oFtxt = oFso.OpenTextFile(CurrentProject.Path & "\menu.xml", ForReading)
    'R�cup�re le contenu
    strXML = oFtxt.ReadAll
    oFtxt.Close
    'Charge le rubban personnalis� correspondant
    Application.LoadCustomUI "rubanperso", strXML

Fin:
    Set oFtxt = Nothing
    Set oFso = Nothing
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function


Public Sub ouvrirForm(ByVal nomForm As String)

On Error GoTo erreur
    DoCmd.OpenForm nomForm

Fin:
    Exit Sub

erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Public Sub cat_action(ByVal control As IRibbonControl)
    ouvrirForm "frmCat"
End Sub

Public Sub grpCat_action(ByVal control As IRibbonControl)
    
End Sub

Public Sub ouvrirForm_action(ByVal control As IRibbonControl)
   
    Select Case control.Id
        Case "Cat"
            ouvrirForm "frmCat"
        Case "tiers"
            ouvrirForm "typeTiers"
        Case "art"
            ouvrirForm "frmArt"
        Case "client"
            ouvrirForm "frmCli"
        Case "facture"
            ouvrirForm "AchatsVentes"
        Case "paiement"
            ouvrirForm "finPrinc"
        Case "controleCaisse"
            ouvrirForm "frmLiqBal"
        Case "date"
            ouvrirForm "Date"
        Case "formTiers"
            ouvrirForm "frmHistoTiers"
        Case "formCat"
            ouvrirForm "Cat"
        Case "formCatMois"
            ouvrirForm "CompteMois"
        Case "formFactCa"
            ouvrirForm "frmConsGroupePrinc"
        Case "formEch"
            ouvrirForm "frmBalAgee"
        Case "formFactAuto"
            ouvrirForm "frmParamFactAuto"
        Case "listingTva"
            ouvrirForm "Listing_Tva"
        Case "factureVente"
            ouvrirForm "frmventes"
        
        'Graphiques
        Case "graphCatMois"
            ouvrirForm "CompteMoisGraph"
        Case "graphPourcCA"
            ouvrirForm "Graph_pourc"
        Case "graphTiers"
            ouvrirForm "frmGraphTiers"
        Case "graphResultat"
            ouvrirForm "frmGraphGroupeTiers"
        Case "graphTiers2"
            ouvrirForm "frmGraphGroupeTiers2"
        Case "menu"
            ouvrirForm "menu"
        Case "graphGroupeTiers"
            ouvrirForm "graphGroupeTiers"
        
        'Rapports
        Case "resTiers"
            ouvrirForm "filtreRapp02"
        Case "resCat"
            ouvrirForm "FiltreRapp03"
        Case "histTiers"
            ouvrirForm "FiltreRapp05"
        Case "resCa"
            ouvrirForm "FiltreRapp09"
        Case "resCa2An"
            ouvrirForm "FiltreRapp11"
        Case "resRecDep"
            ouvrirForm "FiltreRapp10"
        Case "soldeTiers"
            ouvrirForm "frmfiltresoldeMens"
        Case "soldePaiem"
            ouvrirForm "frmfiltresoldeMens"
        Case "resMens"
            resultatMens
        Case "listeFact"
            ouvrirForm "FiltreRapp01"
        Case "listePaiem"
            ouvrirForm "FiltreRapp04"
        Case "grpCptRapp"
                DoCmd.OpenReport "grpcptRapp", acViewPreview
                DoCmd.OpenReport "grpcptrappsynth", acViewPreview
            
        'param�tres
        Case "grpCat"
            ouvrirForm "frmGroupeCompte"
        Case "grpTiers"
            ouvrirForm "frmGroupeTiers"
        Case "jou"
            ouvrirForm "Journal"
        Case "jouVente"
            ouvrirForm "frmjou"
        Case "typePaiem"
            ouvrirForm "TypePaiem"
        Case "coord"
            ouvrirForm "frmInfoSoc"
        
        'outils
        Case "verifPaiem"
            ouvrirForm "Verif_annee_paiem"
        Case "reouv"
            ouvrirForm "frmReouverture"
        Case "factAuto"
            ouvrirForm "frmParamFactAuto"
        Case "lettrageVCS"
            ouvrirForm "frmLettrageVcs"
        Case "liaisonAuto"
            Call Liaison
    End Select
End Sub

Private Sub resultatMens()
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

