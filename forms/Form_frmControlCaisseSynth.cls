VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmControlCaisseSynth"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmControlCaisseSynth
' Description : Synth�se et contr�le de caisse
'               G�re les ventes comptoir, les �carts de caisse,
'               les virements internes (caisse/r�serve)
' D�pendances : FrmLiqBalJour, frmFinPrinc, tables PaiemExt/PaiemDet/Tiers
'=============================================================
Option Compare Database
Option Explicit







' Actualise les donnees du formulaire de liquidites
Private Sub btnActualiser_Click()
On Error GoTo Err_btnActualiser_Click

    Form_FrmLiqBalJour.requeryFrm
    

Exit_btnActualiser_Click:
    Exit Sub

Err_btnActualiser_Click:
    MsgBox Err.Description
    Resume Exit_btnActualiser_Click
    
End Sub

' Cree ou recupere l'extrait de paiement pour un journal et une date donnes
Private Function SauverExt(ByVal Jou As String, ByVal datecaisse As Date) As Double
    On Error GoTo erreur
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "select * from paiemExt where idjou='" & EchapperSQL(Jou) & "' and dateExtrait =" & FormatDateSQL(datecaisse)

    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenDynaset)

    If rst.EOF Then
        rst.AddNew
        rst!Extrait = NouvelExt(Jou)
        rst!IdJou = Jou
        rst!DateExtrait = datecaisse
        rst!Annee = Year(datecaisse)
        rst.Update
    End If

    SauverExt = rst!Id

Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function

' Calcule le prochain numero d'extrait pour un journal donne
Private Function NouvelExt(ByVal Jou As String) As Long
    On Error GoTo erreur
    Dim rst As DAO.Recordset
    Dim ssql As String

    ssql = "select id, extrait from paiemExt where idjou='" & EchapperSQL(Jou) & "' order by ID desC"
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)

    If Not rst.EOF Then
        rst.MoveFirst
        NouvelExt = Nz(rst!Extrait, 0) + 1
    Else
        NouvelExt = 1
    End If

Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function

' Comptabilise le total des ventes comptoir dans la caisse
Private Sub btnGenVenteComptoir_Click()
    On Error GoTo erreur
    Dim IdExt As Long
    
    If Not IsNull(Me.T1) And Me.T1 <> "0" And IsNumeric(Me.T1) Then
    
        If MsgBox("Voulez-vous comptabiliser une vente comptoir de " & Me.T1 & " ?", vbYesNo) = vbYes Then
            IdExt = SauverExt(JOU_CAISSE, Me.DateSynth)
            EcrCaisse IdExt, Me.DateSynth, TIERS_COMPTOIR, Me.T1, ""
            MsgBox "Le montant total des ventes comptoir a �t� ajout� � la caisse "
            
            If IsObjectLoaded("frmFin", acForm) Then
                Forms!finprinc!FinDet.Requery
            End If
            
        End If
    End If
    
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Comptabilise l'ecart de caisse
Private Sub btnGenEcartCaisse_click()
    AjoutEcart JOU_CAISSE, Me.T3
End Sub

' Comptabilise l'ecart de reserve
Private Sub btnGenEcartRes_click()
    AjoutEcart "RES", Me.ecartRes
End Sub

' Enregistre un ecart (positif ou negatif) dans le journal specifie
Private Sub AjoutEcart(ByVal Jou As String, ByVal ctrlEcart As control)
    Dim IdExt As Long
    Dim ecart As Double
    
    On Error GoTo erreur
   
    If Not IsNull(ctrlEcart.Value) And ctrlEcart.Value <> "0" Then
        ecart = CDbl(ctrlEcart.Value)
        
        If MsgBox("Voulez-vous comptabiliser l'�cart de " & ecart & " ?", vbYesNo) = vbYes Then
            IdExt = SauverExt(Jou, Me.DateSynth)
            
            If ecart > 0 Then
                EcrCaisse IdExt, Me.DateSynth, TIERS_ECART_POS, ecart, ""
            Else
                EcrCaisse IdExt, Me.DateSynth, TIERS_ECART_NEG, ecart, ""
            End If
            
            If IsObjectLoaded("frmFinPrinc", acForm) Then
                If Me.Dirty Then Me.Dirty = False
                Forms!finprinc!FinDet.Requery
            End If
        
            'DoCmd.RunCommand acCmdSaveRecord
            Form_FrmLiqBalJour.requeryFrm
        End If
    Else
        MsgBox "Il n'y a pas d'�cart � comptabiliser"
    End If
    
    
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin

End Sub
' Enregistre un virement interne entre caisse et reserve
Private Sub btnVI_Click()
On Error GoTo Err_btnVI_Click
    Dim lReserve As Double
    Dim IdExt As Long
   
   If IsNull(Me.txtReserve) Or Me.txtReserve = 0 Then
        MsgBox "Le montant du transfert en r�serve est nul"
        Exit Sub
   End If
   
   
    If MsgBox("Voulez-vous comptabiliser un mouvement en r�serve de " & Me.txtReserve & " ?", vbYesNo) = vbYes Then
        
        If Me.txtReserve > 0 Then
            lReserve = CDbl(Me.txtReserve) * -1
        Else
            lReserve = CDbl(Me.txtReserve)
        End If
        
        IdExt = SauverExt(JOU_CAISSE, Me.DateSynth)
        EcrCaisse IdExt, Me.DateSynth, TIERS_VIREMENT, lReserve, "CR"
        IdExt = SauverExt("RES", Me.DateSynth)
        EcrCaisse IdExt, Me.DateSynth, TIERS_VIREMENT, lReserve * -1, "CR"
        MsgBox "Le transfert vers la r�serve a �t� enregistr� en caisse et en reserve"
        'Me.txtReserve = 0
        Form_FrmLiqBalJour.requeryFrm
    End If
    

Exit_btnVI_Click:
    Exit Sub

Err_btnVI_Click:
    MsgBox Err.Description
    Resume Exit_btnVI_Click
    
End Sub

' Ecrit un mouvement de caisse dans PaiemDet pour un extrait et un tiers donnes
Private Sub EcrCaisse(ByVal IdExt As Long, ByVal DateTicket As Date, ByVal CompteTiers As String, ByVal Montant As Double, ByVal CodeVi As String)
    On Error GoTo erreur
    Dim ssql As String
    Dim rstPaiemDet As DAO.Recordset
    Dim rstTiers As DAO.Recordset
    Dim IdTiers As Long

    'Teste l'existance du tiers
    ssql = "select id from Tiers where ref='" & EchapperSQL(CompteTiers) & "'"
    Set rstTiers = CurrentDb.OpenRecordset(ssql, dbOpenDynaset)

    'Tester l'existence du compte tiers et r�cup�rer son id
    If rstTiers.EOF Then
        MsgBox "Le compte tiers " & CompteTiers & " n'existe pas veuillez l'ajouter"
        GoTo Fin
    Else
        IdTiers = rstTiers!Id
    End If

    'Tester si compte tiers est un VI et que le code VI est rempli
    If CompteTiers = TIERS_VIREMENT Then
        If CodeVi = "" Or IsNull(CodeVi) Then
            MsgBox "Veuillez d�finir un code VI"
            GoTo Fin
        End If
    End If

    ssql = "select paiemDet.id, idExt, paiemDet.[date], paiemDet.fact, paiemDet.tiers, paiemDet.typepaiem, paiemDet.montant, paiemDet.codeVi " & _
            " from paiemDet " & _
            " where idext=" & IdExt & " and [date]=" & FormatDateSQL(DateTicket) & " and paiemDet.tiers=" & IdTiers

    Set rstPaiemDet = CurrentDb.OpenRecordset(ssql, dbOpenDynaset)

    'Tester l'existence de mouvement de caisse
    If rstPaiemDet.EOF Then
        rstPaiemDet.AddNew
    Else
        rstPaiemDet.Edit
    End If

    rstPaiemDet!IdExt = IdExt
    rstPaiemDet!Date = DateTicket
    rstPaiemDet!Tiers = IdTiers
    rstPaiemDet!TypePaiem = 4

    If CodeVi = "" Then
        rstPaiemDet!CodeVi = Null
    Else
        rstPaiemDet!CodeVi = CodeVi
    End If

    rstPaiemDet!Montant = Montant
    rstPaiemDet.Update

Fin:
    If Not rstTiers Is Nothing Then rstTiers.Close
    If Not rstPaiemDet Is Nothing Then rstPaiemDet.Close
    Set rstTiers = Nothing
    Set rstPaiemDet = Nothing
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


' Navigations par double-clic vers les onglets du formulaire frmliqbal
Private Sub Bal_DblClick(Cancel As Integer)
    Forms!frmliqbal!Onglets.Value = 0
End Sub



' Naviguer vers l'onglet Terminal de paiement
Private Sub TermPaiem_DblClick(Cancel As Integer)
    Forms!frmliqbal!Onglets.Value = 1
End Sub

' Naviguer vers l'onglet Credit
Private Sub Credit_DblClick(Cancel As Integer)
    Forms!frmliqbal!Onglets.Value = 2
End Sub

' Naviguer vers l'onglet Mouvements de caisse
Private Sub MvtCaisse_DblClick(Cancel As Integer)
    Forms!frmliqbal!Onglets.Value = 3
End Sub

' Naviguer vers l'onglet Comptage caisse
Private Sub ComptageCaisse_DblClick(Cancel As Integer)
    Forms!frmliqbal!Onglets.Value = 4
End Sub

' Naviguer vers l'onglet Comptage reserve
Private Sub ComptageRes_DblClick(Cancel As Integer)
    Forms!frmliqbal!Onglets.Value = 5
End Sub

' Naviguer vers l'onglet Fond de caisse
Private Sub fc_DblClick(Cancel As Integer)
    Forms!frmliqbal!Onglets.Value = 6
End Sub

' Naviguer vers l'onglet Mouvements reserve
Private Sub mvtRes_DblClick(Cancel As Integer)
    Forms!frmliqbal!Onglets.Value = 7
End Sub

' Genere le rapport de controle de caisse (non implemente)
Public Sub CtrlCaisseRapport()

End Sub
