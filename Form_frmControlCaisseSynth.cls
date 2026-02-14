VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmControlCaisseSynth"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database







Private Sub btnActualiser_Click()
On Error GoTo Err_btnActualiser_Click

    Form_FrmLiqBalJour.requeryFrm
    

Exit_btnActualiser_Click:
    Exit Sub

Err_btnActualiser_Click:
    MsgBox Err.Description
    Resume Exit_btnActualiser_Click
    
End Sub

Private Function SauverExt(ByVal Jou As String, ByVal datecaisse As Date) As Double
    Dim rst As New ADODB.Recordset
    Dim ssql As String
    
    ssql = "select * from paiemExt where idjou='" & Jou & "' and dateExtrait =#" & Format(datecaisse, "yyyy/MM/dd") & "#"
    
    rst.Open ssql, CurrentProject.Connection, adOpenDynamic, adLockOptimistic
    
    If rst.EOF Then
        rst.AddNew
        rst!Extrait = NouvelExt(Jou)
        rst!IdJou = Jou
        rst!Extrait = NouvelExt(Jou)
        rst!DateExtrait = datecaisse
        rst!Annee = Year(datecaisse)
        rst.Update
    End If
    
    SauverExt = rst!Id
    
    rst.Close
    Set rst = Nothing
End Function

Private Function NouvelExt(ByVal Jou As String) As Long
    Dim rst As New ADODB.Recordset
    Dim ssql As String
    
    ssql = "select id, extrait from paiemExt where idjou='" & Jou & "' order by ID desC"
    rst.Open ssql, CurrentProject.Connection, adOpenStatic, adLockReadOnly

    If Not rst.EOF Then
        rst.MoveFirst
        NouvelExt = rst!Extrait + 1
    Else
        NouvelExt = 1
    End If
    
    rst.Close
    Set rst = Nothing
    
End Function

Private Sub btnGenVenteComptoir_Click()
    On Error GoTo erreur
    Dim IdExt As Long
    
    If Not IsNull(Me.T1) Or Me.T1 = "0" Or IsNumeric(Me.T1) Then
    
        If MsgBox("Voulez-vous comptabiliser une vente comptoir de " & Me.T1 & " ?", vbYesNo) = vbYes Then
            IdExt = SauverExt("CAISS", Me.DateSynth)
            EcrCaisse IdExt, Me.DateSynth, "COMPTOIR", Me.T1, ""
            MsgBox "Le montant total des ventes comptoir a �t� ajout� � la caisse "
            
            If IsObjectLoaded("frmFin", acForm) Then
                Forms!finprinc!FinDet.Requery
            End If
            
        End If
    End If
    
    
Fin:
    End
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub btnGenEcartCaisse_click()
    AjoutEcart "CAISS", Me.T3
End Sub

Private Sub btnGenEcartRes_click()
    AjoutEcart "RES", Me.ecartRes
End Sub

Private Sub AjoutEcart(ByVal Jou As String, ByVal ctrlEcart As control)
    Dim IdExt As Long
    Dim sfDet As New SubForm
    Dim ecart As Double
    
    On Error GoTo erreur
   
    If Not IsNull(ctrlEcart.Value) And ctrlEcart.Value <> "0" Then
        ecart = CDbl(ctrlEcart.Value)
        
        If MsgBox("Voulez-vous comptabiliser l'�cart de " & ecart & " ?", vbYesNo) = vbYes Then
            IdExt = SauverExt(Jou, Me.DateSynth)
            
            If ecart > 0 Then
                EcrCaisse IdExt, Me.DateSynth, "+ECART", ecart, ""
            Else
                EcrCaisse IdExt, Me.DateSynth, "-ECART", ecart, ""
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
    End
erreur:
    MsgBox Err.Description
    Resume Fin

End Sub
Private Sub btnVI_Click()
On Error GoTo Err_btnVI_Click
    Dim lReserve As Double
   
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
        
        IdExt = SauverExt("CAISS", Me.DateSynth)
        EcrCaisse IdExt, Me.DateSynth, "VI", lReserve, "CR"
        IdExt = SauverExt("RES", Me.DateSynth)
        EcrCaisse IdExt, Me.DateSynth, "VI", lReserve * -1, "CR"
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

Private Sub EcrCaisse(ByVal IdExt As Long, ByVal DateTicket As Date, ByVal CompteTiers As String, ByVal Montant As Double, ByVal CodeVi As String)
    Dim ssql As String
    Dim rstPaiemDet As New ADODB.Recordset
    Dim rstTiers As New ADODB.Recordset
    Dim IdTiers As Long
    
    'Teste l'existance du tiers
    ssql = "select id from Tiers where ref='" & CompteTiers & "'"
    rstTiers.Open ssql, CurrentProject.Connection, adOpenDynamic, adLockOptimistic
    
    'Tester l'existence du compte tiers et r�cup�rer son id
    If rstTiers.EOF Then
        MsgBox "Le compte tiers " & Compte & " n'existe pas veuillez l'ajouter"
        End
    Else
        IdTiers = rstTiers!Id
    End If
    
    'Tester si compte tiers est un VI et que le code VI est rempli
    If CompteTiers = "VI" Then
        If CodeVi = "" Or IsNull(CodeVi) Then
            MsgBox "Veuillez d�finir un code VI"
            End
        End If
    End If
    
    ssql = "select paiemDet.id, idExt, paiemDet.[date], paiemDet.fact, paiemDet.tiers, paiemDet.typepaiem, paiemDet.montant, paiemDet.codeVi " & _
            " from paiemDet " & _
            " where idext=" & IdExt & " and [date]=#" & Format(DateTicket, "yyyy/MM/dd") & "# and paiemDet.tiers=" & IdTiers
    
    rstPaiemDet.Open ssql, CurrentProject.Connection, adOpenDynamic, adLockOptimistic
   
    'Tester l'existence de mouvement de caisse
    If rstPaiemDet.EOF Then
        rstPaiemDet.AddNew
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
   
    rstTiers.Close
    rstPaiemDet.Close

End Sub


Private Sub Bal_DblClick(Cancel As Integer)
    Forms!frmliqbal!Onglets.Value = 0
End Sub



Private Sub TermPaiem_DblClick(Cancel As Integer)
    Forms!frmliqbal!Onglets.Value = 1
End Sub

Private Sub Credit_DblClick(Cancel As Integer)
    Forms!frmliqbal!Onglets.Value = 2
End Sub

Private Sub MvtCaisse_DblClick(Cancel As Integer)
    Forms!frmliqbal!Onglets.Value = 3
End Sub

Private Sub ComptageCaisse_DblClick(Cancel As Integer)
    Forms!frmliqbal!Onglets.Value = 4
End Sub

Private Sub ComptageRes_DblClick(Cancel As Integer)
    Forms!frmliqbal!Onglets.Value = 5
End Sub

Private Sub fc_DblClick(Cancel As Integer)
    Forms!frmliqbal!Onglets.Value = 6
End Sub

Private Sub mvtRes_DblClick(Cancel As Integer)
    Forms!frmliqbal!Onglets.Value = 7
End Sub

Public Sub CtrlCaisseRapport()

End Sub
