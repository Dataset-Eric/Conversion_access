VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmAVDetail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmAVDetail
' Description : Dôtail des achats/ventes - gestion des catégories,
'               taux de TVA et calculs HTVA/TVA/Total
' Dépendances : ModTiers, ModCat, Form_AchatsVentes
'=============================================================
Option Compare Database
Option Explicit

' Mettre à jour le taux de TVA après sélection de la catégorie
Private Sub cbocat_AfterUpdate()
    On Error GoTo erreur
    majTaux
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


' Vérifier la cohérence du type RD entre le tiers et la catégorie
Private Sub cboCat_BeforeUpdate(Cancel As Integer)
    Dim IdTiers As Long
    Dim TypeTiers As String
    Dim rdTiers As String
    Dim rdCat As String
    
    IdTiers = Me.Parent.Form!frmPiece!cboTiers
    TypeTiers = ModTiers.TypeTiers(IdTiers)
    rdTiers = ModTiers.getRDTiers(TypeTiers)
    rdCat = ModCat.getRDCat(Me.Cat)
    
    If rdTiers <> rdCat Then
        MsgBox "Attention le type RD du tiers est différents du type RD de la catégorie"
        Cancel = True
    Else
        Cancel = False
    End If
End Sub

' Rafraîchir la liste des catégories lors de la prise de focus
Private Sub cboCat_GotFocus()
    Me.cboCat.Requery
End Sub

' Positionner le focus sur la catégorie à l'entrée du formulaire
Private Sub Form_GotFocus()
    Me.cboCat.SetFocus
End Sub


' Recalculer la TVA et le total après modification du montant HTVA
Private Sub Htva_AfterUpdate()
    On Error GoTo erreur
    Me.Tva = Me.Htva * (Me.Taux / 100)
    Me.Total = Round(Me.Htva + Me.Tva, 2)
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
    
End Sub
' Ouvrir le formulaire de gestion des catégories
Private Sub btnCat_Click()
On Error GoTo Err_btnCat_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmCat"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnCat_Click:
    Exit Sub

Err_btnCat_Click:
    MsgBox Err.Description
    Resume Exit_btnCat_Click
    
End Sub

' Récupérer et appliquer le taux de TVA depuis la table des catégories
Private Sub majTaux()
    On Error GoTo erreur
    Dim rst As DAO.Recordset
    Dim ssql As String
    Dim sfCboCat As Object
    Set sfCboCat = Forms("AchatsVentes").Form("frmAvDetail")
    If Not IsNull(sfCboCat!cboCat) Then
        ssql = "select taux from cat where id=" & sfCboCat!cboCat
        Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
        If Not rst.EOF Then
           sfCboCat!Taux = rst!Taux
        End If
    End If
    rst.Close
    Set rst = Nothing

Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Rafraîchir la liste des remarques
Private Sub Rem_GotFocus()
    Me.Rem.Requery
End Sub

' Recalculer TVA et total après modification du taux
Private Sub Taux_AfterUpdate()
    Me.Tva = Me.Htva * Taux / 100
    Me.Total = Me.Htva + Me.Tva
End Sub

' Recalculer HTVA et TVA à partir du total TTC
Private Sub Total_AfterUpdate()
    Me.Htva = Me.Total / (1 + Taux / 100)
    Me.Tva = Me.Total - Me.Htva
End Sub
' Ouvrir le formulaire des remarques
Private Sub btnRem_Click()
On Error GoTo Err_btnRem_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmRemarques"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnRem_Click:
    Exit Sub

Err_btnRem_Click:
    MsgBox Err.Description
    Resume Exit_btnRem_Click
    
End Sub
