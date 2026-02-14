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
' Description : D�tail des achats/ventes - gestion des cat�gories,
'               taux de TVA et calculs HTVA/TVA/Total
' D�pendances : ModTiers, ModCat, Form_AchatsVentes
'=============================================================
Option Compare Database
Option Explicit

' Mettre � jour le taux de TVA apr�s s�lection de la cat�gorie
Private Sub cbocat_AfterUpdate()
    On Error GoTo erreur
    majTaux
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


' V�rifier la coh�rence du type RD entre le tiers et la cat�gorie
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
        MsgBox "Attention le type RD du tiers est diff�rents du type RD de la cat�gorie"
        Cancel = True
    Else
        Cancel = False
    End If
End Sub

' Rafra�chir la liste des cat�gories lors de la prise de focus
Private Sub cboCat_GotFocus()
    Me.cboCat.Requery
End Sub

' Positionner le focus sur la cat�gorie � l'entr�e du formulaire
Private Sub Form_GotFocus()
    Me.cboCat.SetFocus
End Sub


' Recalculer la TVA et le total apr�s modification du montant HTVA
Private Sub Htva_AfterUpdate()
    On Error GoTo erreur
    Me.Tva = Me.Htva * (Me.Taux / 100)
    Me.Total = Round(Me.Htva + Me.Tva, PRECISION_MONTANT)
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
    
End Sub
' Ouvrir le formulaire de gestion des cat�gories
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

' R�cup�rer et appliquer le taux de TVA depuis la table des cat�gories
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

' Rafra�chir la liste des remarques
Private Sub Rem_GotFocus()
    Me.Rem.Requery
End Sub

' Recalculer TVA et total apr�s modification du taux
Private Sub Taux_AfterUpdate()
    Me.Tva = Me.Htva * Taux / 100
    Me.Total = Me.Htva + Me.Tva
End Sub

' Recalculer HTVA et TVA � partir du total TTC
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
