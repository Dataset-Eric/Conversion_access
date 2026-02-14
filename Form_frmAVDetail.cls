VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmAVDetail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub cbocat_AfterUpdate()
    On Error GoTo erreur
    majTaux
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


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

Private Sub cboCat_GotFocus()
    Me.cboCat.Requery
End Sub

Private Sub Form_GotFocus()
    Me.cboCat.SetFocus
End Sub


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

Private Sub majTaux()
    On Error GoTo erreur
    Dim rst As New ADODB.Recordset
    Dim ssql As String
    Dim sfCboCat As New SubForm
    Set sfCboCat = Forms("AchatsVentes").Form("frmAvDetail")
    If Not IsNull(sfCboCat!cboCat) Then
        ssql = "select taux from cat where id=" & sfCboCat!cboCat
        rst.Open ssql, CurrentProject.Connection, adOpenStatic, adLockReadOnly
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

Private Sub Rem_GotFocus()
    Me.Rem.Requery
End Sub

Private Sub Taux_AfterUpdate()
    Me.Tva = Me.Htva * Taux / 100
    Me.Total = Me.Htva + Me.Tva
End Sub

Private Sub Total_AfterUpdate()
    Me.Htva = Me.Total / (1 + Taux / 100)
    Me.Tva = Me.Total - Me.Htva
End Sub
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
