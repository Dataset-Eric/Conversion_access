VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmPiece"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmPiece
' Description : En-t�te des pi�ces comptables (achats/ventes)
'               S�lection du tiers, gestion de la date, du compte
' Sous-formulaire de : AchatsVentes
' D�pendances : frmPiece2, frmAVDetail, ModTiers, tables Pieds/Tiers/Cat
'=============================================================
Option Compare Database
Option Explicit

' Apr�s s�lection du tiers, affecte le compte par d�faut
Private Sub cboTiers_AfterUpdate()
    On Error GoTo erreur
    'recheche du compte par d�faut du tiers
    Dim rst As DAO.Recordset
    Dim ssql As String
    If Forms("achatsVentes").Form("frmAvDetail")!cboCat.Value = 0 Then
        ssql = "select cpt,nomcat from tiers inner join cat on tiers.cpt=cat.id where tiers.id=" & Me.cboTiers
        Set rst = CurrentDb.OpenRecordset(ssql, dbOpenForwardOnly)
        If Not rst.EOF Then
            Forms("achatsVentes").Form("frmAvDetail")!cboCat.Value = rst!Cpt
            Call majTaux
        End If
        rst.Close
        Set rst = Nothing
    End If
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Deplacer le focus vers l'echeance du sous-formulaire Piece2
Private Sub btnTiers_LostFocus()
    On Error GoTo erreur
    Me.Parent.Form!frmPiece2.SetFocus
    Me.Parent.Form!Echeance.SetFocus
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Valider le type de tiers avant la mise a jour
Private Sub cboTiers_BeforeUpdate(Cancel As Integer)
    Dim flag As Boolean
    flag = False
    flag = ModTiers.isValidTypeJou(Me.TiersId, Me.Parent!TYPEJ)
    Cancel = Not flag
End Sub

' Sauvegarder et rafraichir les sous-formulaires apres selection du tiers
Private Sub cboTiers_LostFocus()
    On Error GoTo erreur
    If Me.Dirty Then Me.Dirty = False
    Me.Parent.Form!frmPiece2.Requery
    Me.Parent.Form!frmPiece2.SetFocus
    If Not IsNull(Me.Date) Then
        Me.Parent.Form!frmPiece2!Annee = Year(Me.Date)
    End If
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Valider la date avant la mise a jour de l'enregistrement
Private Sub Form_BeforeUpdate(Cancel As Integer)
    If IsNull(Me.Date) Then
        MsgBox "La date ne peut �tre nulle"
        Cancel = True
    Else
        If DateLimite(Me.Date, NbrAnnee) = True Then
            Cancel = True
        End If
    End If

End Sub

' Rafraichir les sous-formulaires lors du changement d'enregistrement
Sub Form_Current()

    Dim ParentDocName As String

    On Error Resume Next
    ParentDocName = Me.Parent.Name

    If Err <> 0 Then
        GoTo Form_Current_Exit
    Else
        On Error GoTo Form_Current_Err
        If Me.Dirty Then Me.Dirty = False
        Me.Parent![frmPiece2].Requery
        Me.Parent![frmAVDetail].Requery
        
    End If

Form_Current_Exit:
    Exit Sub

Form_Current_Err:
    MsgBox Error$
    Resume Form_Current_Exit

End Sub

' Mettre a jour le taux TVA depuis la categorie selectionnee
Public Sub majTaux()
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

Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
' Ouvrir le formulaire de gestion des types de tiers
Private Sub btnTypeTiers_Click()
On Error GoTo Err_btnTypeTiers_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "TypeTiers"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnTypeTiers_Click:
    Exit Sub

Err_btnTypeTiers_Click:
    MsgBox Err.Description
    Resume Exit_btnTypeTiers_Click
    
End Sub
' Supprimer la facture en cours apres confirmation
Private Sub btnSup_Click()
On Error GoTo Err_btnSup_Click
    Dim ssql As String
    If MsgBox("Voulez-vous effacer cette facture !", vbYesNo, "SuppressiOn") = vbYes Then
        ssql = "delete * from pieds where id=" & Me.Id
        CurrentDb.Execute ssql, dbFailOnError
        MsgBox "Facture effac�e !"
        Me.Requery
    End If
Exit_btnSup_Click:
    Exit Sub

Err_btnSup_Click:
    MsgBox Err.Description
    Resume Exit_btnSup_Click
    
End Sub
