VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmTiers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmTiers
' Description : Fiche tiers avec gestion des categories,
'               groupes de tiers et fermeture du formulaire
' Dependances : Form frmCat, Form frmGroupeTiers, Table Tiers
'=============================================================
Option Compare Database
Option Explicit

' Ferme le formulaire de fiche tiers
Private Sub btnFermer_Click()
On Error GoTo Err_btnFermer_Click


    DoCmd.Close

Exit_btnFermer_Click:
    Exit Sub

Err_btnFermer_Click:
    MsgBox Err.Description
    Resume Exit_btnFermer_Click
    
End Sub
' Ouvre le formulaire des categories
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

' Rafraichit la liste des categories apres un clic
Private Sub cboCat_Click()
    On Error GoTo erreur
    Me.cboCat.Requery
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Rafraichit la liste des categories a l'entree du controle
Private Sub cboCat_Enter()
On Error GoTo erreur
    Me.cboCat.Requery
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Rafraichit la liste des groupes de tiers quand le controle recoit le focus
Private Sub CboGroupeTiers_GotFocus()
    Me.CboGroupeTiers.Requery
End Sub

' Ouvre le formulaire de gestion des groupes de tiers
Private Sub GrTiers_Click()
On Error GoTo Err_GrTiers_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmGroupeTiers"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_GrTiers_Click:
    Exit Sub

Err_GrTiers_Click:
    MsgBox Err.Description
    Resume Exit_GrTiers_Click
    
End Sub
