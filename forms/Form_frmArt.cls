VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmArt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmArt
' Description : Gestion des fiches articles (ajout, copie,
'               annulation, recherche, calcul TVA, liste)
' Dependances : frmArtListe2, table Art
'=============================================================
Option Compare Database
Option Explicit

' Ajouter un nouvel enregistrement article
Private Sub Ajout_Click()
On Error GoTo Err_Ajout_Click


    DoCmd.GoToRecord , , acNewRec

Exit_Ajout_Click:
    Exit Sub

Err_Ajout_Click:
    MsgBox Err.Description
    Resume Exit_Ajout_Click
    
End Sub
' Copier l'enregistrement courant
Private Sub BtnSupp_Click()
On Error GoTo Err_BtnSupp_Click


    DoCmd.RunCommand acCmdCopy
    DoCmd.RunCommand acCmdPaste

Exit_BtnSupp_Click:
    Exit Sub

Err_BtnSupp_Click:
    MsgBox Err.Description
    Resume Exit_BtnSupp_Click
    
End Sub
' Annuler les modifications en cours
Private Sub btnAnnuler_Click()
On Error GoTo Err_btnAnnuler_Click


    DoCmd.RunCommand acCmdUndo

Exit_btnAnnuler_Click:
    Exit Sub

Err_btnAnnuler_Click:
    MsgBox Err.Description
    Resume Exit_btnAnnuler_Click
    
End Sub
' Selectionner l'enregistrement courant pour la recherche
Private Sub btnRech_Click()
On Error GoTo Err_btnRech_Click


    Screen.PreviousControl.SetFocus
    DoCmd.RunCommand acCmdSelectRecord

Exit_btnRech_Click:
    Exit Sub

Err_btnRech_Click:
    MsgBox Err.Description
    Resume Exit_btnRech_Click
    
End Sub

' Recalculer la TVA apres modification du prix unitaire
Private Sub Pu_AfterUpdate()
    On Error GoTo erreur
    CalculTva
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Recalculer la TVA apres modification du taux
Private Sub TauxTva_AfterUpdate()
 On Error GoTo erreur
    Call CalculTva
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Calculer le montant TVA et le prix TVAC
Private Sub CalculTva()
 On Error GoTo erreur
    Tva = Pu * (TauxTva / 100)
    Tvac = Pu + Tva
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub
' Ouvrir la liste des articles en mode feuille de donnees
Private Sub btnListe_Click()
On Error GoTo Err_btnListe_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmArtListe2"
    DoCmd.OpenForm stDocName, acFormDS, , stLinkCriteria

Exit_btnListe_Click:
    Exit Sub

Err_btnListe_Click:
    MsgBox Err.Description
    Resume Exit_btnListe_Click
    
End Sub
' Fermer le formulaire
Private Sub btnFermer_Click()
On Error GoTo Err_btnFermer_Click


    DoCmd.Close

Exit_btnFermer_Click:
    Exit Sub

Err_btnFermer_Click:
    MsgBox Err.Description
    Resume Exit_btnFermer_Click
    
End Sub
