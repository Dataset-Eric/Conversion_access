VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmCli"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmCli
' Description : Gestion des fiches clients (ajout, copie,
'               annulation, sauvegarde, recherche, liste)
' Dependances : frmCliListe, table Tiers
'=============================================================
Option Compare Database
Option Explicit

' Rechercher un enregistrement client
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
' Fermer le formulaire client
Private Sub btnClose_Click()
On Error GoTo Err_btnClose_Click


    DoCmd.Close

Exit_btnClose_Click:
    Exit Sub

Err_btnClose_Click:
    MsgBox Err.Description
    Resume Exit_btnClose_Click
    
End Sub
' Ajouter un nouveau client
Private Sub btnAjout_Click()
On Error GoTo Err_btnAjout_Click


    DoCmd.GoToRecord , , acNewRec

Exit_btnAjout_Click:
    Exit Sub

Err_btnAjout_Click:
    MsgBox Err.Description
    Resume Exit_btnAjout_Click
    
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
' Annuler les modifications (ancien bouton)
Private Sub btnZnnulrt_Click()
On Error GoTo Err_btnZnnulrt_Click


    DoCmd.RunCommand acCmdUndo

Exit_btnZnnulrt_Click:
    Exit Sub

Err_btnZnnulrt_Click:
    MsgBox Err.Description
    Resume Exit_btnZnnulrt_Click
    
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
' Sauvegarder l'enregistrement en cours
Private Sub btnSauver_Click()
On Error GoTo Err_btnSauver_Click


    If Me.Dirty Then Me.Dirty = False

Exit_btnSauver_Click:
    Exit Sub

Err_btnSauver_Click:
    MsgBox Err.Description
    Resume Exit_btnSauver_Click
    
End Sub
' Ouvrir la liste des clients en mode feuille de donnees
Private Sub btnListe_Click()
On Error GoTo Err_btnListe_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmCliListe"
    DoCmd.OpenForm stDocName, acFormDS, , stLinkCriteria

Exit_btnListe_Click:
    Exit Sub

Err_btnListe_Click:
    MsgBox Err.Description
    Resume Exit_btnListe_Click
    
End Sub
