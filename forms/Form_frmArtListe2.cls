VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmArtListe2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmArtListe2
' Description : Liste d'articles avec ouverture de la fiche
'               article au double-clic
' Dependances : Form frmart
'=============================================================
Option Compare Database
Option Explicit

' Double-clic sur la cle : ouvre la fiche article
Private Sub Cle1_DblClick(Cancel As Integer)
On Error GoTo erreur
    Call Rech
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Double-clic sur la designation : ouvre la fiche article
Private Sub Designation_DblClick(Cancel As Integer)
On Error GoTo erreur
    Call Rech
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Valide la selection avec la touche Entree
Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo erreur
    If KeyAscii = vbKeyReturn Then
        Call Rech
    End If
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Double-clic sur l'identifiant : ouvre la fiche article
Private Sub Id_DblClick(Cancel As Integer)
On Error GoTo erreur
    Call Rech
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Ouvre le formulaire article pour l'enregistrement selectionne et ferme la liste
Private Sub Rech()
On Error GoTo erreur
    DoCmd.OpenForm "frmart", , , "id=" & Id
    DoCmd.Close acForm, "frmArtListe2", acSaveYes
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Double-clic sur le prix unitaire : ouvre la fiche article
Private Sub Pu_DblClick(Cancel As Integer)
On Error GoTo erreur
    Call Rech
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub
