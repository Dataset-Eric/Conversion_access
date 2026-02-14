VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmCliListe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmCliListe
' Description : Liste de clients avec ouverture de la fiche
'               client au double-clic
' Dependances : Form frmcli, Table Clients
'=============================================================
Option Compare Database
Option Explicit

' Double-clic sur la cle : ouvre la fiche client
Private Sub Cle1_DblClick(Cancel As Integer)
On Error GoTo erreur
    Rech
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
        Rech
    End If
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Double-clic sur l'identifiant : ouvre la fiche client
Private Sub Id_DblClick(Cancel As Integer)
On Error GoTo erreur
    Rech
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Ouvre le formulaire client pour l'enregistrement selectionne et ferme la liste
Private Sub Rech()
On Error GoTo erreur
    DoCmd.OpenForm "frmcli", , , "id=" & Id
    DoCmd.Close acForm, "frmcliliste"
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub


' Double-clic sur le nom : ouvre la fiche client
Private Sub Nom_DblClick(Cancel As Integer)
On Error GoTo erreur
    Rech
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Double-clic sur le telephone : ouvre la fiche client
Private Sub Tel_DblClick(Cancel As Integer)
On Error GoTo erreur
    Rech
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Double-clic sur la ville : ouvre la fiche client
Private Sub Ville_DblClick(Cancel As Integer)
On Error GoTo erreur
    Rech
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub
