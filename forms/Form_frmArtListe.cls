VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmArtListe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmArtListe
' Description : Liste de selection d'articles pour insertion
'               dans les lignes de vente
' Dependances : Forms!frmVentes, Form_frmLigneV
'=============================================================
Option Compare Database
Option Explicit

' Double-clic sur la cle : met a jour la ligne de vente avec l'article selectionne
Private Sub Cle1_DblClick(Cancel As Integer)
On Error GoTo erreur
    majFormLigne
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Transfere l'article selectionne dans le sous-formulaire ligne de vente
Private Sub majFormLigne()
On Error GoTo erreur
    With Forms!frmventes.Form!frmLigneV
        !idArt = Me.Id
        !Cle1 = Me.Cle1
        Form_frmLigneV.RechArt Me.Id
    End With
    DoCmd.Close acForm, "frmArtListe", acSaveYes
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Valide la selection de l'article avec la touche Entree
Private Sub Form_KeyPress(KeyAscii As Integer)
On Error GoTo erreur
    If KeyAscii = vbKeyReturn Then
        Call majFormLigne
    End If
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

