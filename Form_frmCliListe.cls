VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmCliListe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub Cle1_DblClick(Cancel As Integer)
On Error GoTo erreur
    Rech
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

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

Private Sub Id_DblClick(Cancel As Integer)
On Error GoTo erreur
    Rech
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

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


Private Sub Nom_DblClick(Cancel As Integer)
On Error GoTo erreur
    Rech
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

Private Sub Tel_DblClick(Cancel As Integer)
On Error GoTo erreur
    Rech
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

Private Sub Ville_DblClick(Cancel As Integer)
On Error GoTo erreur
    Rech
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub
