VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmArtListe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub Cle1_DblClick(Cancel As Integer)
On Error GoTo erreur
    majFormLigne
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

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

