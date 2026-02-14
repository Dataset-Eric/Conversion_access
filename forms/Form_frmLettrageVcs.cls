VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmLettrageVcs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub btnLettrage_Click()
    On Error GoTo erreur
    Dim ssql
    ssql = "update pieds set payé = true where vcs in (SELECT Vcs FROM Vcs_lettrage)"
    CurrentDb.Execute ssql, dbFailOnError
    ssql = "update paiemDet set payé = true where vcs in (SELECT Vcs FROM Vcs_Lettrage)"
    CurrentDb.Execute ssql, dbFailOnError
    MsgBox "lettrage effectué sur base des VCS"
Fin:
    Exit Sub

erreur:
    MsgBox Err.Description
    Resume Fin
    
End Sub
