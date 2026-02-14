VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmLettrageVcs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmLettrageVcs
' Description : Lettrage automatique des paiements sur base des VCS
' Dependances : Tables Pieds, PaiemDet, Requete Vcs_Lettrage
'=============================================================
Option Compare Database
Option Explicit

' Effectue le lettrage en marquant comme paye les pieds et paiements correspondants
Private Sub btnLettrage_Click()
    On Error GoTo erreur
    Dim ssql
    ssql = "update pieds set pay� = true where vcs in (SELECT Vcs FROM Vcs_lettrage)"
    CurrentDb.Execute ssql, dbFailOnError
    ssql = "update paiemDet set pay� = true where vcs in (SELECT Vcs FROM Vcs_Lettrage)"
    CurrentDb.Execute ssql, dbFailOnError
    MsgBox "lettrage effectu� sur base des VCS"
Fin:
    Exit Sub

erreur:
    MsgBox Err.Description
    Resume Fin
    
End Sub
