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

Private Sub btnLettrage_Click()
    On Error GoTo erreur
    Dim Conn As New ADODB.Connection
    Dim ssql
    Dim rst As New ADODB.Recordset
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
