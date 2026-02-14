VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmConsGroupe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmConsGroupe
' Description : Sous-formulaire de consultation par groupe de comptes
' Dependances : Form_frmConsGroupePrinc (parent), Form_frmGroupeCompte
'=============================================================
Option Compare Database
Option Explicit

Private Sub Form_Current()
    Me.Parent.TotalParCompte.Requery
    Me.Parent.GraphCompte.Requery
End Sub
Private Sub btnGroupe_Click()
On Error GoTo Err_btnGroupe_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmGroupeCompte"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnGroupe_Click:
    Exit Sub

Err_btnGroupe_Click:
    MsgBox Err.Description
    Resume Exit_btnGroupe_Click
    
End Sub
