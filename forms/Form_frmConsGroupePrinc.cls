VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmConsGroupePrinc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmConsGroupePrinc
' Description : Formulaire principal de consultation par groupe de comptes
' Dependances : Form_frmConsGroupe, GraphGroupe, GraphCompte
'=============================================================
Option Compare Database
Option Explicit

Private Sub btnActualiser_Click()
    Me.Requery
    Me.frmConsGroupe.Requery
    Me.GraphGroupe.Requery
End Sub

Private Sub Debut_AfterUpdate()
    Me.Requery
    Me.frmConsGroupe.Requery
End Sub

Private Sub Fin_AfterUpdate()
    Me.Requery
    Me.frmConsGroupe.Requery
End Sub

Private Sub btnClose_Click()
On Error GoTo Err_btnClose_Click


    DoCmd.Close

Exit_btnClose_Click:
    Exit Sub

Err_btnClose_Click:
    MsgBox Err.Description
    Resume Exit_btnClose_Click
    
End Sub
Private Sub btndate_Click()
On Error GoTo Err_btndate_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "Date"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btndate_Click:
    Exit Sub

Err_btndate_Click:
    MsgBox Err.Description
    Resume Exit_btndate_Click
    
End Sub
