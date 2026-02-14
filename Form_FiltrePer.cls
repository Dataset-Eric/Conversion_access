VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FiltrePer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit


Private Sub BtnRapport_Click()
On Error GoTo Err_BtnRapport_Click

    Dim stDocName As String
    Dim filtre As String
    
    
    stDocName = "BalTiers"
    DoCmd.OpenReport stDocName, acPreview, , filtre
    DoCmd.Maximize
Exit_BtnRapport_Click:
    Exit Sub

Err_BtnRapport_Click:
    MsgBox Err.Description
    Resume Exit_BtnRapport_Click
    
End Sub

Private Sub txtAnnee_AfterUpdate()
On Error GoTo erreur
    Me.txtDate1 = "01/01/" & Me.txtAnnee
    Me.txtDate2 = "31/12/" & Me.txtAnnee
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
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
