VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FiltreRapp09"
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
    
    If Me.Dirty Then Me.Dirty = False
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
    Me.txtDate1 = "01/01/" & Me.txtAnnee
    Me.txtDate2 = "31/12/" & Me.txtAnnee
End Sub
Private Sub btnrapp_Click()
    On Error GoTo Err_btnrapp_Click

    Dim stDocName As String

    stDocName = "RappGroupeTiersCa"
    If Me.Dirty Then Me.Dirty = False
    DoCmd.OpenReport stDocName, acPreview

Exit_btnrapp_Click:
    Exit Sub

Err_btnrapp_Click:
    MsgBox Err.Description
    Resume Exit_btnrapp_Click
    
End Sub
