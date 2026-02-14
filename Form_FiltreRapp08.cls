VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FiltreRapp08"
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
    stDocName = "compteMois"
    DoCmd.OpenReport stDocName, acPreview, , filtre
    DoCmd.Maximize
Exit_BtnRapport_Click:
    Exit Sub

Err_BtnRapport_Click:
    MsgBox Err.Description
    Resume Exit_BtnRapport_Click
    
End Sub

Private Sub txtAnnee_AfterUpdate()

End Sub

Private Sub Annee_AfterUpdate()                       Me.txtDate1 = "01/01/" & Me.Annee
    Me.txtDate2 = "31/12/" & Me.Annee
End Sub

Private Sub Annee_AfterUpdate()
        
        
        Me.txtDate1 = "01/01/" & Me.Annee
    Me.txtDate2 = "31/12/" & Me.Annee
End Sub

Private Sub Commande15_Click()
On Error GoTo Err_Commande15_Click


    DoCmd.Close

Exit_Commande15_Click:
    Exit Sub

Err_Commande15_Click:
    MsgBox Err.Description
    Resume Exit_Commande15_Click
    
End Sub
