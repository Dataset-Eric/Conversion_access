VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Graph_pourc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub Périodee_Click()
On Error GoTo Err_Périodee_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "FiltrePer"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_Périodee_Click:
    Exit Sub

Err_Périodee_Click:
    MsgBox Err.Description
    Resume Exit_Périodee_Click
    
End Sub

Private Sub btnActualiser_Click()
    Me.graph1.Requery
    
End Sub
Private Sub Commande6_Click()
On Error GoTo Err_Commande6_Click


    DoCmd.RunCommand acCmdRefresh

Exit_Commande6_Click:
    Exit Sub

Err_Commande6_Click:
    MsgBox Err.Description
    Resume Exit_Commande6_Click
    
End Sub
Private Sub btnrapp_Click()
On Error GoTo Err_btnrapp_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "FiltreRapp03"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnrapp_Click:
    Exit Sub

Err_btnrapp_Click:
    MsgBox Err.Description
    Resume Exit_btnrapp_Click
    
End Sub
