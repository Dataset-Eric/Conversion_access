VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_GraphGroupeTiers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : GraphGroupeTiers
' Description : Graphique par groupe de tiers avec apercu
'               et impression du rapport
' Dependances : Report EtatGraphGroupeTiers
'=============================================================
Option Compare Database
Option Explicit

' Ouvre l'apercu du rapport graphique par groupe de tiers
Private Sub Commande1_Click()
On Error GoTo Err_Commande1_Click
    Dim stDocName As String

    stDocName = "EtatGraphGroupeTiers"
    DoCmd.OpenReport stDocName, acViewPreview
    

Exit_Commande1_Click:
    Exit Sub

Err_Commande1_Click:
    MsgBox Err.Description
    Resume Exit_Commande1_Click
    
End Sub
' Imprime le rapport graphique par groupe de tiers
Private Sub Commande2_Click()
On Error GoTo Err_Commande2_Click

    Dim stDocName As String

    stDocName = "EtatGraphGroupeTiers"
    DoCmd.OpenReport stDocName, acNormal

Exit_Commande2_Click:
    Exit Sub

Err_Commande2_Click:
    MsgBox Err.Description
    Resume Exit_Commande2_Click
    
End Sub
