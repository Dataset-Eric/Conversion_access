VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Graph_pourc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Graph_pourc
' Description : Graphique en pourcentage du chiffre d'affaires
' Dependances : Formulaires FiltrePer, FiltreRapp03
'=============================================================
Option Compare Database
Option Explicit

' Ouvre le filtre de periode
Private Sub P�riodee_Click()
On Error GoTo Err_P�riodee_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "FiltrePer"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_P�riodee_Click:
    Exit Sub

Err_P�riodee_Click:
    MsgBox Err.Description
    Resume Exit_P�riodee_Click
    
End Sub

' Actualise les donnees du graphique
Private Sub btnActualiser_Click()
    Me.graph1.Requery
    
End Sub
' Rafraichit l'affichage du formulaire
Private Sub Commande6_Click()
On Error GoTo Err_Commande6_Click


    DoCmd.RunCommand acCmdRefresh

Exit_Commande6_Click:
    Exit Sub

Err_Commande6_Click:
    MsgBox Err.Description
    Resume Exit_Commande6_Click
    
End Sub
' Ouvre le filtre du rapport categories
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
