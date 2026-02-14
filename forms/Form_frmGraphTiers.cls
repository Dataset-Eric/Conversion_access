VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmGraphTiers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmGraphTiers
' Description : Graphique des tiers avec filtres par type,
'               date de debut et date de fin
' Dependances : Controle graph1 (graphique OLE)
'=============================================================
Option Compare Database
Option Explicit

' Rafraichit le formulaire et le graphique
Private Sub btnRefresh_Click()
    Me.Requery
    Me.graph1.Requery
End Sub

' Actualise le graphique apres changement du type de tiers
Private Sub cboTypeTiers_AfterUpdate()
    Me.graph1.Requery
End Sub

' Actualise le graphique apres changement de la date de debut
Private Sub Debut_AfterUpdate()
    Me.graph1.Requery
End Sub

' Actualise le graphique apres changement de la date de fin
Private Sub Fin_AfterUpdate()
    Me.graph1.Requery
End Sub


' Initialise le type de tiers par defaut a "F" (fournisseur)
Private Sub Form_Load()
    Me.cboTypeTiers = "F"
End Sub
