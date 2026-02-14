VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_CompteMoisGraph1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_CompteMoisGraph1
' Description : Sous-formulaire de navigation des comptes pour le graphique mensuel
' Dependances : Form_CompteMoisGraph (parent), CompteMoisGraph2, GraphCpte
'=============================================================
Option Compare Database
Option Explicit

' Actualise le sous-formulaire de detail au clic sur un compte
Private Sub Cpte_Click()
    On Error GoTo erreur
    Parent!CompteMoisGraph2.Requery
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


' Actualise le graphique du parent lors du changement d'enregistrement
Private Sub Form_Current()
On Error GoTo erreur
    Me.Parent.GraphCpte.Requery
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Actualise le sous-formulaire de detail au clic sur le nom de categorie
Private Sub NomCat_Click()
On Error GoTo erreur
    Parent!CompteMoisGraph2.Requery
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
