VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_abograph2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_abograph2
' Description : Affichage graphique des abonnements
' Dependances : Graphique1 (controle graphique)
'=============================================================
Option Compare Database
Option Explicit

' Actualise et affiche le graphique a l'ouverture du formulaire
Private Sub Form_Open(Cancel As Integer)
    On Error GoTo erreur
    Me.Graphique1.Requery
    Me.Repaint
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub
