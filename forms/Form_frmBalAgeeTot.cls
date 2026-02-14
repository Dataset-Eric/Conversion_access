VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmBalAgeeTot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmBalAgeeTot
' Description : Sous-formulaire affichant les totaux de la
'               balance agée et actualisant le détail
' Dépendances : Sous-formulaire frmBalAgeeDet
'=============================================================
Option Compare Database
Option Explicit

' Actualise le sous-formulaire de détail lors du changement d'enregistrement
Private Sub Form_Current()
    Me.Parent.frmBalAgeeDet.Requery
End Sub
