VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmMain
' Description : Formulaire principal de l'application avec
'               bouton de sortie et selecteur de date
' Dependances : Module InputDateField
'=============================================================
Option Compare Database
Option Explicit

' Quitte l'application
Private Sub cmdExit_Click()
    Application.Quit
End Sub

' Chargement du formulaire : place le focus sur le bouton de sortie
Private Sub Form_Load()
    cmdExit.SetFocus
End Sub

' Ouvre le selecteur de date pour le champ de date
Private Sub txtDate_Click()
    InputDateField txtDate, "Select a date to use this on your form"
End Sub
