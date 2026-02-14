VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_AboListe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_AboListe
' Description : Liste des abonnements avec ouverture du detail
' Dependances : Form_Abonnement
'=============================================================
Option Compare Database
Option Explicit

' Ouvre le formulaire de detail de l'abonnement au double-clic
Private Sub Id_DblClick(Cancel As Integer)
    On Error GoTo erreur
    DoCmd.OpenForm "abonnement", acNormal, , "id=" & Me.Id
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub
