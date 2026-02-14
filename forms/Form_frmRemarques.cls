VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmRemarques"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmRemarques
' Description : Affichage des remarques avec restauration
'               de la fenetre a l'ouverture
' Dependances : Aucune
'=============================================================
Option Compare Database
Option Explicit

' Restaure la fenetre a sa taille normale a l'ouverture
Private Sub Form_Open(Cancel As Integer)
    DoCmd.Restore
End Sub
