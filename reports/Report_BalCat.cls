VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Report_BalCat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Rapport : BalCat
' Description : Rapport de balance par categorie comptable
' Dependances : Formulaire FiltreRapp03
'=============================================================
Option Compare Database
Option Explicit

' Annulation du rapport si aucune donnee trouvee
Private Sub Report_NoData(Cancel As Integer)
    MsgBox "Aucunes données trouvées"
    Cancel = True
End Sub
