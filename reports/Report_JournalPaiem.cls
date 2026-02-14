VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Report_JournalPaiem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Rapport : JournalPaiem
' Description : Journal des paiements
' Dependances : Formulaire FiltreRapp04
'=============================================================
Option Compare Database
Option Explicit

' Annulation du rapport si aucune donnee trouvee
Private Sub Report_NoData(Cancel As Integer)
    MsgBox "Aucunes donn�es trouv�es"
    Cancel = True
End Sub
