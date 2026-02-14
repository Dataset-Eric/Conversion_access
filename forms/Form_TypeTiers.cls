VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_TypeTiers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : TypeTiers
' Description : Navigation entre les types de tiers (client/fournisseur)
' Dependances : Table TypeTiers
'=============================================================
Option Compare Database
Option Explicit

' Navigation vers l'enregistrement precedent
Private Sub btnPrec_Click()
On Error GoTo Err_btnPrec_Click


    DoCmd.GoToRecord , , acPrevious

Exit_btnPrec_Click:
    Exit Sub

Err_btnPrec_Click:
    MsgBox Err.Description
    Resume Exit_btnPrec_Click
    
End Sub
' Navigation vers l'enregistrement suivant
Private Sub btnSuivant_Click()
On Error GoTo Err_btnSuivant_Click


    DoCmd.GoToRecord , , acNext

Exit_btnSuivant_Click:
    Exit Sub

Err_btnSuivant_Click:
    MsgBox Err.Description
    Resume Exit_btnSuivant_Click
    
End Sub
' Ferme le formulaire
Private Sub btnClose_Click()
On Error GoTo Err_btnClose_Click


    DoCmd.Close

Exit_btnClose_Click:
    Exit Sub

Err_btnClose_Click:
    MsgBox Err.Description
    Resume Exit_btnClose_Click
    
End Sub
