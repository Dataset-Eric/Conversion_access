VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmRem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmRem
' Description : Gestion des remarques et echeances sur les
'               documents de vente (reference, date echeance)
' Dependances : frmVentes, frmPiedsV, frmLigneV
'=============================================================
Option Compare Database
Option Explicit

' Verifier la date d'echeance apres modification
Private Sub DateEch_AfterUpdate()
    Call V�rifDateEch
End Sub

' Controler que la date d'echeance n'est pas anterieure a la date du document
Private Sub V�rifDateEch()
    If Me.DateEch < Forms!frmventes.Form!frmPiedsV!Date Then
        MsgBox "Attention, la date d'�ch�ance est inf�rieur � la date du document"
        Me.Ref.SetFocus
        Me.DateEch.SetFocus
    End If
End Sub

' Verifier la date d'echeance a la perte de focus
Private Sub DateEch_LostFocus()
    V�rifDateEch
End Sub

' Verifier la date d'echeance avant la sauvegarde
Private Sub Form_BeforeUpdate(Cancel As Integer)
    Call V�rifDateEch
End Sub

' Deplacer le focus vers les lignes de vente apres saisie de la reference
Private Sub Ref_AfterUpdate()
    Forms!frmventes.Form!frmLigneV.SetFocus
    Forms!frmventes.Form!frmLigneV!DateLiv.SetFocus
End Sub
