VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmRem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub DateEch_AfterUpdate()
    Call VérifDateEch
End Sub

Private Sub VérifDateEch()
    If Me.DateEch < Forms!frmventes.Form!frmPiedsV!Date Then
        MsgBox "Attention, la date d'échéance est inférieur à la date du document"
        Me.Ref.SetFocus
        Me.DateEch.SetFocus
    End If
End Sub

Private Sub DateEch_LostFocus()
    VérifDateEch
End Sub

Private Sub Form_BeforeUpdate(Cancel As Integer)
    Call VérifDateEch
End Sub

Private Sub Ref_AfterUpdate()
    Forms!frmventes.Form!frmLigneV.SetFocus
    Forms!frmventes.Form!frmLigneV!DateLiv.SetFocus
End Sub
