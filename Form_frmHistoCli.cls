VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmHistoCli"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub Cle1_DblClick(Cancel As Integer)
    Call RechDoc(Me.Jou, Me.Doc)
End Sub

Private Sub Date_DblClick(Cancel As Integer)
    Call RechDoc(Me.Jou, Me.Doc)
End Sub

Private Sub DateEch_DblClick(Cancel As Integer)
    Call RechDoc(Me.Jou, Me.Doc)
End Sub

Private Sub Doc_DblClick(Cancel As Integer)
    Call RechDoc(Me.Jou, Me.Doc)
End Sub

Private Sub Id_DblClick(Cancel As Integer)
     Call RechDoc(Me.Jou, Me.Doc)
End Sub

Private Sub Jou_DblClick(Cancel As Integer)
    Call RechDoc(Me.Jou, Me.Doc)
End Sub

Private Sub Ref_DblClick(Cancel As Integer)
   Call RechDoc(Me.Jou, Me.Doc)
End Sub
