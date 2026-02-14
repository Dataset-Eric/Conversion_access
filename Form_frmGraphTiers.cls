VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmGraphTiers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub btnRefresh_Click()
    Me.Requery
    Me.graph1.Requery
End Sub

Private Sub cboTypeTiers_AfterUpdate()
    Me.graph1.Requery
End Sub

Private Sub Debut_AfterUpdate()
    Me.graph1.Requery
End Sub

Private Sub Fin_AfterUpdate()
    Me.graph1.Requery
End Sub


Private Sub Form_Load()
    Me.cboTypeTiers = "F"
End Sub
