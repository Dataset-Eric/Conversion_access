VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmComptageFondCaisse"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub CodeTypePaiem_AfterUpdate()
    If (Not IsNull(Me.CodeTypePaiem)) Then
        Me.Unite = Me.CodeTypePaiem.Column(2)
        Me.Qte.SetFocus
    End If
End Sub

Private Sub Qte_AfterUpdate()
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
    
6




































































66


Me.Total = Me.Qte * Unite
End Sub
Private Sub btnComptageAjout_Click()
On Error GoTo Err_btnComptageAjout_Click

    Dim stDocName As String
    stDocName = "ComptageAjoutFc"
    CurrentDb.Execute stDocName, dbFailOnError
    Me.Requery
    
Exit_btnComptageAjout_Click:
    Exit Sub

Err_btnComptageAjout_Click:
    MsgBox Err.Description
    Resume Exit_btnComptageAjout_Click
    
End Sub
Private Sub btnTypeArgent_Click()
On Error GoTo Err_btnTypeArgent_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "TypeArgent"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnTypeArgent_Click:
    Exit Sub

Err_btnTypeArgent_Click:
    MsgBox Err.Description
    Resume Exit_btnTypeArgent_Click
    
End Sub
