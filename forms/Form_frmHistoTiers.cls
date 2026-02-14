VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmHistoTiers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub chkPaye_AfterUpdate()
    On Error GoTo erreur
    Dim SF As Object
    Set SF = Me.HistoTiers2
    If Me.chkPaye = True Then
        SF.Form.FilterOn = False
    Else
        SF.Form.Filter = "payé=" & chkPaye
        SF.Form.FilterOn = True
    End If
    SF.Requery
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub Form_Load()
    Call chkPaye_AfterUpdate
    Me.Modifiable8.SetFocus
End Sub

Private Sub Modifiable8_AfterUpdate()
    On Error GoTo erreur
    Call RechTiers
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
Private Sub RechTiers()
    On Error GoTo erreur
    ' Rechercher l'enregistrement correspondant au contrôle.
    Dim rs As Object
    Me.FilterOn = False
    Set rs = Me.Recordset.Clone
    rs.FindFirst "[id] = " & str(Me![Modifiable8])
    If Not rs.NoMatch Then
        Me.Bookmark = rs.Bookmark
    End If

Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
Private Sub btndate_Click()
On Error GoTo Err_btndate_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "filtreRapp08"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btndate_Click:
    Exit Sub

Err_btndate_Click:
    MsgBox Err.Description
    Resume Exit_btndate_Click
    
End Sub
Private Sub btnTiers_Click()
On Error GoTo Err_btnTiers_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmTiers"
    
    DoCmd.OpenForm stDocName
    DoCmd.FindRecord Me.Ref
    
    
Exit_btnTiers_Click:
    Exit Sub

Err_btnTiers_Click:
    MsgBox Err.Description
    Resume Exit_btnTiers_Click
    
End Sub
Private Sub btnActualiser_Click()
On Error GoTo Err_btnActualiser_Click


    DoCmd.RunCommand acCmdRefresh
    Me.Requery
    Call RechTiers
Exit_btnActualiser_Click:
    Exit Sub

Err_btnActualiser_Click:
    MsgBox Err.Description
    Resume Exit_btnActualiser_Click
    
End Sub
