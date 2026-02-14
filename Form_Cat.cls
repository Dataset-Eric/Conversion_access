VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Cat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub BtnAcutaliser_Click()
On Error GoTo erreur
    Me.Requery
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub cbocat_AfterUpdate()
    On Error GoTo erreur
    ' Rechercher l'enregistrement correspondant au contr�le.
    Dim rs As Object
    If Not IsNull(Me.cboCat) Then
        Set rs = Me.Recordset.Clone
        rs.FindFirst "[Id] = " & str(Me![cboCat])
        Me.Bookmark = rs.Bookmark
    End If
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Exit Sub
End Sub



Private Sub cboLib_AfterUpdate()
On Error GoTo erreur
    ' Rechercher l'enregistrement correspondant au contr�le.
    Dim rs As Object
    If Not IsNull(Me.cboLib) Then
        Set rs = Me.Recordset.Clone
        rs.FindFirst "[Id] = " & str(Me![cboLib])
        Me.Bookmark = rs.Bookmark
    End If
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Exit Sub
End Sub

Private Sub btnPer_Click()
On Error GoTo Err_btnPer_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "Date"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnPer_Click:
    Exit Sub

Err_btnPer_Click:
    MsgBox Err.Description
    Resume Exit_btnPer_Click
    
End Sub
Private Sub btnRrefresh_Click()
On Error GoTo Err_btnRrefresh_Click


    DoCmd.RunCommand acCmdRefresh

Exit_btnRrefresh_Click:
    Exit Sub

Err_btnRrefresh_Click:
    MsgBox Err.Description
    Resume Exit_btnRrefresh_Click
    
End Sub
Private Sub btnCat_Click()
On Error GoTo Err_btnCat_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmCat"
    DoCmd.OpenForm stDocName
    DoCmd.FindRecord Me.Cpte

Exit_btnCat_Click:
    Exit Sub

Err_btnCat_Click:
    MsgBox Err.Description
    Resume Exit_btnCat_Click
    
End Sub
