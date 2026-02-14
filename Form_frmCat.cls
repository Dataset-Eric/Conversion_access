VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmCat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub btnGroupe_Click()
    On Error GoTo erreur
    DoCmd.OpenForm "frmgroupecompte"
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

Private Sub CmdFermer_Click()
On Error GoTo Err_CmdFermer_Click


    DoCmd.Close

Exit_CmdFermer_Click:
    Exit Sub

Err_CmdFermer_Click:
    MsgBox Err.Description
    Resume Exit_CmdFermer_Click
    
End Sub

Private Sub cpte_AfterUpdate()
    On Error GoTo erreur
    Select Case Left(Cpte, 2)
        Case "60"
            Me.TypeCat = "M"
            Me.RD = "D"
            Me.Taux = "6"
        Case "61"
            Me.TypeCat = "S"
            Me.RD = "D"
            Me.Taux = "21"
        Case "62"
            Me.TypeCat = "R"
            Me.RD = "D"
            Me.Taux = "21"
        Case "70"
            Me.TypeCat = "V"
            Me.RD = "R"
            Me.Taux = "21"
        Case Else
            Me.Taux = "0"
    End Select
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub cpte_DblClick(Cancel As Integer)
    DoCmd.OpenForm "cat", , , "cpte='" & Me.Cpte & "'"
End Sub
Private Sub btnTypecat_Click()
On Error GoTo Err_btnTypecat_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "Type Catégorie"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnTypecat_Click:
    Exit Sub

Err_btnTypecat_Click:
    MsgBox Err.Description
    Resume Exit_btnTypecat_Click
    
End Sub
