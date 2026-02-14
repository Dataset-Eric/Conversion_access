VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_CompteMois"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub btnActualiser_Click()
On Error GoTo erreur
    Me.Requery
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub Modifiable7_AfterUpdate()
    On Error GoTo erreur
    ' Rechercher l'enregistrement correspondant au contrôle.
    Dim rs As Object

    Set rs = Me.Recordset.Clone
    rs.FindFirst "[idType] = '" & Me![Modifiable7] & "'"
    Me.Bookmark = rs.Bookmark
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
Private Sub btnPeriode_Click()
On Error GoTo Err_btnPeriode_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "FiltrePer"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnPeriode_Click:
    Exit Sub

Err_btnPeriode_Click:
    MsgBox Err.Description
    Resume Exit_btnPeriode_Click
    
End Sub
