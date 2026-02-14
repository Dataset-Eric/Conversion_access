VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FrmTotauxTitre"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub D�tail_DblClick(Cancel As Integer)
    Call CreaTableTotaux
    Call CalculTotalTitre
    Me.Requery
End Sub

Private Sub CreaTableTotaux()
    On Error Resume Next
    CurrentDb.Execute "DROP TABLE TotalTitre", dbFailOnError
    On Error GoTo 0
    CurrentDb.Execute "select cpte, nomcat, typecat, RD, 0/100 as Montant into TotalTitre from cat where titre=true order by cpte", dbFailOnError
End Sub

Private Sub CalculTotalTitre()
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As DAO.Recordset
    Dim Tot As DAO.Recordset
    Set rst = CurrentDb.OpenRecordset("TotalTitre", dbOpenDynaset)
    Do While Not rst.EOF
        ssql = "SELECT Sum(Total) AS Total FROM lignes INNER JOIN Cat ON Cat.id=Lignes.Cat WHERE cat.Cpte like '" & rst!Cpte & "*'"

        Set Tot = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
        If Not Tot.EOF Then
            If Not IsNull(Tot!Total) Then
                rst.Edit
                rst!Montant = Tot!Total
                rst.Update
            End If
        End If
        rst.MoveNext
        Tot.Close
    Loop
Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Set Tot = Nothing
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub




