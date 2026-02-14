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
    Dim ssql As String
    ssql = "select cpte, nomCat, TotTitre(cpte) from TotalTitre"
    CurrentDb.Execute ssql, dbFailOnError
End Sub

Private Sub CreaTableTotaux()
    CurrentDb.Execute " select cpte, nomcat, typecat, RD, 0/100 as Montant into TotalTitre from cat where titre=true order by cpte", dbFailOnError
End Sub

Private Sub CalculTotalTitre()
    Dim ssql As String
    Dim ssql1 As String
    Dim rst As ADODB.Recordset
    Dim Tot As ADODB.Recordset
    Set rst = New ADODB.Recordset
    Set Tot = New ADODB.Recordset
    rst.Open "TotalTitre", CurrentProject.Connection, adOpenDynamic, adLockOptimistic
    Do While Not rst.EOF
        'ssql = "Select sum(Lignes.total) as T FROM [date], Pieds INNER JOIN Lignes INNER JOIN Cat "
        'ssql = ssql & "on Pieds.id=Lignes.idPieds ON Cat.id=Lignes.cat "
        'ssql = ssql & "WHERE (Pieds.date>=[Date].debut AND Pieds.[date]<=[Date].fin) AND Cat.cpt like '" & Trim(rst!Cpte) & "*'"
        'MsgBox ssql
        ssql = "SELECT Sum(Total) AS Total FROM lignes INNER JOIN Cat ON Cat.id=Lignes.Cat WHERE cat.Cpte like '" & rst!Cpte & "*'"
        
        Tot.Open ssql, CurrentProject.Connection, adOpenDynamic, adLockReadOnly
        'MsgBox ssql
        If Tot!Total <> "" And Not IsNull(Tot!Total) Then
            rst!Montant = Tot!Total
            rst.Update
        End If
        rst.MoveNext
        Tot.Close
    Loop
    rst.Close
    Set rst = Nothing
    Set Tot = Nothing
End Sub




