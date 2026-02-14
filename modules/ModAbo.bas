Attribute VB_Name = "ModAbo"
Option Compare Database
Option Explicit

Public Function TotalAbo(Debut As Date, Fin As Date) As Double
    Dim s As String
    Dim rst As New ADODB.Recordset
    s = "select sum(montant)as total from abotmp where (date between #" & Debut & "# and #" & Fin & "#) and ignorer=false"
    Debug.Print s
    rst.Open s, CurrentProject.Connection, adOpenStatic, adLockReadOnly
    If Not rst.EOF Then
        If Not IsNull(rst!Total) Then
            TotalAbo = rst!Total
        End If
    End If
    rst.Close
    Set rst = Nothing
End Function
