Attribute VB_Name = "ModAbo"
'=============================================================
' Module : ModAbo
' Description : Calculs lies aux abonnements
' Dependances : Table abotmp
'=============================================================
Option Compare Database
Option Explicit

' Calcule le total des montants d'abonnements sur une periode (hors enregistrements ignores)
Public Function TotalAbo(Debut As Date, Fin As Date) As Double
    Dim s As String
    Dim rst As DAO.Recordset
    s = "select sum(montant)as total from abotmp where (date between " & FormatDateSQL(Debut) & " and " & FormatDateSQL(Fin) & ") and ignorer=false"
    Set rst = CurrentDb.OpenRecordset(s, dbOpenSnapshot)
    If Not rst.EOF Then
        If Not IsNull(rst!Total) Then
            TotalAbo = rst!Total
        End If
    End If
    rst.Close
    Set rst = Nothing
End Function
