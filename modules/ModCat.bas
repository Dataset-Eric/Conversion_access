Attribute VB_Name = "ModCat"
Option Compare Database
Option Explicit

Public Function TypeCat(idCat As Integer) As String
    Dim ssql As String
    Dim rst As DAO.Recordset
    ssql = "select typeCat from cat where id=" & idCat
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    
    If Not rst.EOF Then
        TypeCat = rst!TypeCat
    Else
        TypeCat = ""
    End If
    
    rst.Close
    Set rst = Nothing
End Function

Public Function getRDCat(idCat As Integer) As String
    Dim ssql As String
    Dim rst As DAO.Recordset
    ssql = "select rd from cat where id=" & idCat
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    
    If Not rst.EOF Then
        getRDCat = rst!RD
    Else
        getRDCat = ""
    End If
    
    rst.Close
    Set rst = Nothing
End Function
