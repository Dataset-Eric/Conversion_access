Attribute VB_Name = "ModCat"
Option Compare Database
Option Explicit

Public Function TypeCat(idCat As Integer) As String
    Dim ssql As String
    Dim rst As New ADODB.Recordset
    ssql = "select typeCat from cat where id=" & idCat
    rst.Open ssql, CurrentProject.Connection, adOpenStatic, adLockReadOnly
    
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
    Dim rst As New ADODB.Recordset
    ssql = "select rd from cat where id=" & idCat
    rst.Open ssql, CurrentProject.Connection, adOpenStatic, adLockReadOnly
    
    If Not rst.EOF Then
        getRDCat = rst!RD
    Else
        getRDCat = ""
    End If
    
    rst.Close
    Set rst = Nothing
End Function
