Attribute VB_Name = "ModTable"
Option Compare Database
Option Explicit

Public Function NumSuivant(Tbl As String, champ As String, Jou As String) As Long
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As DAO.Recordset
    ssql = "select max(" & champ & ")as maxnum from " & Tbl & " where journal='" & Jou & "'"
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    If Not rst.EOF Then
        If IsNull(rst!maxnum) Then
            NumSuivant = 1
        Else
            NumSuivant = rst!maxnum + 1
        End If
    Else
        NumSuivant = 0
    End If
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
Public Function Lib(nomTable As String, Id As Integer, nomChamp As String) As String
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As DAO.Recordset
    ssql = "select " & nomChamp & " from " & nomTable & " where id = " & Id
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    If Not rst.EOF Then
        Lib = rst(nomChamp)
    Else
        Lib = "inconnu"
    End If
    
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
