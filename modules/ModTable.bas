Attribute VB_Name = "ModTable"
'=============================================================
' Module : ModTable
' Description : Fonctions generiques d'acces aux tables (numerotation, libelles)
'=============================================================
Option Compare Database
Option Explicit

' Retourne le prochain numero disponible (MAX+1) pour un champ donne, filtre par journal
Public Function NumSuivant(Tbl As String, champ As String, Jou As String) As Long
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As DAO.Recordset
    ssql = "select max(" & champ & ")as maxnum from " & Tbl & " where journal='" & EchapperSQL(Jou) & "'"
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    If Not rst.EOF Then
        If IsNull(rst!maxnum) Then
            NumSuivant = 1
        Else
            NumSuivant = rst!maxnum + 1
        End If
    Else
        NumSuivant = 1
    End If
Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
' Retourne la valeur d'un champ pour un enregistrement identifie par Id (lookup generique)
Public Function Lib(nomTable As String, Id As Integer, nomChamp As String) As String
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As DAO.Recordset
    ssql = "select " & nomChamp & " from " & nomTable & " where id = " & Id
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    If Not rst.EOF Then
        Lib = Nz(rst(nomChamp), "inconnu")
    Else
        Lib = "inconnu"
    End If

Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
