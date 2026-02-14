Attribute VB_Name = "ModCat"
'=============================================================
' Module : ModCat
' Description : Fonctions de recherche liees aux categories comptables
' Dependances : Table cat
'=============================================================
Option Compare Database
Option Explicit

' Retourne le type de categorie comptable (Recette/Depense) pour un identifiant donne
Public Function TypeCat(idCat As Integer) As String
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As DAO.Recordset
    ssql = "select typeCat from cat where id=" & idCat
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)

    If Not rst.EOF Then
        TypeCat = Nz(rst!TypeCat, "")
    Else
        TypeCat = ""
    End If

Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function

' Retourne le sens comptable (Recette/Depense) d'une categorie
Public Function getRDCat(idCat As Integer) As String
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As DAO.Recordset
    ssql = "select rd from cat where id=" & idCat
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)

    If Not rst.EOF Then
        getRDCat = Nz(rst!RD, "")
    Else
        getRDCat = ""
    End If

Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function
