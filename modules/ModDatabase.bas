Attribute VB_Name = "ModDatabase"
'=============================================================
' Module : ModDatabase
' Description : Fonctions utilitaires generiques d'acces aux donnees
'   - Lookup de valeur unique par SQL
'   - Lookup par identifiant
'   - Lookup de total/somme
'   - Echappement de chaines pour SQL
'=============================================================
Option Compare Database
Option Explicit

' Retourne une valeur unique depuis une requete SQL
' Gere le cas EOF et Null avec une valeur par defaut
Public Function LookupSQL(ByVal sSQL As String, ByVal sChamp As String, ByVal vDefaut As Variant) As Variant
    On Error GoTo erreur
    Dim rst As DAO.Recordset
    Set rst = CurrentDb.OpenRecordset(sSQL, dbOpenSnapshot)

    If Not rst.EOF Then
        LookupSQL = Nz(rst(sChamp), vDefaut)
    Else
        LookupSQL = vDefaut
    End If

Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function
erreur:
    LookupSQL = vDefaut
    Resume Fin
End Function

' Retourne la valeur d'un champ pour un enregistrement identifie par Id (entier)
Public Function LookupParId(ByVal sTable As String, ByVal lId As Long, ByVal sChamp As String, Optional ByVal vDefaut As Variant = "") As Variant
    Dim sSQL As String
    sSQL = "SELECT " & sChamp & " FROM " & sTable & " WHERE id=" & lId
    LookupParId = LookupSQL(sSQL, sChamp, vDefaut)
End Function

' Retourne un total (SUM) depuis une requete SQL, avec arrondi optionnel
Public Function TotalSQL(ByVal sSQL As String, Optional ByVal iDecimales As Integer = -1) As Double
    On Error GoTo erreur
    Dim rst As DAO.Recordset
    Set rst = CurrentDb.OpenRecordset(sSQL, dbOpenSnapshot)

    If Not rst.EOF Then
        If Not IsNull(rst(0)) Then
            If iDecimales >= 0 Then
                TotalSQL = Round(rst(0), iDecimales)
            Else
                TotalSQL = rst(0)
            End If
        Else
            TotalSQL = 0
        End If
    Else
        TotalSQL = 0
    End If

Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function
erreur:
    TotalSQL = 0
    Resume Fin
End Function

' Echappe les apostrophes dans une chaine pour utilisation dans du SQL
' Ex: "l'homme" -> "l''homme"
Public Function EchapperSQL(ByVal sValeur As String) As String
    EchapperSQL = Replace(sValeur, "'", "''")
End Function

' Formate une date pour une clause WHERE SQL Access (#MM/dd/yyyy#)
Public Function FormatDateSQL(ByVal dDate As Date) As String
    FormatDateSQL = "#" & Format(dDate, FORMAT_DATE_SQL) & "#"
End Function
