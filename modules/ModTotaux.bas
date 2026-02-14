Attribute VB_Name = "ModTotaux"
'=============================================================
' Module : ModTotaux
' Description : Calculs de totaux pour les factures et titres comptables
' Dependances : Tables lignes, pieds, cat, [date]
'=============================================================
Option Compare Database
Option Explicit

' Calcule le total TTC d'une facture (somme des lignes pour un pied donne)
Public Function TotalFact(IdPieds As Long) As Double
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As DAO.Recordset
    ssql = "select sum(total)as tot from lignes inner join pieds "
    ssql = ssql & " on pieds.id=lignes.idpieds where lignes.idPieds=" & IdPieds
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    If Not rst.EOF Then
        If Not IsNull(rst!Tot) Then
            TotalFact = Round(rst!Tot, 2)
        Else
            TotalFact = 0
        End If
    Else
        TotalFact = 0
    End If

Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function

erreur:
    MsgBox Err.Description
    Resume Fin
End Function
' Calcule le total des lignes par compte comptable sur la periode definie dans la table [date]
Public Function TotTitre(Compte As String) As Double
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As DAO.Recordset

    ssql = "select sum(total) as Tot " & _
    "FROM [date],cat INNER JOIN (Pieds INNER JOIN Lignes ON Pieds.Id=Lignes.idPieds) ON Cat.id=Lignes.cat " & _
    "WHERE Cat.Cpte like '" & EchapperSQL(Compte) & "%' AND (pieds.Date>=[date].[Debut] and pieds.date<=[date].[fin])"

    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)

    If Not rst.EOF Then
        If Not IsNull(rst!Tot) Then
            TotTitre = rst!Tot
        Else
            TotTitre = 0
        End If
    Else
        TotTitre = 0
    End If
Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function

