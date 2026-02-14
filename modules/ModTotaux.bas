Attribute VB_Name = "ModTotaux"
Option Compare Database
Option Explicit

Public Function TotalFact(IdPieds As Long) As Double
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As ADODB.Recordset
    ssql = "select sum(total)as tot from lignes inner join pieds "
    ssql = ssql & " on pieds.id=lignes.idpieds where lignes.idPieds=" & IdPieds
    Set rst = New ADODB.Recordset
    rst.Open ssql, CurrentProject.Connection, adOpenStatic, adLockReadOnly
    If Not IsNumeric(rst!Tot) Then
        TotalFact = 0
    Else
        TotalFact = Round(rst!Tot, 2)
        
    End If
    
Fin:
    Exit Function
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Function
Public Function TotTitre(Compte As String) As Double
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As New ADODB.Recordset
    Dim rstDate As New ADODB.Recordset
    
    ssql = "select sum(total) as Tot " & _
    "FROM [date],cat INNER JOIN (Pieds INNER JOIN Lignes ON Pieds.Id=Lignes.idPieds) ON Cat.id=Lignes.cat " & _
    "WHERE Cat.Cpte like '" & Compte & "%' AND (pieds.Date>=[date].[Debut] and pieds.date<=[date].[fin])"
    
    rst.Open ssql, CurrentProject.Connection, adOpenStatic, adLockReadOnly
    
    If rst!Tot <> "" And Not IsNull(rst!Tot) Then
        TotTitre = rst!Tot
    Else
        TotTitre = 0
    End If
Fin:
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function

