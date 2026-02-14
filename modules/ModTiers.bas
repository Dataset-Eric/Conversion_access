Attribute VB_Name = "ModTiers"
Option Compare Database
Option Explicit

Public Function CatDefaut(IdTiers As Integer) As Integer
    On Error GoTo erreur
    Dim rst As DAO.Recordset
    Dim ssql As String
    ssql = "select cpt from tiers where id=" & IdTiers
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    
    If Not rst.EOF And Not IsNull(rst!Cpt) Then
        CatDefaut = rst!Cpt
    Else
        CatDefaut = 0
    End If
    
Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function

Public Function TypeTiers(ByVal IdTiers As Integer) As String
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As DAO.Recordset

    ssql = "select typetiers from tiers where id=" & IdTiers
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)

    If Not rst.EOF Then
        TypeTiers = Nz(rst!TypeTiers, "")
    Else
        TypeTiers = ""
    End If

Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function

Public Function RechTypeJouTiers(ByVal TypeTiers As String) As String
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As DAO.Recordset

    ssql = "select typeJou from typeTiers where typeTiers='" & TypeTiers & "'"
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)

    If Not rst.EOF Then
        RechTypeJouTiers = Nz(rst!TypeJou, "")
    Else
        RechTypeJouTiers = ""
    End If

Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function

Public Function isValidTypeJou(ByVal IdTiers As Integer, ByVal TypeJou As String) As Boolean
    On Error GoTo erreur
    Dim lTypeTiers As String
    Dim lTypeJouTiers As String

    lTypeTiers = TypeTiers(IdTiers)
    If lTypeTiers = "" Then
        MsgBox "Le type de tiers n'existe pas, veuillez le compl�ter"
        isValidTypeJou = False
        Exit Function
    End If

    lTypeJouTiers = RechTypeJouTiers(lTypeTiers)
    If lTypeJouTiers = "" Then
        MsgBox "Le type de journal du type de tiers n'existe pas, veuillez le compl�ter"
        isValidTypeJou = False
        Exit Function
    End If
    
    If lTypeJouTiers <> TypeJou Then
        MsgBox "Attention le type de journal " & TypeJou & " n'est pas correct par rapport au type de journal du tiers " & lTypeJouTiers
        isValidTypeJou = False
    Else
        isValidTypeJou = True
    End If

Fin:
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function

Public Function getRDTiers(ByVal TypeTiers As String) As String
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As DAO.Recordset
    ssql = "select rd from TypeTiers where typeTiers='" & TypeTiers & "'"
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)

    If Not rst.EOF Then
        getRDTiers = Nz(rst!RD, "")
    Else
        getRDTiers = ""
    End If

Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function


