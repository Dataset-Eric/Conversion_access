Attribute VB_Name = "ModTiers"
Option Compare Database
Option Explicit

Public Function CatDefaut(IdTiers As Integer) As Integer
    On Error GoTo erreur
    Dim rst As New ADODB.Recordset
    Dim ssql As String
    ssql = "select cpt from tiers where id=" & IdTiers
    rst.Open ssql, CurrentProject.Connection, adOpenStatic, adLockReadOnly
    
    If Not rst.EOF And Not IsNull(rst!Cpt) Then
        CatDefaut = rst!Cpt
    Else
        CatDefaut = 0
    End If
    
    rst.Close
    Set rst = Nothing
    
Fin:
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function

Public Function TypeTiers(ByVal IdTiers As Integer) As String
    Dim ssql As String
    Dim rst As New ADODB.Recordset
    
    ssql = "select typetiers from tiers where id=" & IdTiers
    rst.Open ssql, CurrentProject.Connection, adOpenStatic, adLockReadOnly
    
    If Not rst.EOF Then
        TypeTiers = rst!TypeTiers
    Else
        TypeTiers = ""
    End If
    
    rst.Close
    Set rst = Nothing
End Function

Public Function RechTypeJouTiers(ByVal TypeTiers As String) As String
    Dim ssql As String
    Dim rst As New ADODB.Recordset
    
    ssql = "select typeJou from typeTiers where typeTiers='" & TypeTiers & "'"
    rst.Open ssql, CurrentProject.Connection, adOpenStatic, adLockReadOnly
    
    If Not rst.EOF Then
        RechTypeJouTiers = rst!TypeJou
    Else
        RechTypeJouTiers = ""
    End If
    
    rst.Close
    Set rst = Nothing
End Function

Public Function isValidTypeJou(ByVal IdTiers As Integer, ByVal TypeJou As String) As Boolean
    Dim lTypeTiers As String
    Dim lTypeJouTiers As String
    
    lTypeTiers = TypeTiers(IdTiers)
    If lTypeTiers = "" Then
        MsgBox "Le type de tiers n'existe pas, veuillez le compléter"
        isValidTypeJou = False
    End If
    
    lTypeJouTiers = RechTypeJouTiers(lTypeTiers)
    If lTypeJouTiers = "" Then
        MsgBox "Le type de journal du type de tiers n'existe pas, veuillez le compléter"
        isValidTypeJou = False
    End If
    
    If lTypeJouTiers <> TypeJou Then
        MsgBox "Attention le type de journal " & TypeJou & " n'est pas correct par rapport au type de journal du tiers " & lTypeJouTiers
        isValidTypeJou = False
    Else
        isValidTypeJou = True
    End If
    
End Function

Public Function getRDTiers(ByVal TypeTiers) As String
    Dim ssql As String
    Dim rst As New ADODB.Recordset
    ssql = "select rd from TypeTiers where typeTiers='" & TypeTiers & "'"
    rst.Open ssql, CurrentProject.Connection, adOpenStatic, adLockReadOnly
    
    If Not rst.EOF Then
        getRDTiers = rst!RD
    Else
        getRDTiers = ""
    End If
    
    rst.Close
    Set rst = Nothing
End Function


