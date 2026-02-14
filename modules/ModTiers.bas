Attribute VB_Name = "ModTiers"
'=============================================================
' Module : ModTiers
' Description : Fonctions de recherche et validation liees aux tiers (clients/fournisseurs)
' Dependances : Tables tiers, typeTiers
'=============================================================
Option Compare Database
Option Explicit

' Retourne la categorie comptable par defaut (champ Cpt) d'un tiers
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

' Retourne le type de tiers (ex: Client, Fournisseur) pour un identifiant donne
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

' Recherche le type de journal associe a un type de tiers (table typeTiers)
Public Function RechTypeJouTiers(ByVal TypeTiers As String) As String
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As DAO.Recordset

    ssql = "select typeJou from typeTiers where typeTiers='" & EchapperSQL(TypeTiers) & "'"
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

' Verifie la coherence entre un tiers et un type de journal :
'   1. Le tiers doit avoir un type (TypeTiers)
'   2. Ce type doit avoir un journal associe (TypeJou)
'   3. Ce journal doit correspondre au journal en parametre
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

' Retourne le sens comptable (Recette/Depense) associe a un type de tiers
Public Function getRDTiers(ByVal TypeTiers As String) As String
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As DAO.Recordset
    ssql = "select rd from TypeTiers where typeTiers='" & EchapperSQL(TypeTiers) & "'"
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


