Attribute VB_Name = "ModuleLiaison"
'=============================================================
' Module : ModuleLiaison
' Description : Gestion de la liaison entre la base front-end (interface) et la base back-end (donnees)
'   La base back-end porte le meme nom que la base courante avec le suffixe "_be"
' Dependances : Microsoft Scripting Runtime (FileSystemObject)
'=============================================================
Option Compare Database
Option Explicit

' Relie toutes les tables de la base back-end a la base courante
' 1. Supprime toutes les tables liees existantes
' 2. Lie toutes les tables non-systeme de la base back-end
Public Sub Liaison()
    On Error GoTo erreur
    Dim nomDb2 As String
    Dim db As DAO.Database
    Dim remoteDb As DAO.Database
    Dim tdf As DAO.TableDef
    Dim remoteTdf As DAO.TableDef
    Dim TableLiees() As String
    Dim I As Integer
    Dim fso As New FileSystemObject

    nomDb2 = AjouterBE()
    If Not fso.FileExists(nomDb2) Then
        MsgBox "Liaison �chou�e, " & nomDb2 & " n'existe pas"
        Exit Sub
    End If

    Set db = CurrentDb

    'Liste des tables li�es courantes
    I = 0
    ReDim TableLiees(0)
    For Each tdf In db.TableDefs
        If (tdf.Attributes And dbAttachedTable) <> 0 Then
            ReDim Preserve TableLiees(I)
            TableLiees(I) = tdf.Name
            I = I + 1
        End If
    Next

    'Suppression des tables li�es
    If I > 0 Then
        Dim J As Integer
        For J = 0 To UBound(TableLiees)
            db.TableDefs.Delete TableLiees(J)
        Next
    End If

    'Liaison des tables depuis la base distante
    Set remoteDb = DBEngine.OpenDatabase(nomDb2)
    For Each remoteTdf In remoteDb.TableDefs
        If (remoteTdf.Attributes And dbSystemObject) = 0 Then
            DoCmd.TransferDatabase acLink, "Microsoft Access", nomDb2, , remoteTdf.Name, remoteTdf.Name
        End If
    Next

    MsgBox "liaison r�ussie"

Fin:
    If Not remoteDb Is Nothing Then
        remoteDb.Close
        Set remoteDb = Nothing
    End If
    Set db = Nothing
    Set fso = Nothing
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Construit le chemin de la base back-end en ajoutant "_be" avant l'extension
' Ex: "MaBase.accdb" -> "MaBase_be.accdb"
Function AjouterBE() As String
    Dim nomDb As String
    Dim pos As Integer

    'Nom de la db avec les tables = nomdb + "_be"
    nomDb = Application.CurrentProject.FullName
    pos = InStrRev(nomDb, ".")
    AjouterBE = Left(nomDb, pos - 1) & "_be." & Right(nomDb, Len(nomDb) - pos)
End Function
