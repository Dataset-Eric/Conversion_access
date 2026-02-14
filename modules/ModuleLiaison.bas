Attribute VB_Name = "ModuleLiaison"
Option Compare Database
Option Explicit

Public Sub Liaison()
    On Error GoTo erreur
    Dim nomDb As String
    Dim nomDb2 As String
    Dim pos As Integer
    Dim ext As String
    Dim cnn As New ADODB.Connection
    Dim Cat As New ADOX.Catalog
    Dim CurCat As New ADOX.Catalog
    Dim T1 As ADOX.Table
    Dim T2 As ADOX.Table
    Dim Tbls As ADOX.Tables
    Dim TableLiees() As String
    Dim I As Integer
    Dim fso As New FileSystemObject

    nomDb2 = AjouterBE()
    If Not fso.FileExists(nomDb2) Then
        MsgBox "Liaison échouée, " & nomDb2 & " n'existe pas"
        Exit Sub
    End If
    
    'Liste des tables liées courante
    CurCat.ActiveConnection = CurrentProject.Connection
    Set Tbls = CurCat.Tables

    I = 0
    ReDim TableLiees(0)
    For Each T1 In Tbls
        If T1.Type = "LINK" Then
            ReDim Preserve TableLiees(I)
            TableLiees(I) = T1.Name
            I = I + 1
        End If
    Next
    
    'Suppression des tables liées
    If TableLiees(0) <> "" Then
        For I = 0 To UBound(TableLiees)
            Tbls.Delete TableLiees(I)
        Next
    End If
    
    cnn.Open "Provider=Microsoft.ACE.OLEDB.12.0;Data Source='" & nomDb2 & "';"

    Set Cat.ActiveConnection = cnn
    For Each T2 In Cat.Tables
        If T2.Type = "TABLE" Then
            DoCmd.TransferDatabase acLink, "Microsoft Access", nomDb2, , T2.Name, T2.Name
        End If
    Next
    
    MsgBox "liaison réussie"
    
    cnn.Close
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Function AjouterBE() As String
    Dim nomDb As String
    Dim pos As Integer
    
    'Nom de la db avec les tables = nomdb + "_be"
    nomDb = Application.CurrentProject.FullName
    pos = InStrRev(nomDb, ".")
    AjouterBE = Left(nomDb, pos - 1) & "_be." & Right(nomDb, Len(nomDb) - pos)
End Function
