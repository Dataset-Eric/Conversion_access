Attribute VB_Name = "MajReferences"
Option Compare Database
Option Explicit

' Met a jour la reference ADO 2.1 vers ADO 6.1
' et supprime les references ADOX/ADO devenues inutiles
' A executer une fois dans Access 365 via Ctrl+G : MajReferencesADO
Public Sub MajReferencesADO()
    Dim ref As Reference
    Dim refsASupprimer() As String
    Dim I As Integer
    Dim msg As String

    I = 0
    ReDim refsASupprimer(0)

    ' Lister les references ADO/ADOX a supprimer
    For Each ref In References
        Select Case ref.Name
            Case "ADODB"    ' Microsoft ActiveX Data Objects
                ReDim Preserve refsASupprimer(I)
                refsASupprimer(I) = ref.GUID
                I = I + 1
                msg = msg & "Supprime : " & ref.Name & " " & ref.Major & "." & ref.Minor & vbCrLf
            Case "ADOX"     ' Microsoft ADO Ext. for DDL
                ReDim Preserve refsASupprimer(I)
                refsASupprimer(I) = ref.GUID
                I = I + 1
                msg = msg & "Supprime : " & ref.Name & " " & ref.Major & "." & ref.Minor & vbCrLf
        End Select
    Next

    ' Supprimer les anciennes references
    If I > 0 Then
        Dim J As Integer
        For J = 0 To UBound(refsASupprimer)
            References.Remove References(refsASupprimer(J))
        Next
    End If

    msg = msg & vbCrLf & "Les references ADO/ADOX ont ete supprimees." & vbCrLf
    msg = msg & "Le code utilise maintenant uniquement DAO (natif Access 365)."

    MsgBox msg, vbInformation, "Mise a jour des references"
End Sub
