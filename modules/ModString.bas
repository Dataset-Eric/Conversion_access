Attribute VB_Name = "ModString"
Option Compare Database
Option Explicit

Public Function LireListe(ByVal MaListe As ListBox) As String
    Dim Element As Variant
    Dim Lst As control
    Dim s As String
    
    Set Lst = MaListe
    
    For Each Element In Lst.ItemsSelected
        s = s & Lst.ItemData(Element) & ","
    Next
    
    If Right(s, 1) = "," Then
        s = Left(s, Len(s) - 1)
    End If
    
    
    LireListe = s
    
End Function
