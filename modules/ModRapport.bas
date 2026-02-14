Attribute VB_Name = "ModRapport"
'=============================================================
' Module : ModRapport
' Description : Utilitaires pour les rapports Access
'=============================================================
Option Compare Database
Option Explicit

' Determine si la page courante est la derniere page du rapport
Public Function DernPage(PageCourante As Integer, PageTotal As Integer) As Boolean
On Error GoTo erreur
    If PageCourante = PageTotal Then
        DernPage = True
    Else
        DernPage = False
    End If
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
