Attribute VB_Name = "SupprimerClasses"
Option Compare Database
Option Explicit

Public Sub SupprimerModulesClasse()
    Dim vbProj As Object
    Dim vbComp As Object
    Dim nom As String
    Dim compteur As Long
    Dim liste As String

    Set vbProj = Application.VBE.ActiveVBProject

    ' Parcourir les composants en sens inverse pour suppression
    Dim i As Long
    For i = vbProj.VBComponents.Count To 1 Step -1
        Set vbComp = vbProj.VBComponents(i)
        nom = vbComp.Name

        ' Verifier si le nom commence par "Classe"
        If Left(nom, 6) = "Classe" Then
            ' Type 2 = vbext_ct_ClassModule
            If vbComp.Type = 2 Then
                liste = liste & "  - " & nom & vbCrLf
                vbProj.VBComponents.Remove vbComp
                compteur = compteur + 1
            End If
        End If
    Next i

    If compteur > 0 Then
        MsgBox compteur & " module(s) de classe supprime(s) :" & vbCrLf & vbCrLf & liste, _
               vbInformation, "Suppression terminee"
    Else
        MsgBox "Aucun module de classe commencant par 'Classe' trouve.", _
               vbInformation, "Rien a supprimer"
    End If
End Sub