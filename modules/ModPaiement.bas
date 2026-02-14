Attribute VB_Name = "ModPaiement"
'=============================================================
' Module : ModPaiement
' Description : Validation des codes de paiement (VCS = Virement Communication Structuree)
' Notes : Le VCS belge est un code a 12 chiffres dont les 2 derniers sont le reste modulo 97
'=============================================================
Option Compare Database
Option Explicit

' Valide un code VCS (12 chiffres, modulo 97). Retourne True si le code est valide
Public Function FctVCS(ByVal Code As String) As Boolean
    On Error GoTo erreur
    Dim VCS As String
    Dim digit As Integer
    
    'on efface les / si il y en a
    VCS = Trim(Replace(Code, "/", ""))
    
    If Len(VCS) <> VCS_LONGUEUR Then
        MsgBox "la longueur du VCS est incorrect"
        FctVCS = False
        Exit Function
    Else
        If Not IsNumeric(VCS) Then
            MsgBox "le code VCS n'est pas num�ric"
            FctVCS = False
        Else
            digit = Val(Right(VCS, VCS_DIGITS_CONTROLE))
            If ResteModulo97(Left(VCS, VCS_DIGITS_BASE)) = digit Then
                FctVCS = True
            Else
                FctVCS = False
            End If
        End If
    End If
    
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

' Calcule le reste de la division modulo 97 d'une chaine numerique (algorithme digit par digit)
Function ResteModulo97(ByVal str As String) As Integer
    On Error GoTo erreur
    Dim I As Integer
    Dim Reste As Integer

    Reste = 0
    For I = 0 To Len(str) - 1
        Reste = (Reste * 10 + CInt(Mid(str, I + 1, 1))) Mod VCS_MODULO
    Next I

    ResteModulo97 = Reste

Fin:
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function
