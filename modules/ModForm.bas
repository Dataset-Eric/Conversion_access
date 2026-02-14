Attribute VB_Name = "ModForm"
'=============================================================
' Module : ModForm
' Description : Utilitaires pour la gestion des formulaires Access
'=============================================================
Option Compare Database
Option Explicit

' Verifie si un objet Access (formulaire, rapport, etc.) est actuellement ouvert
Function IsObjectLoaded(ByVal strObjectName As String, ByVal strObjectType As AcObjectType) As Boolean

    If SysCmd(acSysCmdGetObjectState, strObjectType, strObjectName) <> 0 Then
        ' L'objet est ouvert
        IsObjectLoaded = True
    Else
        ' L'objet n'est pas ouvert
        IsObjectLoaded = False
    End If

End Function
