Attribute VB_Name = "ModForm"
Option Compare Database
Option Explicit

Function IsObjectLoaded(ByVal strObjectName As String, ByVal strObjectType As AcObjectType) As Boolean

    If SysCmd(acSysCmdGetObjectState, strObjectType, strObjectName) <> 0 Then
        ' L'objet est ouvert
        IsObjectLoaded = True
    Else
        ' L'objet n'est pas ouvert
        IsObjectLoaded = False
    End If

End Function
