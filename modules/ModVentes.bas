Attribute VB_Name = "ModVentes"
Option Compare Database
Option Explicit

Public Function FctTaux(Code As String) As Double
    On Error GoTo erreur
    Dim rst As New ADODB.Recordset
    Dim ssql As String
    ssql = "select taux from tva where code='" & Code & "'"
    rst.Open ssql, CurrentProject.Connection, adOpenStatic, adLockReadOnly
    If Not rst.EOF Then
        FctTaux = rst!Taux
    End If
    
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

Public Sub RechDoc(Jou As String, Doc As Integer)
    On Error GoTo erreur
    DoCmd.OpenForm "frmVentes", acNormal, , "Jou='" & Jou & "'"
    Forms!frmventes.Form!frmPiedsV.SetFocus
    DoCmd.FindRecord Doc
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

Public Function NumPieds(Jou As String) As Integer
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As New ADODB.Recordset
    ssql = "select max(DOC)as maxnum from piedsV where jou='" & Jou & "'"
    rst.Open ssql, CurrentProject.Connection, adOpenDynamic, adLockReadOnly
    If IsNull(rst!maxnum) Then
        NumPieds = 1
    Else
        NumPieds = rst!maxnum + 1
    End If
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
Public Function CalculTva(ByVal Q As Double, ByVal Pu As Double, ByVal Remise As Integer, ByVal Taux As Integer) As Double
    On Error GoTo erreur
    CalculTva = CalculHtva(Q, Pu, Remise) * (Taux / 100)
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

Public Function CalculHtva(ByVal Q As Double, ByVal Pu As Double, ByVal Remise As Integer) As Double
    On Error GoTo erreur
    CalculHtva = Q * Pu - (Q * Pu * Remise / 100)
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

Public Function CalculTotal(ByVal Q As Double, ByVal Pu As Double, ByVal Remise As Integer, ByVal Taux As Integer) As Double
    On Error GoTo erreur
    CalculTotal = CalculHtva(Q, Pu, Remise) + CalculHtva(Q, Pu, Remise) * (Taux / 100)
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
