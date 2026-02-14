Attribute VB_Name = "ModVentes"
'=============================================================
' Module : ModVentes
' Description : Fonctions de calcul pour les ventes (TVA, HTVA, totaux, numerotation)
' Dependances : Tables tva, piedsV ; Formulaire frmVentes
'=============================================================
Option Compare Database
Option Explicit

' Retourne le taux de TVA pour un code TVA donne (ex: "A" -> 21%)
Public Function FctTaux(Code As String) As Double
    On Error GoTo erreur
    Dim rst As DAO.Recordset
    Dim ssql As String
    ssql = "select taux from tva where code='" & EchapperSQL(Code) & "'"
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    If Not rst.EOF Then
        FctTaux = Nz(rst!Taux, 0)
    End If

Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

' Ouvre le formulaire frmVentes filtre sur un journal et positionne sur un document
Public Sub RechDoc(Jou As String, Doc As Integer)
    On Error GoTo erreur
    DoCmd.OpenForm "frmVentes", acNormal, , "Jou='" & EchapperSQL(Jou) & "'"
    Forms!frmventes.Form!frmPiedsV.SetFocus
    DoCmd.FindRecord Doc
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Retourne le prochain numero de document (MAX(DOC)+1) pour un journal de vente
Public Function NumPieds(Jou As String) As Integer
    On Error GoTo erreur
    Dim ssql As String
    Dim rst As DAO.Recordset
    ssql = "select max(DOC)as maxnum from piedsV where jou='" & EchapperSQL(Jou) & "'"
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    If Not rst.EOF Then
        If IsNull(rst!maxnum) Then
            NumPieds = 1
        Else
            NumPieds = rst!maxnum + 1
        End If
    Else
        NumPieds = 1
    End If
Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
' Calcule le montant TVA : HTVA * (Taux / 100)
Public Function CalculTva(ByVal Q As Double, ByVal Pu As Double, ByVal Remise As Integer, ByVal Taux As Integer) As Double
    On Error GoTo erreur
    CalculTva = CalculHtva(Q, Pu, Remise) * (Taux / 100)
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

' Calcule le montant HTVA : Quantite * PrixUnitaire - Remise en pourcentage
Public Function CalculHtva(ByVal Q As Double, ByVal Pu As Double, ByVal Remise As Integer) As Double
    On Error GoTo erreur
    CalculHtva = Q * Pu - (Q * Pu * Remise / 100)
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

' Calcule le montant TTC : HTVA + TVA
Public Function CalculTotal(ByVal Q As Double, ByVal Pu As Double, ByVal Remise As Integer, ByVal Taux As Integer) As Double
    On Error GoTo erreur
    CalculTotal = CalculHtva(Q, Pu, Remise) + CalculHtva(Q, Pu, Remise) * (Taux / 100)
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
