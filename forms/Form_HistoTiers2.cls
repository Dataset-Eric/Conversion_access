VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_HistoTiers2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : HistoTiers2
' Description : Historique des tiers avec navigation vers le detail
'               des achats, ventes et paiements
' Dependances : Formulaires Date, AchatsVentes, FinPrinc, Table Jou
'=============================================================
Option Compare Database
Option Explicit

' Ouvre le formulaire de selection de date
Private Sub cmdDate_Click()
On Error GoTo Err_cmdDate_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "Date"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_cmdDate_Click:
    Exit Sub

Err_cmdDate_Click:
    MsgBox Err.Description
    Resume Exit_cmdDate_Click
    
End Sub

' Double-clic sur une piece pour ouvrir le formulaire d'achat, vente ou paiement
Private Sub Piece_DblClick(Cancel As Integer)
    On Error GoTo erreur
    Dim rst As DAO.Recordset
    Dim ssql As String
    Dim TypeJou As String
    
    ssql = "Select codeJ,TypeJ from Jou where codeJ='" & EchapperSQL(Me.JOURNAL) & "'"
    
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    TypeJou = rst!TYPEJ
    
    If TypeJou = "A" Or TypeJou = "V" Then
        DoCmd.OpenForm "AchatsVentes", acNormal, , "CodeJ='" & EchapperSQL(Me.JOURNAL) & "'"
        DoCmd.FindRecord Me.Piece
    ElseIf TypeJou = "F" Then
        DoCmd.OpenForm "FinPrinc", acNormal, , "codeJ='" & EchapperSQL(Me.JOURNAL) & "'"
        DoCmd.FindRecord Me.Piece
    Else
        MsgBox "Type du journal manquant ou inconnu !"
    End If
    
Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
