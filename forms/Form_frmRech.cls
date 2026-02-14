VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmRech"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmRech
' Description : Recherche de documents avec filtres par
'               journal, tiers, date et numero de piece
' Dependances : Form ListPieds, Table Tiers
'=============================================================
Option Compare Database
Option Explicit

' Applique les filtres et ouvre le formulaire ListPieds avec les criteres de recherche
Private Sub btnOk_Click()
    On Error GoTo erreur
    Dim fJou As String
    Dim fTiers As String
    Dim fDate As String
    Dim fEch As String
    Dim filtre As String
    Dim fNum As String
    
    'ouvrir formulaire achat et filtrer les enregistrements
    If Me.cboJou <> "" Then
        fJou = "journal='" & EchapperSQL(Me.cboJou) & "'"
    Else
        fJou = "(journal>=""A"" and journal<=""ZZZZZ"")"
    End If
    
    If Me.cboTiers <> "" Then
        fTiers = "tiersid=" & Me.cboTiers
    Else
        fTiers = "(tiersid>=0 and tiersId<=9999999)"
    End If
    
    fDate = "[date]>=#" & Me.txtDateDeb & "# and [date]<=#" & Me.txtDateFin & "#"
    
    fNum = "piece>=" & CLng(txtDe) & " and piece<=" & CLng(txtA)
    
    filtre = fJou & " and " & fTiers & " and " & fDate & " and " & fNum
    
    
    DoCmd.OpenForm "ListPieds", acNormal, , filtre
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
    
End Sub

' Mise a jour du filtre tiers avant changement du cadre de selection
Private Sub cadreTiers_BeforeUpdate(Cancel As Integer)
    On Error GoTo erreur
    Call filtreTiers
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
' Filtre la liste des tiers selon le type selectionne (F/C/P)
Private Sub filtreTiers()
    On Error GoTo erreur
    Dim ssql As String
    Dim tri As String
    
    ssql = "SELECT Tiers.id, Tiers.Ref, Tiers.Nom FROM Tiers"
    tri = " Order by Ref"
    If Me.cadreTiers.Value = 1 Then
        Me.cboTiers.RowSource = ssql & " where typeTiers='F' OR Typetiers='J' or typetiers='M'" & tri
    ElseIf Me.cadreTiers.Value = 2 Then
         Me.cboTiers.RowSource = ssql & " where typeTiers='C'" & tri
    ElseIf Me.cadreTiers.Value = 3 Then
         Me.cboTiers.RowSource = ssql & " where typeTiers='P'" & tri
    End If
    Me.cboTiers.Requery
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


' Ferme le formulaire de recherche
Private Sub btnClose_Click()
On Error GoTo Err_btnClose_Click


    DoCmd.Close

Exit_btnClose_Click:
    Exit Sub

Err_btnClose_Click:
    MsgBox Err.Description
    Resume Exit_btnClose_Click
    
End Sub
