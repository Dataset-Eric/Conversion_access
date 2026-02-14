VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Lignes Sous-formulaire"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_Lignes Sous-formulaire
' Description : Dôtail des lignes comptables (achats/ventes)
'               Gestion des catégories, calcul TVA par ligne
' Sous-formulaire de : frmPieds (achats/ventes)
' Dépendances : frmPieds, tables Lignes/Cat
'=============================================================
Option Compare Database
Option Explicit
Dim premiereLigne As Boolean

Private Sub cbocat_AfterUpdate()
    Call majTvaFlag
End Sub

Private Sub majTvaFlag()
    On Error GoTo erreur
    Dim rst As DAO.Recordset
    Dim ssql As String
    If Not IsNull(Me.cboCat.Value) Then
        ssql = "select * from cat where id=" & Me.cboCat
        Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
        'If rst!RD = "D" Then
        '    Me.flag = True
        'Else
        '    Me.flag = False
        'End If
        Me.Taux = rst!Taux
    End If
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
Private Function PremLigne() As Boolean
    On Error GoTo erreur
    If Me.RecordsetClone.RecordCount = 0 Then
        PremLigne = True
    Else
        PremLigne = False
    End If
    Set rst = Nothing
Fin:
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function

Private Sub cboCat_Enter()
    On Error GoTo erreur
    Me.cboCat.Requery
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub cboCat_GotFocus()
    On Error GoTo erreur
    If IsNull(Me.cboCat.Value) Then
        If Forms!frmPieds.CptDef <> "" Then
            If PremLigne = True Then
                Me.cboCat.Value = Forms!frmPieds.CptDef
                cbocat_AfterUpdate
            End If
        End If
    End If
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub Htva_AfterUpdate()
    On Error GoTo erreur
    Me.Tva = Me.Htva * (Me.Taux / 100)
    Me.Total = Me.Htva + Me.Tva
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub Taux_AfterUpdate()
    On Error GoTo erreur
    Me.Tva = Me.Htva * (Me.Taux / 100)
    Me.Total = Me.Htva + Me.Tva
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
Private Sub btnCat_Click()
On Error GoTo Err_btnCat_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmCat"
    DoCmd.OpenForm stDocName, , , stLinkCriteria
    DoCmd.GoToRecord acDataForm, stDocName, acLast
    DoCmd.GoToRecord acDataForm, stDocName, acNewRec
Exit_btnCat_Click:
    Exit Sub

Err_btnCat_Click:
    MsgBox Err.Description
    Resume Exit_btnCat_Click
    
End Sub
