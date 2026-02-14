VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FiltreRapp01"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub cboTypeJou_AfterUpdate()
    On Error GoTo erreur
    Dim ssql As String
    If IsNull(Me.cboTypeJou) Then
        ssql = "SELECT [Jou].[CODEJ], [Jou].[JOURNAL], [Jou].[TYPEJ] FROM Jou where TYPEJ<>'F'"
        cboJou.RowSource = ssql
    Else
        ssql = "SELECT [Jou].[CODEJ], [Jou].[JOURNAL], [Jou].[TYPEJ] FROM Jou where [jou].[typeJ]= '" & Me.cboTypeJou & "' and TYPEJ<>'F'"
        cboJou.RowSource = ssql
    End If
    Me.cboJou.Requery
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Exit Sub
End Sub
Private Sub BtnRapport_Click()
On Error GoTo Err_BtnRapport_Click

    Dim stDocName As String
    Dim filtre As String
    
    If Not IsNull(Me.txtAnnee) Then
        filtre = "Annee=" & Me.txtAnnee & " and "
    End If
    
    If Not IsNull(Me.cboTypeJou) Then
        filtre = filtre & " TypeJ='" & Me.cboTypeJou & "' and "
    End If
    
    If Not IsNull(Me.cboJou) Then
        filtre = filtre & "codejou='" & Me.cboJou & "' and "
    End If
    
    If Not IsNull(Me.txtPiece1) Then
        filtre = filtre & "piece>=" & Me.txtPiece1 & " and "
    End If
    
    If Not IsNull(Me.txtPiece2) Then
        filtre = filtre & "piece<=" & Me.txtPiece2
    End If
    
    If Right(filtre, 4) = "and " Then
        filtre = Mid(filtre, 1, Len(filtre) - 4)
    End If
    If Me.Dirty Then Me.Dirty = False
    stDocName = "JournalFact"
    DoCmd.OpenReport stDocName, acPreview, , filtre
    DoCmd.Maximize
    
Exit_BtnRapport_Click:
    Exit Sub

Err_BtnRapport_Click:
    MsgBox Err.Description
    Resume Exit_BtnRapport_Click
    
End Sub
Private Sub txtAnnee_AfterUpdate()
    On Error GoTo erreur
    Me.txtDate1 = "01/01/" & Me.txtAnnee
    Me.txtDate2 = "31/12/" & Me.txtAnnee
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
