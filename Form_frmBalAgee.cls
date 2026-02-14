VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmBalAgee"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub btnOk_Click()

End Sub
Private Sub Testzones()
    Dim s As String
    s = ""
    If IsNull(Me.cboRapport) Then
        s = "Choisissez un type de rapport" & vbCrLf
        Me.cboRapport.SetFocus
    End If
    
    If IsNull(Me.cboAnnee) Then
        s = s & "Choisissez une ann�e" & vbCrLf
        Me.cboAnnee.SetFocus
    End If
    
    If IsNull(Me.txtDateRef) Then
        s = s & "Choisissez une date de ref�rence" & vbCrLf
        Me.txtDateRef.SetFocus
    End If
    
    If IsNull(Me.cboTiersDe) Then
        s = s & "Choisissez un tiers de d�but" & vbCrLf
        Me.cboTiersDe.SetFocus
    End If
    
    If IsNull(Me.cboTiersA) Then
        s = s & "Choisissez un tiers de fin" & vbCrLf
        Me.cboTiersA.SetFocus
    End If
    
    If IsNull(Me.cboTypeTiers) Then
        s = s & "Choisissez un type de tiers" & vbCrLf
        Me.cboTypeTiers.SetFocus
    End If
    
    If s <> "" Then
        MsgBox s
    End If
End Sub

Private Sub btnetat_Click()
    Call Testzones
    If Me.Dirty Then Me.Dirty = False
    'Balance Agee
    If Me.cboRapport = 1 Then
        If Me.chkLettrage = True Then
            If Me.chkDet = True Then
                'Balance Agee D�taill� avec lettrage
                DoCmd.OpenReport "BalageeDet", acViewPreview
            Else
                'Balance Ag�e Total avec lettrage
                DoCmd.OpenReport "BalageeTot", acViewPreview
            End If
        Else
            If Me.chkDet = True Then
                'Balance Ag�e D�tail sans lettrage
                DoCmd.OpenReport "BalageeDet", acViewPreview, , "pay�=0"
            Else
                'Balance Ag�e Total sans lettrage
                DoCmd.OpenReport "balageeTot", acViewPreview, , "pay�=0"
            End If
        End If
    End If
End Sub

Private Sub cboTiersDe_AfterUpdate()
    'MsgBox Me.cboTiersDe
End Sub

Private Sub cboTypeTiers_AfterUpdate()
    On Error GoTo erreur
    Dim s As String
    Dim rst As New ADODB.Recordset
    s = "select ref, nom , typetiers, id from tiers where typetiers='" & Me.cboTypeTiers & "' order by ref"
    'Filtre les combos tiers sur le type de tiers
    Me.cboTiersDe.RowSource = s
    Me.cboTiersA.RowSource = s
    'Rechercher le premier tiers du filtre
    rst.Open s, CurrentProject.Connection, adOpenStatic, adLockReadOnly
    rst.MoveFirst
    Me.cboTiersDe.Value = rst!Ref
    'Rechercher le dernier tiers
    rst.MoveLast
    Me.cboTiersA.Value = rst!Ref
    Me.cboTiersDe.Requery
    Me.cboTiersA.Requery

Fin:
    rst.Close
    Set rst = Nothing
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

Private Sub Commande13_Click()
    DoCmd.Close
End Sub

Private Sub Form_Current()
    DoCmd.Restore
End Sub
Private Sub btnForm_Click()
On Error GoTo Err_btnForm_Click

    Dim stDocName As String
    Dim stLinkCriteria As String
    
    stDocName = "frmBalAgee2"
    
    If Me.chkLettrage Then
        Me.ClauseWhere = "1=1"
    Else
        Me.ClauseWhere = "pay�=false"
    End If
    
    DoCmd.OpenForm stDocName
    
Exit_btnForm_Click:
    Exit Sub

Err_btnForm_Click:
    MsgBox Err.Description
    Resume Exit_btnForm_Click
    
End Sub
