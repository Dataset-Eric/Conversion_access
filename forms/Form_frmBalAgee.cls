VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmBalAgee"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmBalAgee
' Description : Formulaire de filtrage et d'affichage de la
'               balance agée (détail/total, avec/sans lettrage)
' Dépendances : Rapports BalageeDet, BalageeTot,
'               formulaire frmBalAgee2, table Tiers
'=============================================================
Option Compare Database
Option Explicit

' Valide la sélection des critères de la balance agée
Private Sub btnOk_Click()

End Sub
' Vérifie que tous les champs obligatoires sont renseignés
Private Sub Testzones()
    Dim s As String
    s = ""
    If IsNull(Me.cboRapport) Then
        s = "Choisissez un type de rapport" & vbCrLf
        Me.cboRapport.SetFocus
    End If
    
    If IsNull(Me.cboAnnee) Then
        s = s & "Choisissez une année" & vbCrLf
        Me.cboAnnee.SetFocus
    End If
    
    If IsNull(Me.txtDateRef) Then
        s = s & "Choisissez une date de reférence" & vbCrLf
        Me.txtDateRef.SetFocus
    End If
    
    If IsNull(Me.cboTiersDe) Then
        s = s & "Choisissez un tiers de début" & vbCrLf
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

' Ouvre le rapport de balance agée selon les options choisies (détail/total, lettrage)
Private Sub btnetat_Click()
    Call Testzones
    If Me.Dirty Then Me.Dirty = False
    'Balance Agee
    If Me.cboRapport = 1 Then
        If Me.chkLettrage = True Then
            If Me.chkDet = True Then
                'Balance Agee Dôtaillà avec lettrage
                DoCmd.OpenReport "BalageeDet", acViewPreview
            Else
                'Balance Agée Total avec lettrage
                DoCmd.OpenReport "BalageeTot", acViewPreview
            End If
        Else
            If Me.chkDet = True Then
                'Balance Agée Dôtail sans lettrage
                DoCmd.OpenReport "BalageeDet", acViewPreview, , "payé=0"
            Else
                'Balance Agée Total sans lettrage
                DoCmd.OpenReport "balageeTot", acViewPreview, , "payé=0"
            End If
        End If
    End If
End Sub

' Traitement après sélection du tiers de début
Private Sub cboTiersDe_AfterUpdate()
    'MsgBox Me.cboTiersDe
End Sub

' Filtre les listes de tiers selon le type sélectionné
Private Sub cboTypeTiers_AfterUpdate()
    On Error GoTo erreur
    Dim s As String
    Dim rst As DAO.Recordset
    s = "select ref, nom , typetiers, id from tiers where typetiers='" & Me.cboTypeTiers & "' order by ref"
    'Filtre les combos tiers sur le type de tiers
    Me.cboTiersDe.RowSource = s
    Me.cboTiersA.RowSource = s
    'Rechercher le premier tiers du filtre
    Set rst = CurrentDb.OpenRecordset(s, dbOpenSnapshot)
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

' Ferme le formulaire
Private Sub Commande13_Click()
    DoCmd.Close
End Sub

' Restaure la fenêtre lors du changement d'enregistrement
Private Sub Form_Current()
    DoCmd.Restore
End Sub
' Ouvre le formulaire de balance agée avec ou sans lettrage
Private Sub btnForm_Click()
On Error GoTo Err_btnForm_Click

    Dim stDocName As String
    Dim stLinkCriteria As String
    
    stDocName = "frmBalAgee2"
    
    If Me.chkLettrage Then
        Me.ClauseWhere = "1=1"
    Else
        Me.ClauseWhere = "payé=false"
    End If
    
    DoCmd.OpenForm stDocName
    
Exit_btnForm_Click:
    Exit Sub

Err_btnForm_Click:
    MsgBox Err.Description
    Resume Exit_btnForm_Click
    
End Sub
