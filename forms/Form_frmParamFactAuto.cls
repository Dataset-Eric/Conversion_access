VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmParamFactAuto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub btnAnnuler_Click()
    DoCmd.Close
End Sub

Private Sub btnOk_Click()
    On Error GoTo erreur
    If TestZone() = True Then
        'suppression des enregistrements de la table factAutoTmp
        CurrentDb.Execute "factAuto_00", dbFailOnError
        'Ajout des enregistrements dans factAutoTmp
        CurrentDb.Execute "FactAuto_04", dbFailOnError
        'C�cher automatiquement les tiers que l'on veut facturer de mani�re automatique
        Call CocherTiers
        'Ouverture du formulaire
        DoCmd.OpenForm "frmFactAuto"
    End If
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub DateFin_AfterUpdate()
    Me.DateFacture = Me.DateFin
End Sub

Private Sub Form_Load()
    DoCmd.Restore
End Sub
Private Function TestZone() As Boolean
On Error GoTo erreur
    Dim msg As String
    msg = ""
    
    'ANNEE
    If IsNull(Annee) Then
        msg = msg & "L'ann�e ne peut �tre vide" & vbCrLf
    Else
        If Len(Annee) <> 4 Then
            msg = msg & "L'ann�e doit �tre en 4 chiffres" & vbCrLf
        Else
            If Annee < 2000 Or Annee > Year(Now()) Then
                msg = msg & "L'ann�e n'est pas correcte" & vbCrLf
            End If
        End If
    End If
    
    'DATE DEBUT
    If IsNull(Me.DateDebut) Then
        msg = msg & "La date de d�but ne peut �tre vide" & vbCrLf
    Else
        If Not IsDate(Me.DateDebut) Then
            msg = msg & "La date de d�but n'est pas correcte" & vbCrLf
        End If
    End If
    
    'DATE FIN
    If IsNull(Me.DateFin) Then
        msg = msg & "La date de fin ne peut �tre vide " & vbCrLf
    Else
        If Not IsDate(Me.DateFin) Then
            msg = msg & "La date de fin n'est pas correcte" & vbCrLf
        End If
    End If
    
    'TYPE DE TIERS
    If IsNull(Me.TypeTiers) Then
        msg = msg & "Le type de tiers ne peut �tre vide" & vbCrLf
    End If
    
    'JOURNAL FACTURATION AUTOMATIQUE
    If IsNull(Me.JrnlFactAuto) Then
        msg = msg & "Le journal de facture automatique ne peut �tre vide" & vbCrLf
    End If
    
    'DATE DE FACTURE
    If IsNull(Me.DateFacture) Then
        msg = msg & "La date de la facture ne peut �tre vide" & vbCrLf
    End If
    
    'Affichage du message d'erreur
    If msg = "" Then
        TestZone = True
    Else
        MsgBox msg
        TestZone = False
    End If
Fin:
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function
Private Sub CocherTiers()
    On Error GoTo erreur
    Dim rsFactAuto As DAO.Recordset
    Set rsFactAuto = CurrentDb.OpenRecordset("FactAuto_05", dbOpenDynaset)
    Do While Not rsFactAuto.EOF
        If EstCoch�(rsFactAuto!TiersId) Then
            rsFactAuto!FactAuto = True
            rsFactAuto.Update
        End If
        rsFactAuto.MoveNext
    Loop
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Function EstCoch�(TiersId As Long) As Boolean
    On Error GoTo erreur
    Dim rst As DAO.Recordset
    Dim ssql As String
    ssql = "select FactAuto from tiers where id=" & TiersId
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    If Not rst.EOF Then
        EstCoch� = (Nz(rst!FactAuto, False) = True)
    Else
        EstCoch� = False
    End If
Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function

Private Sub RemFacture_LostFocus()
    Me.btnOk.SetFocus
End Sub
