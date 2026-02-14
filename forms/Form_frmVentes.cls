VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmVentes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmVentes
' Description : Gestion des documents de vente (factures, devis, etc.)
'               Permet l'ajout, la sauvegarde et la transformation de documents
' D�pendances : Form_frmPiedsV, Form_frmLigneV, frmchoixjou
'=============================================================
Option Compare Database
Option Explicit

Public JouChoisi As String

' Ajouter un nouveau document de vente
Private Sub btnAjout_Click()
    On Error GoTo erreur
    Dim NumDoc As Long
    Dim sfPieds As Object
    Set sfPieds = Forms("frmVentes").Form("frmPiedsV")
    sfPieds.SetFocus
    Form_frmPiedsV.AllowAdditions = True

    If Not IsNull(sfPieds!Id) Then
        Call Form_frmPiedsV.MajPieds
    End If
    
    DoCmd.GoToRecord , , acLast
    NumDoc = sfPieds!Doc
    DoCmd.GoToRecord , , acNewRec
    sfPieds!Doc = NumDoc + 1
    sfPieds!Date = Format(Now(), "short date")
    sfPieds!cboCli.SetFocus
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub


' Sauvegarder le document de vente en cours
Private Sub btnSave_Click()
    On Error GoTo erreur
    If Not IsNull(Forms!frmventes.Form!frmPiedsV!Id) Then
        Call Form_frmPiedsV.MajPieds
    End If
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Transformer le document en un autre type (ex: devis en facture)
Private Sub btnTrsf_Click()
On Error GoTo erreur
    If Me.frmPiedsV!Doc = 0 Or IsNull(Me.frmPiedsV!Doc) Then
        MsgBox "Le document � transformer n'existe pas!"
        Exit Sub
    End If
    DoCmd.OpenForm "frmchoixjou", acNormal, , , , acDialog
    If JouChoisi <> "aucun" Then
        Call Transf(JouChoisi)
    End If
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin

End Sub

' Ex�cuter la transformation du document vers le journal de destination
Public Sub Transf(jouDestination As String)
On Error GoTo erreur
    Dim ssql As String
    Dim datejour As String
    Dim rPieds As DAO.Recordset 'Ancien document
    Dim rPieds2 As DAO.Recordset 'Nouveau document
    Dim IdPieds As Long
    If MsgBox("Voulez-vous transformer ce document en " & jouDestination & " ? ", vbYesNo) = vbNo Then
        Exit Sub
    End If
    datejour = Day(Now()) & "/" & Month(Now()) & "/" & Year(Now())
    IdPieds = Me.frmPiedsV!Id
    ssql = "select * from piedsV where id=" & IdPieds
    Set rPieds = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    Set rPieds2 = CurrentDb.OpenRecordset(ssql, dbOpenDynaset)
    rPieds2.AddNew
    rPieds2!Doc = NumPieds(jouDestination)
    rPieds2!Jou = jouDestination
    rPieds2!Date = datejour
    rPieds2!DateEch = datejour
    rPieds2!IdCli = rPieds!IdCli
    rPieds2!Ref = rPieds!Ref
    rPieds2!Rem = rPieds!Rem
    rPieds2!Imprim� = False
    rPieds2!Acpt = rPieds!Acpt
    rPieds2.Update
    'Copier les lignes
    CopierLigne IdPieds, rPieds2!Id
    SuppLigne IdPieds
    Me.frmPiedsV.Requery
    Me.frmPiedsV.SetFocus
    DoCmd.GoToRecord , , acLast

Fin:
    'Fermeture
    rPieds.Close
    rPieds2.Close
    Set rPieds = Nothing
    Set rPieds2 = Nothing
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Copier les lignes d'un ancien document vers un nouveau document
Private Sub CopierLigne(ByVal AncId As Long, ByVal NouvId As Long)
On Error GoTo erreur
    Dim ssql As String
    'Requ�te d'ajout lignesv
    ssql = "Insert into lignesv (idArt,cle1,idVente,Designation,q,pu,Remise,TotalHtva,TauxTva, Tva, Total) " & _
    "select IdArt,cle1," & NouvId & ",Designation,q,pu,remise,TotalHtva,Tauxtva,tva,total " & _
    "from lignesv " & _
    "where idvente=" & AncId
    CurrentDb.Execute ssql, dbFailOnError
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub
' Supprimer l'ancien document apr�s transformation (avec confirmation)
Private Sub SuppLigne(ByVal AncId As Long)
On Error GoTo erreur
    Dim rep As Long
    Dim ssql As String
    rep = MsgBox("Voulez-vous supprimer l'ancien document ?", vbYesNo)
    If rep = vbNo Then
        Exit Sub
    End If
    ssql = "delete * from piedsV where id=" & AncId
    CurrentDb.Execute ssql, dbFailOnError
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Filtrer les documents selon le journal s�lectionn�
Private Sub cboJou_AfterUpdate()
    On Error GoTo erreur
    ' Rechercher l'enregistrement correspondant au contr�le.
    Dim rs As Object
    Me.FilterOn = False
    Set rs = Me.Recordset.Clone
    rs.FindFirst "[Jou] = '" & EchapperSQL(Me![cboJou]) & "'"
    If Not rs.NoMatch Then
        Me.Bookmark = rs.Bookmark
    End If
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub


' Ouvrir l'aper�u avant impression du document de vente
Private Sub btnDoc_Click()
On Error GoTo Err_btnDoc_Click

    Dim stDocName As String
    Call Form_frmPiedsV.MajPieds
    
    stDocName = "Vente"
    DoCmd.OpenReport stDocName, acPreview, , "id=" & Form_frmPiedsV.Id

    
Exit_btnDoc_Click:
    Exit Sub

Err_btnDoc_Click:
    MsgBox Err.Description
    Resume Exit_btnDoc_Click
    
End Sub

' Rafra�chir les lignes et le journal lors du changement d'enregistrement
Private Sub Form_Current()
    On Error GoTo erreur
    Forms!frmventes.Form!frmLigneV.Requery
    Me.cboJou = Me.Jou
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Initialiser le formulaire et positionner sur les factures
Private Sub Form_Open(Cancel As Integer)
    On Error GoTo erreur
    DoCmd.Restore
    Me.Jou.SetFocus
    DoCmd.FindRecord "FAC"
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub
' Fermer le formulaire apr�s sauvegarde
Private Sub btnClose_Click()
On Error GoTo Err_btnClose_Click


    If Me.Dirty Then Me.Dirty = False
    DoCmd.Close

Exit_btnClose_Click:
    Exit Sub

Err_btnClose_Click:
    MsgBox Err.Description
    Resume Exit_btnClose_Click
    
End Sub
