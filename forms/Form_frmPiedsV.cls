VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmPiedsV"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmPiedsV
' Description : Gestion des en-t�tes (pieds) des documents de vente
'               Calcul des totaux HTVA, TVA et TVAC par code TVA
' Sous-formulaire de : frmVentes
' D�pendances : frmLigneV, frmRem, frmCli, tables PiedsV/LignesV/Tva
'=============================================================
Option Compare Database
Option Explicit

' Ouvre la fiche client s�lectionn�
Private Sub btnCli_Click()
On Error GoTo Err_btnCli_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmCli"
    
    stLinkCriteria = "[Id]=" & Me![cboCli]
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnCli_Click:
    Exit Sub

Err_btnCli_Click:
    MsgBox Err.Description
    Resume Exit_btnCli_Click
    
End Sub

' Sauvegarder et rafraichir les sous-formulaires apres selection du client
Private Sub cboCli_AfterUpdate()
On Error GoTo erreur
    If Me.Dirty Then Me.Dirty = False
    Forms!frmventes.Form!frmRem.Requery
    Forms!frmventes.Form!frmLigneV.Requery
    Forms!frmventes.Form!frmRem.SetFocus
    Forms!frmventes.Form!frmRem!Ref.SetFocus
    Form_frmPiedsV.AllowAdditions = False
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub


' Rafraichir la liste des clients lors de la prise de focus
Private Sub cboCli_GotFocus()
    Me.cboCli.Requery
End Sub

' Valider le client, la date et le numero de document avant sauvegarde
Private Sub Form_BeforeUpdate(Cancel As Integer)
On Error GoTo erreur
    If cboCli = 0 Or IsNull(cboCli) Then
        MsgBox "Veuillez choisir un client !"
        Cancel = True
        Exit Sub
    End If
    If IsNull(Me.Date) Then
        MsgBox "Veuillez choisir une date!"
        Me.Date.SetFocus
        Cancel = True
        Exit Sub
    End If
    If Doc = 0 Then
        MsgBox "Veuillez indiquer un num�ro de document"
        Me.Doc.SetFocus
        Cancel = True
        Exit Sub
    End If
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Rafraichir les lignes et remarques lors du changement d'enregistrement
Private Sub Form_Current()
On Error GoTo erreur
    Forms!frmventes.Form!frmLigneV.Requery
    Forms!frmventes.Form!frmRem.Requery
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub


' Calculer et mettre a jour les totaux HTVA, TVA et TVAC du document
Private Sub MajTotTva()
On Error GoTo erreur
    Dim ssql As String
    Dim rstSelect As DAO.Recordset
    Dim rstPiedsV As DAO.Recordset

    'Calcul la somme des montants tva
    ssql = "select sum(Totalhtva)as THtva, sum(tva)as TTva, sum(total)as TTvac from lignesV where idVente=" & Me.Id
    Set rstSelect = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)

    'Selectionne la ligne piedsV � modifier
    ssql = "select id,TotHtva,TotTva,TotTvaC from piedsV where id=" & Me.Id
    Set rstPiedsV = CurrentDb.OpenRecordset(ssql, dbOpenDynaset)

    If rstSelect.EOF Then
        MsgBox "L'article n'a pas �t� trouv� !"
        GoTo Fin
    End If
    If rstPiedsV.EOF Then
        MsgBox "la vente n'a pas �t� trouv�e"
        GoTo Fin
    End If
    'Mets � jour la ligne piedsV avec les totaux des ligneV
    rstPiedsV.Edit
    If Not IsNull(rstSelect!Thtva) Then
        rstPiedsV!TotHtva = rstSelect!Thtva
    End If
    If Not IsNull(rstSelect!TTva) Then
        rstPiedsV!TotTva = rstSelect!TTva
    End If
    If Not IsNull(rstSelect!TTvac) Then
        rstPiedsV!TotTvac = rstSelect!TTvac
    End If

    rstPiedsV.Update
Fin:
    If Not rstSelect Is Nothing Then rstSelect.Close
    If Not rstPiedsV Is Nothing Then rstPiedsV.Close
    Set rstSelect = Nothing
    Set rstPiedsV = Nothing
    Exit Sub

erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub



' Lancer la mise a jour des pieds de document
Private Sub Commande12_Click()
On Error GoTo Err_Commande12_Click

    Call MajPieds


Exit_Commande12_Click:
    Exit Sub

Err_Commande12_Click:
    MsgBox Err.Description
    Resume Exit_Commande12_Click
    
End Sub


' Mise � jour des d�tails TVA par code TVA (tableau crois�)
' champSource : champ de LignesV � totaliser (TotalHtva, Tva, Total)
' prefixeCible : pr�fixe des champs cibles dans PiedsV (Htva, Tva, TvaC)
Private Sub MajDetail(ByVal champSource As String, ByVal prefixeCible As String)
On Error GoTo erreur
    Dim rst As DAO.Recordset
    Dim rstPieds As DAO.Recordset
    Dim ssql As String
    Dim i As Long

    'Tableau crois� avec les codes TVA et le num�ro de vente
    ssql = "TRANSFORM Sum(LignesV." & champSource & ") AS SommeDe " & _
           "SELECT LignesV.IdVente " & _
           "FROM lignesv INNER JOIN Tva ON lignesv.TauxTva = Tva.Taux " & _
           "WHERE lignesv.IdVente= " & Me.Id & " " & _
           "GROUP BY lignesv.IdVente " & _
           "PIVOT Tva.Code In ('1','2','3','4','5') "

    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)

    ssql = "SELECT " & prefixeCible & "1," & prefixeCible & "2," & prefixeCible & "3," & _
           prefixeCible & "4," & prefixeCible & "5 FROM piedsv WHERE id=" & Me.Id
    Set rstPieds = CurrentDb.OpenRecordset(ssql, dbOpenDynaset)

    If rstPieds.EOF Then
        MsgBox "La vente " & Me.Id & " n'a pas �t� trouv�e! "
        GoTo Fin
    End If

    If rst.EOF Then
        GoTo Fin
    End If

    'Mise � jour des champs par code TVA (1 � 5)
    rstPieds.Edit
    For i = 1 To 5
        If Not IsNull(rst(CStr(i))) Then
            rstPieds(prefixeCible & CStr(i)) = rst(CStr(i))
        End If
    Next i
    rstPieds.Update

Fin:
    If Not rst Is Nothing Then rst.Close
    If Not rstPieds Is Nothing Then rstPieds.Close
    Set rst = Nothing
    Set rstPieds = Nothing
    Exit Sub

erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Remettre a zero puis recalculer tous les totaux TVA du document
Public Sub MajPieds()
On Error GoTo erreur
    Call RemiseZeroPieds
    Call MajTotTva
    Call MajDetail("TotalHtva", "Htva")
    Call MajDetail("Tva", "Tva")
    Call MajDetail("Total", "TvaC")
Fin:
    Exit Sub

erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Remet � z�ro tous les totaux TVA du document avant recalcul
Private Sub RemiseZeroPieds()
On Error GoTo erreur
    Dim ssql As String
    Dim rs As DAO.Recordset
    ssql = "select * from piedsv where id=" & Me.Id
    Set rs = CurrentDb.OpenRecordset(ssql, dbOpenDynaset)
    If Not rs.EOF Then
        rs.Edit
        rs!TotHtva = 0
        rs!TotTva = 0
        rs!TotTvac = 0
        rs!Tva1 = 0
        rs!Tva2 = 0
        rs!Tva3 = 0
        rs!Tva4 = 0
        rs!Tva5 = 0
        rs!Htva1 = 0
        rs!Htva2 = 0
        rs!Htva3 = 0
        rs!Htva4 = 0
        rs!Htva5 = 0
        rs!TvaC1 = 0
        rs!TvaC2 = 0
        rs!TvaC3 = 0
        rs!TvaC4 = 0
        rs!TvaC5 = 0
        rs.Update
    End If
Fin:
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Exit Sub

erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub
' Supprimer le document de vente apres confirmation
Private Sub BtnSupp_Click()
On Error GoTo Err_BtnSupp_Click
    Dim num As String
    Dim rep As Long
    Dim ssql As String
    num = Me.Doc
    rep = MsgBox("Voulez-vous supprimer le document num�ro '" & num & "' ? ", vbYesNo, "SUPPRESSION !")
    If rep = vbYes Then
        ssql = "delete * from piedsV where id=" & Me.Id
        CurrentDb.Execute ssql, dbFailOnError
        MsgBox "La vente num�ro '" & num & "' a �t� supprim�e !"
        Me.Requery
        DoCmd.GoToRecord , , acLast
    End If
    

Exit_BtnSupp_Click:
    Exit Sub

Err_BtnSupp_Click:
    MsgBox Err.Description
    Resume Exit_BtnSupp_Click
    
End Sub
' Determiner le prochain numero de document pour un journal donne
Private Function NouvNum(Jou As String) As Long
    On Error GoTo erreur
    Dim rst As Object
    Dim NumDoc As Long
    Me.Jou.SetFocus
    DoCmd.FindRecord Me.Jou, acEntire
    Set rst = Me.RecordsetClone
    If Not rst.EOF Then
        DoCmd.GoToRecord , , acLast
        NumDoc = Me.Doc
    Else
        NumDoc = 0
    End If
    NouvNum = NumDoc + 1
Fin:
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function
