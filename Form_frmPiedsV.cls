VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmPiedsV"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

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


Private Sub cboCli_GotFocus()
    Me.cboCli.Requery
End Sub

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


Private Sub MajTotTva()
On Error GoTo erreur
    Dim ssql As String
    Dim rstSelect As New ADODB.Recordset
    Dim rstPiedsV As New ADODB.Recordset
    
    'Calcul la somme des montants tva
    ssql = "select sum(Totalhtva)as THtva, sum(tva)as TTva, sum(total)as TTvac from lignesV where idVente=" & Me.Id
    rstSelect.Open ssql, CurrentProject.Connection, adOpenStatic, adLockReadOnly
    
    'Selectionne la ligne piedsV � modifier
    ssql = "select id,TotHtva,TotTva,TotTvaC from piedsV where id=" & Me.Id
    rstPiedsV.Open ssql, CurrentProject.Connection, adOpenDynamic, adLockOptimistic
    
    If rstSelect.EOF Then
        MsgBox "L'article n'a pas �t� trouv� !"
        Exit Sub
    End If
    If rstPiedsV.EOF Then
        MsgBox "la vente n'a pas �t� trouv�e"
        Exit Sub
    End If
    'Mets � jour la ligne piedsV avec les totaux des ligneV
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
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub



Private Sub Commande12_Click()
On Error GoTo Err_Commande12_Click

    Call MajPieds


Exit_Commande12_Click:
    Exit Sub

Err_Commande12_Click:
    MsgBox Err.Description
    Resume Exit_Commande12_Click
    
End Sub


Private Sub MajDetailHtva()
On Error GoTo erreur
    Dim rst As New ADODB.Recordset
    Dim ssql As String
    
    'Tableau crois� avec les codes tva et le num�ro de ventes : TotalHtva
    'Champs : IdVente, 1,2,3,4,5
    ssql = "TRANSFORM Sum(LignesV.TotalHtva) AS SommeDeTotalHtva " & _
           "SELECT LignesV.IdVente " & _
           "FROM lignesv INNER JOIN Tva ON lignesv.TauxTva = Tva.Taux " & _
           "WHERE lignesv.IdVente= " & Me.Id & " " & _
           "GROUP BY lignesv.IdVente " & _
           "PIVOT Tva.Code In ('1','2','3','4','5') "
           
    'ouverture de la requ�te avec le total htva
    rst.Open ssql, CurrentProject.Connection, adOpenStatic, adLockReadOnly
    
    Dim rstPieds As New ADODB.Recordset
    ssql = "select Htva1,Htva2,Htva3,Htva4,Htva5 from piedsv where id=" & Me.Id
    rstPieds.Open ssql, CurrentProject.Connection, adOpenDynamic, adLockOptimistic
    
    If rstPieds.EOF Then
        MsgBox "La vente " & Me.Id & " n'a pas �t� trouv�e! "
        Exit Sub
    End If
    
    If rst.EOF Then
        Exit Sub
    End If
    
    'Mise � jour des champs
    If Not IsNull(rst![1]) Then
        rstPieds!Htva1 = rst![1]
    End If
    
    If Not IsNull(rst![�]) Then
        rstPieds!Htva2 = rst![�]
    End If
    
    If Not IsNull(rst![3]) Then
        rstPieds!Htva3 = rst![3]
    End If
    
    If Not IsNull(rst![4]) Then
        rstPieds!Htva4 = rst![4]
    End If
    
    If Not IsNull(rst![5]) Then
        rstPieds!Htva5 = rst![5]
    End If
    rstPieds.Update
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

Private Sub MajDetailTva()
On Error GoTo erreur
    Dim rst As New ADODB.Recordset
    Dim ssql As String
    
    'Tableau crois� avec les codes tva et le num�ro de ventes : TotalHtva
    'Champs : IdVente, 1,2,3,4,5
    ssql = "TRANSFORM Sum(lignesv.tva) AS SommeDeTva " & _
           "SELECT lignesv.IdVente " & _
           "FROM lignesv INNER JOIN Tva ON lignesv.TauxTva = Tva.Taux " & _
           "WHERE lignesv.IdVente= " & Me.Id & " " & _
           "GROUP BY lignesv.IdVente " & _
           "PIVOT Tva.Code In ('1','2','3','4','5') "
           
    'ouverture de la requ�te avec le total tva
    rst.Open ssql, CurrentProject.Connection, adOpenStatic, adLockReadOnly
    
    Dim rstPieds As New ADODB.Recordset
    ssql = "select tva1,tva2,tva3,tva4,tva5 from piedsv where id=" & Me.Id
    rstPieds.Open ssql, CurrentProject.Connection, adOpenDynamic, adLockOptimistic
    
    If rstPieds.EOF Then
        MsgBox "La vente " & Me.Id & " n'a pas �t� trouv�e! "
        Exit Sub
    End If
    
    If rst.EOF Then
        Exit Sub
    End If
    
    'Mise � jour des champs
    If Not IsNull(rst![1]) Then
        rstPieds!Tva1 = rst![1]
    End If
    
    If Not IsNull(rst![�]) Then
        rstPieds!Tva2 = rst![�]
    End If
    
    If Not IsNull(rst![3]) Then
        rstPieds!Tva3 = rst![3]
    End If
    
    If Not IsNull(rst![4]) Then
        rstPieds!Tva4 = rst![4]
    End If
    
    If Not IsNull(rst![5]) Then
        rstPieds!Tva5 = rst![5]
    End If
    rstPieds.Update
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub
Private Sub MajDetailTvaC()
On Error GoTo erreur
    Dim rst As New ADODB.Recordset
    Dim ssql As String
    
    'Tableau crois� avec les codes tva et le num�ro de ventes : TotalHtva
    'Champs : IdVente, 1,2,3,4,5
    ssql = "TRANSFORM Sum(lignesv.Total) AS SommeDeTotal " & _
           "SELECT lignesv.IdVente " & _
           "FROM lignesv INNER JOIN Tva ON lignesv.TauxTva = Tva.Taux " & _
           "WHERE lignesv.IdVente= " & Me.Id & " " & _
           "GROUP BY lignesv.IdVente " & _
           "PIVOT Tva.Code In ('1','2','3','4','5') "
           
    'ouverture de la requ�te avec le total htva
    rst.Open ssql, CurrentProject.Connection, adOpenStatic, adLockReadOnly
    
    Dim rstPieds As New ADODB.Recordset
    ssql = "select TvaC1,TvaC2,TvaC3,TvaC4,TvaC5 from piedsv where id=" & Me.Id
    rstPieds.Open ssql, CurrentProject.Connection, adOpenDynamic, adLockOptimistic
    
    If rstPieds.EOF Then
        MsgBox "La vente " & Me.Id & " n'a pas �t� trouv�e! "
        Exit Sub
    End If
    If rst.EOF Then
        Exit Sub
    End If
    'Mise � jour des champs
    If Not IsNull(rst![1]) Then
        rstPieds!TvaC1 = rst![1]
    End If
    
    If Not IsNull(rst![�]) Then
        rstPieds!TvaC2 = rst![�]
    End If
    
    If Not IsNull(rst![3]) Then
        rstPieds!TvaC3 = rst![3]
    End If
    
    If Not IsNull(rst![4]) Then
        rstPieds!TvaC4 = rst![4]
    End If
    
    If Not IsNull(rst![5]) Then
        rstPieds!TvaC5 = rst![5]
    End If
    rstPieds.Update
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

Public Sub MajPieds()
On Error GoTo erreur
    Call RemiseZeroPieds
    Call MajTotTva
    Call MajDetailHtva
    Call MajDetailTva
    Call MajDetailTvaC
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

Private Sub RemiseZeroPieds()
    Dim ssql As String
    Dim rs As New ADODB.Recordset
    ssql = "select * from piedsv where id=" & Me.Id
    rs.Open ssql, CurrentProject.Connection, adOpenDynamic, adLockOptimistic
    If Not rs.EOF Then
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

End Sub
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
Private Function NouvNum(Jou As String) As Long
    Dim rst As Object
    Dim NumDoc As Long
    Me.Jou.SetFocus
    DoCmd.FindRecord Me.Jou, acEntire
    rst = Me.RecordsetClone
    If Not rst.EOF Then
        DoCmd.GoToRecord , , acLast
        NumDoc = Me.Doc
    Else
        NumDoc = 0
    End If
    NouvNum = NumDoc + 1
End Function
