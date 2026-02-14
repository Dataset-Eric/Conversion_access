VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmLigneV"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmLigneV
' Description : Gestion des lignes de d�tail des documents de vente
'               Recherche d'articles, calcul TVA, gestion des remises
' Sous-formulaire de : frmVentes (via frmPiedsV)
' D�pendances : frmPiedsV, frmArtListe, tables LignesV/Art/Tiers
'=============================================================
Option Compare Database
Option Explicit

' Derni�re date de livraison saisie (report�e entre les lignes)
Dim maDate As Date

' Sauvegarder la derniere date de livraison saisie
Private Sub DateLiv_AfterUpdate()
    If Not IsNull(Me.DateLiv) And IsDate(Me.DateLiv) Then
        'sauvegarde de la derni�re date de livraison
        maDate = Me.DateLiv
    End If
End Sub

' Initialiser la date de livraison par defaut lors de la prise de focus
Private Sub DateLiv_GotFocus()
    On Error GoTo erreur
    Dim rs As Object
    Set rs = Form_frmLigneV.Recordset.Clone
    
    
    If rs.RecordCount = 0 Then
        If Not IsNull(Forms!frmventes.Form!frmPiedsV!Date) Then
            If IsDate(Forms!frmventes.Form!frmPiedsV!Date) Then
                Me.DateLiv = Forms!frmventes.Form!frmPiedsV!Date
            End If
        End If
    Else
        If IsNull(Me.DateLiv) Then
            If Not IsNull(maDate) And IsDate(maDate) And maDate <> 0 Then
                Me.DateLiv = maDate
            Else
                Me.DateLiv = Format(Now(), "dd/MM/yyyy")
            End If
        End If
    End If
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Memoriser la date de livraison a la perte de focus
Private Sub DateLiv_LostFocus()
    On Error GoTo erreur
    If Not IsNull(Me.DateLiv) Then
        maDate = Me.DateLiv
    Else
        maDate = Format(Now(), "dd/MM/yyyy")
    End If
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Empecher l'ajout si aucun document n'est selectionne
Private Sub Form_BeforeInsert(Cancel As Integer)
On Error GoTo erreur
    If IsNull(Me.IdVente) Then
        MsgBox "Attention Ninique, tu dois choisir un num�ro de document existant ou bien cliquer sur Ajouter!"
        Forms!frmventes.Form!btnAjout.SetFocus
        Cancel = True
    End If
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Recalculer les montants apres modification du prix unitaire
Private Sub Pu_AfterUpdate()
On Error GoTo erreur
    'Recalcul apr�s que le prix unitaire ai chang�
    Call Calcul
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Recalculer les montants apres modification de la quantite
Private Sub Q_AfterUpdate()
On Error GoTo erreur
    'Recalcul apr�s que la quantit� ai chang�
    Call Calcul
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Recalculer les montants apres modification de la remise
Private Sub Remise_AfterUpdate()
On Error GoTo erreur
    'Recalcul apr�s que la remise ai chang�
    Call Calcul
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Recalculer les montants apres modification du taux de TVA
Private Sub TauxTva_AfterUpdate()
On Error GoTo erreur
    'Recalcul apr�s que le taux de tva ai chang�
    Call Calcul
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub



' Rechercher un article par cle, id ou designation
Public Function RechArt(cle As String) As Boolean
On Error GoTo erreur
    'Recherche l'article sur base de la cle1 ou sur base de l'id
    Dim rst As DAO.Recordset
    Dim ssql As String
    Dim ssql2 As String
    Dim MonFiltre As String
    Dim reponse As Boolean

    reponse = False

    'Recherche d'un article sur base de la cle1
    MonFiltre = "cle1 like '" & EchapperSQL(cle) & "*'"
    ssql = "select * from art where " & MonFiltre
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    If Not rst.EOF Then
        If rst.RecordCount = 1 Then
            Call copier(rst)
            reponse = True
        Else
            DoCmd.OpenForm "frmArtListe", acFormDS, , MonFiltre
            DoCmd.Restore
        End If
    Else
        rst.Close
        'Recherche d'un article sur base de l'id
        MonFiltre = "id =" & Val(cle)
        ssql = "select * from art where " & MonFiltre
        Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
        If Not rst.EOF Then
            Call copier(rst)
            reponse = True
        Else
            rst.Close
            'Recherche d'un article sur base du libell�
            MonFiltre = "Designation like '*" & EchapperSQL(cle) & "*'"
            ssql = "select * from art where " & MonFiltre
            Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
            If Not rst.EOF Then
                If rst.RecordCount = 1 Then
                    Call copier(rst)
                    reponse = True
                Else
                    'Afficher la liste des articles
                    DoCmd.OpenForm "frmArtListe", acFormDS, , MonFiltre
                    DoCmd.Restore
                End If
            Else
                MsgBox "Article non trouv� !"
                reponse = False
            End If
        End If
    End If
    RechArt = reponse
Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Function

erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
' Copier les donnees de l'article trouve dans les champs du formulaire
Public Sub copier(ByVal rst As Recordset)
On Error GoTo erreur
    'Mise � jour des champs du formulaire  une fois l'article trouv�s
    Dim Prix As Double
    Dim prixRemise As Double
    Dim s As String
    Me.Remise = RemCli(Forms!frmventes.Form!frmPiedsV!IdCli)
    Me.idArt = rst!Id
    Me.Designation = rst!Designation
    Me.Pu = rst!Pu
    Prix = Me.Q * Pu
    prixRemise = Prix - (Prix * Me.Remise / 100)
    Me.TauxTva = rst!TauxTva
    Call Calcul
    Me.txtArt = rst!Cle1
    Me.Q.SetFocus
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub
' Calculer les montants HTVA, TVA et total de la ligne
Public Sub Calcul()
On Error GoTo erreur
    'Calcul la tva
    Me.TotalHtva = CalculHtva(Q, Pu, Remise)
    Me.Tva = CalculTva(Me.Q, Me.Pu, Me.Remise, Me.TauxTva)
    Me.Total = CalculTotal(Me.Q, Me.Pu, Me.Remise, Me.TauxTva)
    If Me.Dirty Then Me.Dirty = False
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub


' Rechercher le taux de remise par defaut du client
Private Function RemCli(IdCli As Long) As Double
On Error GoTo erreur
    'Recherche le montant de la remise par d�faut du client
    Dim ssql As String
    Dim rstCli As DAO.Recordset
    ssql = "select remise from tiers where id=" & IdCli
    Set rstCli = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    If Not rstCli.EOF And Not IsNull(rstCli!Remise) Then
        RemCli = rstCli!Remise
    End If
Fin:
    If Not rstCli Is Nothing Then rstCli.Close
    Set rstCli = Nothing
    Exit Function
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

' Ouvrir la fiche de l'article selectionne
Private Sub btnArt_Click()
On Error GoTo Err_btnArt_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmArt"
    
    stLinkCriteria = "[Id]=" & Me![idArt]
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnArt_Click:
    Exit Sub

Err_btnArt_Click:
    MsgBox Err.Description
    Resume Exit_btnArt_Click
    
End Sub

' Lancer la recherche d'article apres saisie du code
Public Sub txtArt_AfterUpdate()
On Error GoTo erreur
    'Recherche l'article lors de la mise � jour si le code n'est pas null
    If Not IsNull(Me.txtArt) Then
        If RechArt(Me.txtArt) = False Then
           Me.Q.SetFocus
           Me.txtArt.SetFocus
        End If
    End If
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

