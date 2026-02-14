VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmFactAuto1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmFactAuto1
' Description : Cr�ation automatique de factures comptables
'               G�n�re en-t�te + d�tail dans une transaction
' Ouvert depuis : FinDet (bouton btnFactAuto)
' D�pendances : FinPrinc, FinDet, tables Pieds/Lignes
'=============================================================
Option Compare Database
Option Explicit

' Annule et ferme le formulaire de facture automatique
Private Sub btnAnnuler_Click()
    DoCmd.Close
End Sub
' Valide que tous les champs obligatoires sont remplis et coherents
Private Function TestForm() As Boolean
    On Error GoTo erreur
    Dim ok As Boolean
    
    ok = True
    
    If IsNull(Me.txtAnnee) Or IsNull(Me.cboCat) Or IsNull(Me.cboTiers) Or IsNull(Me.txtDate) Or IsNull(Me.txtEcheance) Or IsNull(Me.txtJou) Or Me.txtMontant = 0 Or IsNull(Me.txtPiece) Then
        MsgBox "Veuillez compl�ter les zones vides"
        ok = False
    End If
    
    If Me.txtAnnee <> Year(Me.txtDate) Then
        If MsgBox("Attention l'ann�e ne correspond pas � la date, voulez-vous corriger o/n ?", vbYesNo) = vbYes Then
            ok = False
        Else
            ok = True
        End If
    End If
    
    TestForm = ok
    
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

' Cr�e une facture automatique (en-t�te + d�tail) dans une transaction
Private Sub btnOk_Click()
    On Error GoTo erreur

    If TestForm = False Then
        Exit Sub
    End If

    Dim rsPieds As DAO.Recordset
    Dim rsLignes As DAO.Recordset
    Dim inTransaction As Boolean
    inTransaction = False

    Set rsPieds = CurrentDb.OpenRecordset("pieds", dbOpenDynaset)
    Set rsLignes = CurrentDb.OpenRecordset("lignes", dbOpenDynaset)

    DBEngine.BeginTrans
    inTransaction = True

    'En-t�te de la facture
    rsPieds.AddNew
    rsPieds!JOURNAL = Me.txtJou
    rsPieds!Piece = Me.txtPiece
    rsPieds!TiersId = Me.cboTiers
    rsPieds!Date = Me.txtDate
    rsPieds!Echeance = Me.txtEcheance

    If Me.txtRefDoc <> "" Then
        rsPieds!RefDoc = Me.txtRefDoc
    End If

    If Me.txtRem <> "" Then
        rsPieds!Rem = Me.txtRem
    End If

    rsPieds!Annee = Me.txtAnnee
    rsPieds!Pay� = Me.chkPay�
    Forms!finprinc!FinDet!Pay� = True
    rsPieds.Update

    'D�tail de la facture
    rsLignes.AddNew
    rsLignes!IdPieds = rsPieds!Id
    rsLignes!Cat = Me.cboCat
    rsLignes!Taux = Me.txtTaux
    rsLignes!Rem = Me.TxtRemDet
    rsLignes!Htva = Me.txtMontant
    rsLignes!Tva = Me.txtTva
    rsLignes!Total = Me.txtMontant
    rsLignes.Update

    DBEngine.CommitTrans
    inTransaction = False
    DoCmd.Close
    MsgBox "La facture automatique a �t� enregistr�e"

Fin:
    If Not rsPieds Is Nothing Then rsPieds.Close
    If Not rsLignes Is Nothing Then rsLignes.Close
    Set rsPieds = Nothing
    Set rsLignes = Nothing
    Exit Sub

erreur:
    MsgBox Err.Number & " " & Err.Description
    If inTransaction Then DBEngine.Rollback
    Resume Fin

End Sub

' Met a jour les informations apres selection d'une categorie
Private Sub cbocat_AfterUpdate()
On Error GoTo erreur
    'Me.txtcat = Lib("cat", Me.cboCat, "nomcat")
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Pre-remplit les champs depuis le formulaire FinPrinc/FinDet a l'ouverture
Private Sub Form_Open(Cancel As Integer)
    On Error GoTo erreur
    
    Me.txtJou = "FAUTO"
    Me.txtPiece = NumSuivant("PIEDS", "PIECE", "FAUTO")
    Me.cboTiers = Forms!finprinc!FinDet!cboTiers
    Me.txtDate = Forms!finprinc!FinDet!Date
    Me.txtEcheance = Forms!finprinc!FinDet!Date
    Me.txtRem = Forms!finprinc!FinDet!Rem
    Me.txtAnnee = Forms!finprinc!FinExt!Annee
    Me.chkPay� = True
    Me.cboCat = CatDefaut(Me.cboTiers)
    'Me.txtcat = Lib("cat", Me.cboCat, "NomCat")
    Me.txtMontant = Forms!finprinc!FinDet!Montant * (-1)
    Me.txtTaux = 0
    Me.txtTva = 0
    Me.txtTotal = Forms!finprinc!FinDet!Montant * (-1)
    Me.btnOk.SetFocus
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
    
End Sub



