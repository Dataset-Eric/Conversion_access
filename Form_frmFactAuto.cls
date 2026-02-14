VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmFactAuto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub btnCancel_Click()
    DoCmd.Close
End Sub

Private Sub btnOk_Click()
    On Error GoTo erreur
    'Recordset Facture automatique
    Dim rsFA As New ADODB.Recordset
    Dim rsPieds As New ADODB.Recordset
    Dim rsLignes As New ADODB.Recordset
    
    'Sauvegarde de l'enregistrement courant
    If Me.Dirty Then Me.Dirty = False
    
    rsFA.Open "FactAuto_05", CurrentProject.Connection, adOpenStatic, adLockReadOnly
    rsFA.Filter = "FactAuto=True"
    rsPieds.Open "Pieds", CurrentProject.Connection, adOpenDynamic, adLockOptimistic
    rsLignes.Open "Lignes", CurrentProject.Connection, adOpenDynamic, adLockOptimistic
    
    'Parcourir la table des factures automatiques c�ch�es
    Do While Not rsFA.EOF
        'Cr�ation d'une nouvelle facture automatique
        rsPieds.AddNew
        rsPieds!JOURNAL = Me.JrnlFact
        rsPieds!Piece = NumSuivant("Pieds", "Piece", Me.JrnlFact)
        rsPieds!TiersId = rsFA!TiersId
        rsPieds!Date = CDate(Me.DateFacture)
        rsPieds!Echeance = CDate(Me.DateFacture)
        rsPieds!Rem = Me.RemFact & " "
        rsPieds!Annee = Me.Annee
        rsPieds.Update
        'Ajout du d�tail de la facture automatique
        rsLignes.AddNew
        rsLignes!IdPieds = rsPieds!Id
        rsLignes!Cat = CatDefaut(rsFA!TiersId)
        rsLignes!Taux = 0
        rsLignes!Htva = rsFA!Solde
        rsLignes!Tva = 0
        rsLignes!Total = rsFA!Solde
        rsLignes.Update
        'Facture suivante
        rsFA.MoveNext
    Loop
    
    MsgBox "Les factures automatiques ont �t� g�n�r�es dans le journal " & Me.JrnlFact
    DoCmd.Close
    rsFA.Close
    Set rst = Nothing
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


