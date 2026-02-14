VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmFactAuto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmFactAuto
' Description : Generation des factures automatiques pour les tiers coches
' Dependances : Tables FactAuto_05, Pieds, Lignes, Fonction NumSuivant, CatDefaut
'=============================================================
Option Compare Database
Option Explicit

' Annule et ferme le formulaire
Private Sub btnCancel_Click()
    DoCmd.Close
End Sub

' Genere les factures automatiques dans les tables Pieds et Lignes
Private Sub btnOk_Click()
    On Error GoTo erreur
    'Recordset Facture automatique
    Dim rsFA As DAO.Recordset
    Dim rsPieds As DAO.Recordset
    Dim rsLignes As DAO.Recordset

    'Sauvegarde de l'enregistrement courant
    If Me.Dirty Then Me.Dirty = False

    Set rsFA = CurrentDb.OpenRecordset("SELECT * FROM FactAuto_05 WHERE FactAuto=True", dbOpenSnapshot)
    Set rsPieds = CurrentDb.OpenRecordset("Pieds", dbOpenDynaset)
    Set rsLignes = CurrentDb.OpenRecordset("Lignes", dbOpenDynaset)
    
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
    rsPieds.Close
    rsLignes.Close
    Set rsFA = Nothing
    Set rsPieds = Nothing
    Set rsLignes = Nothing
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


