VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmReouverture"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmReouverture
' Description : Réouverture des soldes tiers en début d'exercice
'               Génére les pièces d'ouverture (achats/ventes)
'               à partir des soldes de l'année clôturée
' Dépendances : tables Pieds/Lignes/Cat, requête Reouv06_solde1
'=============================================================
Option Compare Database
Option Explicit

' Après modification de l'année, recalcule les zones du formulaire
Private Sub AnneeClot_AfterUpdate()
    Call MajZones
End Sub

Private Sub btnOk_Click()
    If TestZone() Then
        Call ReouvSolde
    End If
End Sub

Private Sub Commande20_Click()
On Error GoTo Err_Commande20_Click

    DoCmd.Close

Exit_Commande20_Click:
    Exit Sub

Err_Commande20_Click:
    MsgBox Err.Description
    Resume Exit_Commande20_Click
    
End Sub

Private Sub MajZones()
    Me.DateAch = fctDateReouv(Me.AnneeClot)
    Me.DateVen = fctDateReouv(Me.AnneeClot)
    Me.DateFin = fctDateReouv(Me.AnneeClot)
    Me.PieceAch = fctPieceReouv(Me.AnneeClot)
    Me.PieceVen = fctPieceReouv(Me.AnneeClot)
    Me.cptAch = idCat("999999")
    Me.cptVen = idCat("999998")
    Me.PieceFin = 1
End Sub

Private Function idCat(Cat As String) As Long
    Dim rst As DAO.Recordset
    Set rst = CurrentDb.OpenRecordset("select id from cat where cpte= '" & Cat & "'", dbOpenSnapshot)
    idCat = rst!Id
    rst.Close
    Set rst = Nothing
End Function

Private Function fctDateReouv(ByVal anneecloture As Long) As Date
    fctDateReouv = CDate("01/01/" & anneecloture + 1)
End Function

Private Function fctPieceReouv(ByVal anneecloture As Long) As Long
    fctPieceReouv = str(Right(anneecloture, 1) + 1) & "000"
End Function

Private Function TestZone() As Boolean
    Dim test As Boolean
    Dim r As VbMsgBoxResult

    test = True
    
    'Demande de confirmation
    r = MsgBox("Confirmer-vous le lancement de la réouverture ?", vbYesNo, "Réouverture")
    If r = vbNo Then
        test = False
    End If
    
    'Tester Zone du formuaire de réouverture
    'Année
    If Me.AnneeClot = "" Or IsNull(Me.AnneeClot) Then
        MsgBox "L'année ne peut être vide"
        Me.AnneeClot.SetFocus
        test = False
    Else
        If Not IsNumeric(Me.AnneeClot) Then
            MsgBox "L'année doit être un chiffre"
            Me.AnneeClot.SetFocus
            test = False
        Else
            If Me.AnneeClot <= 2000 Or Me.AnneeClot >= 2999 Then
                MsgBox "L'année doit être comprise entre 2000 et 2999"
                Me.AnneeClot.SetFocus
                test = False
            End If
        End If
    End If
    
    'Tester les dates de réouverture
    If Not IsDate(Me.DateAch) Or Not IsDate(Me.DateVen) Or Not IsDate(Me.DateFin) Then
        MsgBox "Erreur dans les dates de réouverture"
        test = False
    End If
    
    'Tester si les journaux ne sont pas vide
    If IsNull(Me.JrnlOuvAch) Or IsNull(Me.JrnlOuvVen) Or IsNull(Me.JrnlOuvFin) Then
        MsgBox "Veuillez indiquer les journaux de réouverture"
        test = False
    End If
    
    'Tester si les pièces ne sont pas nulles
    If IsNull(Me.PieceAch) Or IsNull(Me.PieceVen) Or IsNull(Me.PieceFin) Then
        MsgBox "Veuillez indiquer le numéro de piece"
        test = False
    End If
    
    'Tester si les numéros de piece sont des chiffres
    If Not IsNumeric(Me.PieceAch) Or Not IsNumeric(Me.PieceVen) Or Not IsNumeric(Me.PieceFin) Then
        MsgBox "Veuillez entrer des chiffres comme numéro de piece"
        test = False
    End If
    
    'Tester les numéros de comptes
    If IsNull(Me.cptAch) Or IsNull(Me.cptVen) Then
        MsgBox "Veuillez indiquer un compte pour les achats ou les ventes"
        test = False
    End If
    
    TestZone = test
End Function

Private Sub ReouvSolde()
    Dim rsReouv As DAO.Recordset
    Dim rsPieds As DAO.Recordset
    Dim rsLignes As DAO.Recordset
    Dim qdf As DAO.QueryDef
    Dim ssql As String
    Dim numAch As Double
    Dim numVen As Double

    'Suppression des soldes reportés
    ssql = "delete * from pieds where ouv=true and annee=" & CInt(Me.AnneeClot) + 1
    CurrentDb.Execute ssql, dbFailOnError

    'Solde
    Set qdf = CurrentDb.QueryDefs("Reouv06_solde1")
    qdf.Parameters("Annee") = Me.AnneeClot
    Set rsReouv = qdf.OpenRecordset(dbOpenSnapshot)
    Set rsPieds = CurrentDb.OpenRecordset("pieds", dbOpenDynaset)
    Set rsLignes = CurrentDb.OpenRecordset("lignes", dbOpenDynaset)
    
    numAch = CDbl(Me.PieceAch)
    numVen = CDbl(Me.PieceVen)
    
    'Parcourir le solde des tiers un par un
    Do While Not rsReouv.EOF
        'Ajout de la facture
        rsPieds.AddNew
              
        If rsReouv!TypeTiers <> "C" Then
            rsPieds!JOURNAL = Me.JrnlOuvAch
            rsPieds!Piece = numAch
            numAch = numAch + 1
            rsPieds!Date = Me.DateAch
            rsPieds!Echeance = Me.DateAch
        Else
            rsPieds!JOURNAL = Me.JrnlOuvVen
            rsPieds!Piece = numVen
            numVen = numVen + 1
            rsPieds!Date = Me.DateVen
            rsPieds!Echeance = Me.DateVen
        End If
        
        rsPieds!TiersId = rsReouv!IdTiers
        rsPieds!Annee = CInt(Me.AnneeClot) + 1
        rsPieds!ouv = True
        rsPieds.Update
        'Ajout du détail de la facture
        rsLignes.AddNew
        rsLignes!IdPieds = rsPieds!Id
        
        If rsReouv!TypeTiers <> "C" Then
            rsLignes!Cat = Me.cptAch
            rsLignes!Htva = rsReouv!Solde
            rsLignes!Total = rsReouv!Solde
        Else
            rsLignes!Cat = Me.cptVen
            rsLignes!Htva = rsReouv!Solde
            rsLignes!Total = rsReouv!Solde
        End If
        rsLignes!Taux = 0
        rsLignes!Tva = 0

        rsLignes.Update
        rsReouv.MoveNext
    Loop
      
    MsgBox "Les soldes des tiers ont été reportés"

    rsReouv.Close
    rsPieds.Close
    rsLignes.Close
    Set rsReouv = Nothing
    Set rsPieds = Nothing
    Set rsLignes = Nothing

End Sub

Private Sub Form_Open(Cancel As Integer)
    DoCmd.Restore
End Sub
