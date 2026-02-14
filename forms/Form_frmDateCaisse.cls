VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmDateCaisse"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmDateCaisse
' Description : Selection de periode pour les rapports de caisse
'               avec calcul automatique des dates
' Dependances : Formulaire frmMenu, Rapports de caisse
'=============================================================
Option Compare Database
Option Explicit

' Ouvre le rapport de caisse avec les dates selectionnees
Private Sub btnOk_Click()
    On Error GoTo erreur
    DoCmd.OpenReport Forms!frmmenu.nomRapport, acViewPreview
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Remplit les dates de debut et fin selon la periode choisie dans la liste
Private Sub LstPer_DblClick(Cancel As Integer)
    On Error GoTo erreur
    Dim auj As Date
    Dim hier As Date
    Dim lundiSem As Date
    Dim lundiSemPassee As Date
    Dim dimSemPassee As Date
    Dim debutMois As Date
    Dim debutMoisPasse As Date
    Dim finMois As Date
    Dim dateMoisPasse As Date
    Dim finMoisPasse As Date
    Dim nbrJour As Long
    Dim nbrjourmoispasse As Long
    
    auj = Format(Now(), "short date")
    hier = Format(DateAdd("d", -1, Now()), "short date")
    lundiSem = Format(DateAdd("d", -DatePart("w", auj, vbMonday) + 1, auj), "short date")
    lundiSemPassee = DateAdd("d", -7, lundiSem)
    dimSemPassee = DateAdd("d", 6, lundiSemPassee)
    debutMois = DateSerial(Year(auj), Month(auj), 1)
    nbrJour = JoursDansLeMois(auj)
    finMois = DateSerial(Year(auj), Month(auj), JoursDansLeMois(auj))
    'Mois pass�
    debutMoisPasse = DateAdd("m", -1, debutMois)
    dateMoisPasse = DateAdd("m", -1, auj)
    nbrjourmoispasse = JoursDansLeMois(dateMoisPasse)
    finMoisPasse = DateSerial(Year(dateMoisPasse), Month(dateMoisPasse), nbrjourmoispasse)
    
    Select Case Me.LstPer.Value
        Case 1
            'aujourd'hui
            Me.txtdebut = Format(Now(), "short date")
            Me.txtfin = Format(Now(), "short date")
        Case 2
            'hier
            Me.txtdebut = hier
            Me.txtfin = hier
        Case 3
            'Semaine en cours
            Me.txtdebut = lundiSem
            Me.txtfin = auj
        Case 4
            'Semaine pass�e
            Me.txtdebut = lundiSemPassee
            Me.txtfin = dimSemPassee
        Case 5
            'mois en cours
            Me.txtdebut = debutMois
            Me.txtfin = finMois
        Case 6
            'mois pass�
            Me.txtdebut = debutMoisPasse
            Me.txtfin = finMoisPasse
        End Select
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
' Calcule le nombre de jours dans le mois de la date passee en parametre
Function JoursDansLeMois(dteDateArgument As Date) As Long
    On Error GoTo erreur
    Dim entJours As Long
    ' Ajoute un mois, soustrait les dates pour trouver la diff�rence.
    Dim date2 As Date
    Dim date1 As Date
    date2 = DateSerial(Year(dteDateArgument), Month(dteDateArgument) + 1, Day(dteDateArgument))
    date1 = DateSerial(Year(dteDateArgument), Month(dteDateArgument), Day(dteDateArgument))
    JoursDansLeMois = DateDiff("d", date1, date2, vbMonday)
Fin:
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function


' Ferme le formulaire sans action
Private Sub btnAnnuler_Click()
On Error GoTo Err_btnAnnuler_Click


    DoCmd.Close

Exit_btnAnnuler_Click:
    Exit Sub

Err_btnAnnuler_Click:
    MsgBox Err.Description
    Resume Exit_btnAnnuler_Click
    
End Sub
