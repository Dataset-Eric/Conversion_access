VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Abonnement"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_Abonnement
' Description : Gestion des abonnements et paiements r�currents
'               Calcul des dates d'occurrence (quotidien, hebdomadaire,
'               mensuel, annuel) avec diff�rentes m�thodes
' D�pendances : AboTmp, AboListe, modDatePicker, tables Abonnement/AboTmp
'=============================================================
Option Compare Database
Option Explicit

' Constantes pour les types de p�riodeicit�
Private Const PERIOD_QUOT As Long = 1
Private Const PERIOD_HEBDO As Long = 2
Private Const PERIOD_MENS As Long = 3
Private Const PERIOD_ANNUEL As Long = 4

' Met a jour les occurrences apres modification du jour du mois annuel
Private Sub AnJourMois_AfterUpdate()
    On Error GoTo erreur
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Met a jour les occurrences apres modification du jour de semaine annuel
Private Sub AnJourSem_AfterUpdate()
On Error GoTo erreur
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Met a jour les occurrences apres modification du mois annuel
Private Sub AnMois_AfterUpdate()
On Error GoTo erreur
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Met a jour les occurrences apres modification du nieme annuel
Private Sub AnNieme_AfterUpdate()
On Error GoTo erreur
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Ferme le formulaire sans sauvegarder
Private Sub btnAnnuler_Click()
On Error GoTo erreur
    DoCmd.Close
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Valide l'abonnement et passe a un nouvel enregistrement
Private Sub btnOk_Click()
    On Error GoTo erreur
    Occurrence_AfterUpdate
    
    If TestForm = False Then
        DoCmd.GoToRecord , , acNewRec
    End If
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


' Met a jour l'affichage et les occurrences selon la periode choisie
Private Sub CadrePeriode_AfterUpdate()
On Error GoTo erreur
    Affichage
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Rend visible ou invisible les controles selon leur tag
Private Sub fctVisible(ByVal Remarque As String, ByVal vis As Boolean)
On Error GoTo erreur
    Dim obj As Object
    For Each obj In Me
        If obj.Tag = Remarque Then
            obj.visible = vis
        End If
    Next
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Gere l'affichage des sections selon le type de periodicite
Private Sub Affichage()
On Error GoTo erreur
    Dim obj As Object
    Select Case CadrePeriode.Value
        Case PERIOD_QUOT       'Quotidien
            fctVisible "quot", True
            fctVisible "hebdo", False
            fctVisible "mensuel", False
            fctVisible "annuel", False

        Case PERIOD_HEBDO      'Hebdomadaire
            fctVisible "quot", False
            fctVisible "hebdo", True
            fctVisible "mensuel", False
            fctVisible "annuel", False

        Case PERIOD_MENS       'Mensuelle
            fctVisible "quot", False
            fctVisible "hebdo", False
            fctVisible "mensuel", True
            fctVisible "annuel", False

        Case PERIOD_ANNUEL     'Annuel
            fctVisible "quot", False
            fctVisible "hebdo", False
            fctVisible "mensuel", False
            fctVisible "annuel", True

    End Select
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin

End Sub

' Recalcule les occurrences apres modification de la date de debut
Private Sub DateDebut_AfterUpdate()
On Error GoTo erreur
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Recalcule les occurrences apres modification du mois
Private Sub cboMois_AfterUpdate()
On Error GoTo erreur
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Ouvre le selecteur de date pour la date de debut
Private Sub DateDebut_Click()
    InputDateField Me.DateDebut, "S�lectionner une date"
End Sub

' Recalcule les occurrences en quittant le champ date de debut
Private Sub datedebut_Exit(Cancel As Integer)
On Error GoTo erreur
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Recalcule les occurrences apres mise a jour de la date de debut
Private Sub datedebut_Updated(Code As Integer)
On Error GoTo erreur
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
   
End Sub

' Recalcule les occurrences apres mise a jour de la date de fin
Private Sub DateFin_Updated(Code As Integer)
On Error GoTo erreur
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Ouvre le selecteur de date pour la date de fin
Private Sub DateFin_Click()
    modDatePicker.InputDateField Me.DateFin, "S�lectionner une date"
End Sub

' Valide le formulaire avant la mise a jour
Private Sub Form_BeforeUpdate(Cancel As Integer)
On Error GoTo erreur
        Cancel = TestForm
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Met a jour l'affichage a chaque changement d'enregistrement
Private Sub Form_Current()
On Error GoTo erreur
    Affichage
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Valide tous les champs obligatoires du formulaire d'abonnement
Function TestForm() As Boolean
On Error GoTo erreur
    Dim annuler As Boolean
    Dim msg As String
    
    annuler = False
    
    'Tiers
    If Me.cboTiers = 0 Or IsNull(Me.cboTiers) Then
        msg = "Veuillez choisir un tiers" & vbCrLf
    End If
    
    'Montant
    If Me.Montant = 0 Or IsNull(Me.Montant) Or Not IsNumeric(Me.Montant) Then
        msg = msg & "Veuillez entrer un montant" & vbCrLf
    End If
    
    'Date d�but
    If IsNull(Me.DateDebut) Or Not IsDate(Me.DateDebut) Then
        msg = msg & "La date de d�but est incorrect" & vbCrLf
    End If
    
    'Date de fin
    If IsNull(Me.DateFin) Or Not IsDate(Me.DateFin) Then
        msg = msg & "La date de fin est incorrect" & vbCrLf
    End If
    
    'Date de d�but post�rieur � la date de fin
    If Me.DateDebut > Me.DateFin Then
        msg = msg & "La date de d�but est post�rieur � la date de fin" & vbCrLf
    End If
    
    'Nombre Occurrence
    If Me.Occurrence <= 0 Or Not IsNumeric(Me.Occurrence) Then
        msg = msg & "Le nombre d'occurrence est incorrect" & vbCrLf
    End If
    

    
    Select Case Me.CadrePeriode

    Case PERIOD_QUOT       'Quotidien
        'Jour d'interval
        If Me.QuotIntervJour <= 0 Or IsNull(Me.QuotIntervJour) Or Not IsNumeric(Me.QuotIntervJour) Then
            msg = msg & "L'interval en jour n'est pas correct" & vbCrLf
        End If

    Case PERIOD_HEBDO      'Hebdomadaire
        If Me.cadreHebdo.Value = 1 Then
            
            'Semaine d'intervalle
            If Me.hebdoIntervJour <= 0 Or IsNull(Me.hebdoIntervJour) Or Not IsNumeric(Me.hebdoIntervJour) Then
                msg = msg & "L'interval en semaine n'est pas correct " & vbCrLf
            End If
            
        Else
        
            'Jour de semaine
            If Me.cadreHebdo = 2 And Me.Lundi = False And Me.Mardi = False And Me.Mercredi = False And Me.Jeudi = False And Me.Vendredi = False And Me.Samedi = False And Me.Dimanche = False Then
                msg = msg & "Veuillez choisir un jour de la semaine" & vbCrLf
            End If
            
        End If
        
    Case PERIOD_MENS       'Mensuel
        If Me.CadreMens = 1 Then
            'jour du mois
            If Me.MensJourMois < 1 Or Me.MensJourMois > 31 Or IsNull(Me.MensJourMois) Or Not IsNumeric(Me.MensJourMois) Then
                msg = msg & "Le jour du mois est incorrect" & vbCrLf
            End If
            
            'Mois d'intervalle
            If Me.MensIntervMois1 <= 0 Or IsNull(Me.MensIntervMois1) Or Not IsNumeric(Me.MensIntervMois1) Then
                msg = msg & "L'interval du mois est incorrect" & vbCrLf
            End If
        Else
            If Me.MensIntervMois2 <= 0 Or IsNull(Me.MensIntervMois2) Or Not IsNumeric(Me.MensIntervMois2) Then
                msg = msg & "L'interval du mois est incorrect" & vbCrLf
            End If
        End If
        
    Case PERIOD_ANNUEL     'Annuel
        If Me.CadreAn = 1 Then
            If Me.AnJourMois <= 0 Or IsNull(Me.AnJourMois) Or Not IsNumeric(Me.AnJourMois) Then
                msg = msg & "Le jour du mois est incorrect " & vbCrLf
            End If
        End If
    End Select
    
    If msg <> "" Then
        MsgBox msg
        annuler = True
    End If
    
    TestForm = annuler
    
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
' Verifie si une date jour/mois est valide
Private Function TestDate(jour As Long, Mois As Long) As Boolean
On Error GoTo erreur
    TestDate = IsDate(DateSerial(Year(Now()), Mois, jour))
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

' Recalcule les occurrences apres modification de l'intervalle hebdomadaire
Private Sub hebdoIntervJour_AfterUpdate()
On Error GoTo erreur
    Call Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub



' Gere le clic sur la case Lundi
Private Sub Lundi_Click()
On Error GoTo erreur
    MajFlagSem
    Call Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Gere le clic sur la case Mardi
Private Sub Mardi_Click()
On Error GoTo erreur
    MajFlagSem
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Gere le clic sur la case Mercredi
Private Sub Mercredi_Click()
On Error GoTo erreur
    MajFlagSem
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Gere le clic sur la case Jeudi
Private Sub Jeudi_Click()
On Error GoTo erreur
    MajFlagSem
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub
' Gere le clic sur la case Vendredi
Private Sub Vendredi_Click()
On Error GoTo erreur
    MajFlagSem
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub
' Gere le clic sur la case Samedi
Private Sub Samedi_Click()
On Error GoTo erreur
    MajFlagSem
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Gere le clic sur la case Dimanche
Private Sub Dimanche_Click()
On Error GoTo erreur
    MajFlagSem
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Recalcule apres modification de l'intervalle mensuel (methode 1)
Private Sub MensIntervMois1_AfterUpdate()
On Error GoTo erreur
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Recalcule apres modification de l'intervalle mensuel (methode 2)
Private Sub MensIntervMois2_AfterUpdate()
On Error GoTo erreur
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Recalcule apres modification du jour du mois
Private Sub MensJourMois_AfterUpdate()
On Error GoTo erreur
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Recalcule apres modification du jour de semaine mensuel
Private Sub MensJourSem_AfterUpdate()
On Error GoTo erreur
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Recalcule apres modification du nieme mensuel
Private Sub MensNieme_AfterUpdate()
On Error GoTo erreur
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub



' Bascule le cadre hebdomadaire vers la methode par jour de semaine
Private Sub MajFlagSem()
On Error GoTo erreur
    Me.cadreHebdo.Value = 2
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub
' Calcule la date de fin selon la periodicite et les occurrences
Private Sub Occurrence_AfterUpdate()
On Error GoTo erreur
    If IsNull(Me.DateDebut) Or Not IsDate(Me.DateDebut) Then
        MsgBox "La date de d�but est incorrect"
        Me.DateDebut.SetFocus
        Exit Sub
    End If
    
    If Me.QuotIntervJour <= 0 Or IsNull(Me.QuotIntervJour) Or Not IsNumeric(Me.QuotIntervJour) Then
        MsgBox "L'interval jour n'est pas correct"
        Me.QuotIntervJour.SetFocus
        Exit Sub
    End If
    
    If Me.Occurrence <= 0 Or IsNull(Me.Occurrence) Or Not IsNumeric(Me.Occurrence) Then
        MsgBox "Le nombre d'occurrence n'est pas correct"
        Me.Occurrence.SetFocus
        Exit Sub
    End If
    
    Select Case Me.CadrePeriode
        Case PERIOD_QUOT
            Me.DateFin = DateFinQuot1(Me.DateDebut, Me.QuotIntervJour, Me.Occurrence)
        Case PERIOD_HEBDO
            If Me.cadreHebdo.Value = 1 Then
                Me.DateFin = DateFinHebdo1(Me.DateDebut, Me.hebdoIntervJour, Me.Occurrence)
            Else
                Me.DateFin = DateFinHebdo2(Me.DateDebut, Me.Occurrence, Me.Lundi, Me.Mardi, Me.Mercredi, Me.Jeudi, Me.Vendredi, Me.Samedi, Me.Dimanche)
            End If
        Case PERIOD_MENS
            If Me.CadreMens.Value = 1 Then
                Me.DateFin = DateFinMens1(Me.DateDebut, Me.MensIntervMois1, Me.Occurrence, Me.MensJourMois)
            Else
                Me.DateFin = DateFinMens2(Me.DateDebut, Me.MensIntervMois2, Me.Occurrence, Me.MensNieme, Me.MensJourSem)
            End If
        Case PERIOD_ANNUEL
            If Me.CadreAn.Value = 1 Then
                Me.DateFin = DateFinAn1(Me.DateDebut, Me.AnJourMois, Me.AnMois, Me.Occurrence)
            Else
                Me.DateFin = DateFinAn2(Me.DateDebut, Me.AnNieme, Me.AnJourSem, Me.cboMois, Me.Occurrence)
            End If
    End Select
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Supprime tous les enregistrements de la table temporaire abotmp
Public Sub SuppAbo()
On Error GoTo erreur
    CurrentDb.Execute "delete * from abotmp", dbFailOnError
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Calcule la prochaine date quotidienne en ajoutant l'intervalle en jours
Private Function Quot1(DateDebut As Date, Interv As Long) As Date
On Error GoTo erreur
    Quot1 = DateAdd("d", Interv, DateDebut)
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function


' Calcule la date de fin pour une periodicite quotidienne
Private Function DateFinQuot1(ByVal DateDebut As Date, ByVal Interv As Long, ByVal nbrOccurrence As Long) As Date
On Error GoTo erreur
    Dim dte As Date
    Dim I As Long

    'Premi�re occurrence
    dte = DateDebut

    For I = 1 To nbrOccurrence - 1
        dte = Quot1(dte, Interv)
    Next
    
    DateFinQuot1 = dte
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

' Calcule la prochaine date hebdomadaire en ajoutant l'intervalle en semaines
Private Function Hebdo1(DateDebut As Date, Interv As Long) As Date
On Error GoTo erreur
    Hebdo1 = DateAdd("ww", Interv, DateDebut)
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

' Calcule la date de fin pour une periodicite hebdomadaire (methode 1)
Private Function DateFinHebdo1(DateDebut As Date, Interv As Long, nbrOccurrence As Long) As Date
On Error GoTo erreur
    Dim dte As Date
    Dim I As Long

    dte = DateDebut

    For I = 1 To nbrOccurrence - 1
        dte = Hebdo1(dte, Interv)
    Next
    
    DateFinHebdo1 = dte
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

' Calcule la prochaine date mensuelle (methode 1 : jour fixe du mois)
Private Function Mens1(DateDebut As Date, Interv As Long, JourMois As Long, premiere As Boolean) As Date
On Error GoTo erreur
    Dim dte As Date
    
    dte = CDate(Year(DateDebut) & "/" & Month(DateDebut) & "/" & JourMois)
    
    If premiere = True Then
    
        'Si ce n'est pas la premi�re fois on ajoute l'intervale � la date calcul�e
        If JourMois < Day(DateDebut) Then
            dte = DateAdd("m", Interv, dte)
        ElseIf JourMois > Day(DateDebut) Then
            dte = DateAdd("m", 1, dte)
        End If
    Else
        dte = DateAdd("m", Interv, dte)
    End If
    
    Mens1 = dte
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

' Calcule la date de fin pour une periodicite mensuelle (methode 1)
Private Function DateFinMens1(DateDebut As Date, Interv As Long, nbrOccurrence As Long, JourMois As Long) As Date
On Error GoTo erreur
    Dim I As Long
    Dim dte As Date

    dte = Mens1(DateDebut, Interv, JourMois, True)
    
    For I = 2 To nbrOccurrence
        dte = Mens1(dte, Interv, JourMois, False)
    Next
    
    DateFinMens1 = dte
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

' Calcule la prochaine date annuelle (methode 1 : jour et mois fixes)
Private Function An1(DateDebut As Date, JourAn As Long, Mois As Long, premiere As Boolean) As Date
On Error GoTo erreur
    Dim dte As Date
    Dim dteRef As Date
    
    dteRef = CDate(Year(DateDebut) & "/" & Mois & "/" & JourAn)
    If premiere = True Then
        'si la date de ref est avant la date de debut on ajoute un an
        If dteRef < DateDebut Then
            dte = DateAdd("yyyy", 1, dteRef)
        ElseIf dteRef > DateDebut Then
            dte = dteRef
        Else
            dte = DateDebut
        End If
    Else
        dte = DateAdd("yyyy", 1, dteRef)
    End If
    An1 = dte
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
' Calcule la date de fin pour une periodicite annuelle (methode 1)
Private Function DateFinAn1(DateDebut As Date, JourAn As Long, Mois As Long, nbrOccurrence As Long) As Date
On Error GoTo erreur
    Dim I As Long
    Dim dte As Date

    dte = An1(DateDebut, JourAn, Mois, True)
    
    For I = 2 To nbrOccurrence
        dte = An1(dte, JourAn, Mois, False)
    Next
    
    DateFinAn1 = dte
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

' Calcule la prochaine date hebdomadaire (methode 2 : par jours de semaine coches)
Private Function Hebdo2(DateDebut As Date, sem() As Boolean, premiere As Boolean) As Date
On Error GoTo erreur
    Dim dte As Date
    Dim I As Long
    Dim JourSem As Long
    Dim j As Long

    j = 1
    
    If premiere = True Then
        'Si c'est le premier jour on prend le jour de la semaine de la date de d�but
        I = Weekday(DateDebut, vbMonday) - 1
    Else
        'Si c'est pas le premier on prend le jour de semaine suivant
        I = Weekday(DateAdd("d", 1, DateDebut), vbMonday) - 1
        j = 2
    End If
    
    'tant que le jour de la semaine n'est pas coch� et tant qu'on d�passe pas 7 jours on compte le nombre de jour � ajouter
    Do While (sem(I) = False) And (j <= 7)
        I = I + 1
        I = I Mod 7
        j = j + 1
    Loop
    
    dte = DateAdd("d", j - 1, DateDebut)
    
    Hebdo2 = dte
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
' Calcule la date de fin pour une periodicite hebdomadaire (methode 2)
Private Function DateFinHebdo2(DateDebut As Date, occ As Long, Lundi As Boolean, Mardi As Boolean, Mercredi As Boolean, Jeudi As Boolean, Vendredi As Boolean, Samedi As Boolean, Dimanche As Boolean) As Date
    On Error GoTo erreur
    Dim sem(7) As Boolean
    Dim dte As Date
    Dim I As Long

    tableauSem sem

    dte = Hebdo2(DateDebut, sem, True)
    
    For I = 2 To occ
        dte = Hebdo2(dte, sem, False)
    Next
    
    DateFinHebdo2 = dte
    
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

' Calcule la date du nieme jour de semaine du mois
Private Function DateNiemeJour(DateDebut As Date, Nieme As Long, JourSem As Long) As Date
On Error GoTo erreur
    Dim dte As Date
    
    'On commence le premier jour du mois et de l'ann�e de la date de d�but
    dte = CDate(Year(DateDebut) & "/" & Month(DateDebut) & "/01")
    
    'Determiner la premi�re date qui correspond au jour de la semaine qui a �t�  choisi (ex : premier jeudi de septembre)
    Do While Weekday(dte, vbMonday) <> JourSem
        dte = DateAdd("d", 1, dte)
    Loop
        
    'On ajoute n semaine � la date pour obtenir le premier, deuxi�me, troisi�me, quatri�me ou le dernier jeudi du mois
    'Si derniere semaine du mois
    If Nieme = 5 Then
        'On compare les mois de la 4e ou de la 5e semaine
        If Month(DateAdd("ww", 4, dte)) = Month(DateAdd("ww", 3, dte)) Then
            'Si les mois sont les m�mes on prend la derni�re semaine
            dte = DateAdd("ww", 4, dte)
        Else
            'sinon on prend la 4e semaine
            dte = DateAdd("ww", 3, dte)
        End If
    Else
        dte = DateAdd("ww", Nieme - 1, dte)
    End If
    
    
    DateNiemeJour = dte
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
' Calcule la prochaine date mensuelle (methode 2 : nieme jour de semaine)
Private Function Mens2(DateDebut As Date, NbrMois As Long, Nieme As Long, JourSem As Long, premiere As Boolean)
On Error GoTo erreur
    Dim dte As Date
    
    'Calcule la date du ni�me jour de la semaine du mois courrant (ex: deuxi�me lundi de septembre)
    dte = DateNiemeJour(DateDebut, Nieme, JourSem)
    
    'Si la date obtenue est inf�rieure � la date de d�but on ajoute un mois � la date de d�but et on recalcule
    If premiere = True Then
        If dte < DateDebut Then
            dte = DateNiemeJour(DateAdd("m", NbrMois, dte), Nieme, JourSem)
        ElseIf dte > DateDebut Then
            dte = DateNiemeJour(DateAdd("m", 1, dte), Nieme, JourSem)
        Else
            dte = DateDebut
        End If
    Else
        'Intervalle : Tous les x mois
        dte = DateNiemeJour(DateAdd("m", NbrMois, dte), Nieme, JourSem)
    End If
    
    Mens2 = dte
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
' Calcule la date de fin pour une periodicite mensuelle (methode 2)
Private Function DateFinMens2(DateDebut As Date, NbrMois As Long, NbrOcc As Long, Nieme As Long, JourSem As Long) As Date
    On Error GoTo erreur
    Dim dte As Date
    Dim I As Long

    dte = Mens2(DateDebut, NbrMois, Nieme, JourSem, True)
    
    For I = 2 To NbrOcc
        dte = Mens2(dte, NbrMois, Nieme, JourSem, False)
    Next
    
    DateFinMens2 = dte
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function

' Recalcule apres modification de l'intervalle quotidien en jours
Private Sub QuotIntervJour_AfterUpdate()
On Error GoTo erreur
    Occurrence_AfterUpdate
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub


' Recherche et affiche l'enregistrement du tiers selectionne
Private Sub cboRechTiers_AfterUpdate()
On Error GoTo erreur
    ' Rechercher l'enregistrement correspondant au contr�le.
    Dim rs As Object

    Set rs = Me.Recordset.Clone
    rs.FindFirst "[Id] = " & str(Nz(Me![cboRechTiers], 0))
    If Not rs.NoMatch Then Me.Bookmark = rs.Bookmark
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub



' Ouvre la liste des abonnements
Private Sub btnListe_Click()
On Error GoTo Err_btnListe_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "AboListe"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnListe_Click:
    Exit Sub

Err_btnListe_Click:
    MsgBox Err.Description
    Resume Exit_btnListe_Click
    
End Sub

' Verifie si la date correspond a un jour de semaine coche
Private Function PremJourSemHebdo2(sem() As Boolean, ByVal maDate As Date) As Boolean
    Dim JourSemDate As Long
    Dim I As Long

    JourSemDate = Weekday(maDate, vbMonday) - 1
    For I = 0 To 6
        'si le jour de la semaine de la date correspond au jour de semaine choisi pour payer alors on renvoi vrai
        If sem(I) = True And JourSemDate = I Then
            PremJourSemHebdo2 = True
            Exit Function
        End If
    Next
    PremJourSemHebdo2 = False
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function




' Ecrit un enregistrement dans la table temporaire des abonnements
Private Function EcrireTbl(ByRef rst As DAO.Recordset, ByVal Tiers As Long, ByVal maDate As Date, ByVal Montant As Double) As Long
    On Error GoTo erreur
    
    rst.AddNew
    rst!Tiers = Tiers
    rst!Date = maDate
    rst!Montant = Montant
    rst.Update
    EcrireTbl = 0
Fin:
    Exit Function
    
erreur:
    MsgBox Err.Description
    EcrireTbl = -1
    Resume Fin
    
End Function

' Recherche et affiche l'enregistrement correspondant a la selection
Private Sub cboRech_AfterUpdate()
On Error GoTo erreur
    ' Rechercher l'enregistrement correspondant au contr�le.
    Dim rs As Object

    Set rs = Me.Recordset.Clone
    rs.FindFirst "[Id] = " & Me.cboRech
    If Not rs.NoMatch Then
        Me.Bookmark = rs.Bookmark
    End If
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Lance le traitement des abonnements et ouvre la table temporaire
Private Sub btnTrait_Click()
On Error GoTo erreur
    If Me.Dirty Then Me.Dirty = False
    Traitement
    DoCmd.OpenForm "abotmp"
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Remplit le tableau des jours de semaine a partir des cases cochees
Private Sub tableauSem(ByRef sem() As Boolean)
On Error GoTo erreur
    sem(0) = Me.Lundi
    sem(1) = Me.Mardi
    sem(2) = Me.Mercredi
    sem(3) = Me.Jeudi
    sem(4) = Me.Vendredi
    sem(5) = Me.Samedi
    sem(6) = Me.Dimanche
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Calcule le nieme jour de semaine d'un mois et d'une annee donnes
Private Function NiemeAn2(DateDebut As Date, Nieme As Long, JourSem As Long, Mois As Long) As Date
On Error GoTo erreur
    'D�termine le bon jour du mois et de l'ann�e
    Dim dte As Date
    
    'Prendre le premier jour du mois choisi de l'ann�e de date de d�but
    dte = CDate(Year(DateDebut) & "/" & Mois & "/" & "01")
    
    'Trouver le premier jour de la premi�re semaine qui correspondant � la date de debut
    Do While JourSem <> Weekday(dte, vbMonday)
        dte = DateAdd("d", 1, dte)
    Loop
    
    'Tester si derni�re semaine : on ajoute 3 ou 4 semaine � la date pr�c�dente
    If Nieme = 5 Then
        'si le mois de la 4e sem correspond au mois de la 5e sem on ajoute 4 semaine � la date sinon on en ajoute 3
        If Month(DateAdd("ww", 3, dte)) = Month(DateAdd("ww", 4, dte)) Then
            dte = DateAdd("ww", 4, dte)
        Else
            dte = DateAdd("ww", 3, dte)
        End If
    Else
        'Si pas 5e semaine on ajoute le nombre de semaine -1
        dte = DateAdd("ww", Nieme - 1, dte)
    End If
    
    NiemeAn2 = dte
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
' Calcule la prochaine date annuelle (methode 2 : nieme jour de semaine d'un mois)
Private Function An2(DateDebut As Date, Nieme As Long, JourSem As Long, Mois As Long, statut As Long) As Date
On Error GoTo erreur
    'D�termine la bonne ann�e en testant si la date calcul�e est ant�rieur � la date pass�e en param�tre
    Dim dte As Date
    
    'Determine la bonne semaine du mois
    dte = NiemeAn2(CDate(Year(DateDebut) & "/" & Mois & "/01"), Nieme, JourSem, Mois)
    
    'Ajoute un an si la date est inf�rieur � la date de d�but
    Do While dte < Me.DateDebut And statut = 1
        dte = NiemeAn2(CDate(Year(dte) + 1 & "/" & Mois & "/01"), Nieme, JourSem, Mois)
    Loop
    
    'Si ce n'est pas la premi�re date on ajoute un an � la derni�re date sinon on revient tjs sur la date de d�but
    'Statut = 2 est utilis� pour calculer les dates interm�diaires
    If statut = 2 Then
        dte = NiemeAn2(DateAdd("yyyy", 1, dte), Nieme, JourSem, Mois)
    End If
    
    An2 = dte
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
' Calcule la date de fin pour une periodicite annuelle (methode 2)
Private Function DateFinAn2(DateDebut As Date, Nieme As Long, JourSem As Long, Mois As Long, occ As Long) As Date
    'Boucle sur le nombre d'occurrence pour d�terminer la date de fin
    Dim dte As Date
    Dim I As Long

    'Calcule la premi�re date
    dte = An2(DateDebut, Nieme, JourSem, Mois, 1)
    
    'Boucle pour calculer la derni�re date
    'statut=0 pour date fin
    For I = 1 To occ - 1
        dte = An2(DateAdd("yyyy", 1, dte), Nieme, JourSem, Mois, 0)
    Next

    
    DateFinAn2 = dte
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
' Genere toutes les dates de paiement pour chaque abonnement dans la table temporaire
Private Sub Traitement()
On Error GoTo erreur
    Dim rsAbo As DAO.Recordset
    Dim rsTmp As DAO.Recordset
    Dim ssql As String
    Dim dte As Date
    Dim premiere As Boolean
    Dim sem(7) As Boolean
    Dim choix As Long
    
    ssql = "delete * from abotmp"
    'suppression des enregistrements de la table temporaire
    CurrentDb.Execute ssql, dbFailOnError
    
    'Ouverture des tables
    Set rsAbo = CurrentDb.OpenRecordset("abonnement", dbOpenSnapshot)
    Set rsTmp = CurrentDb.OpenRecordset("select id, Tiers, date, montant from abotmp", dbOpenDynaset)

    'Boucle pour lire les enregistrements de la table abonnement
    Do While Not rsAbo.EOF
        'initialisation des variables
        dte = rsAbo!DateDebut
        choix = rsAbo!TypePeriod & rsAbo!Methode
        tableauSem sem
        'On v�rifie que la date de d�but est bien inf�rieur � la date de fin
        If (dte < rsAbo!DateFin) Then
            'si Quotidien ou hebdo1 alors on tient compte de la date de d�but
            If choix = 11 Or choix = 21 Then
                If EcrireTbl(rsTmp, rsAbo!IdTiers, dte, rsAbo!Montant) = -1 Then Exit Sub
            'si hebdo2 : par jour de semaine on v�rifie que la premi�re date calcul�e = date de d�but
            ElseIf choix = 22 Then
                If PremJourSemHebdo2(sem, dte) = True Then
                    If EcrireTbl(rsTmp, rsAbo!IdTiers, dte, rsAbo!Montant) = -1 Then Exit Sub
                End If
            ElseIf choix = 31 Then
                If Day(dte) = rsAbo!JourMois Then
                    If EcrireTbl(rsTmp, rsAbo!IdTiers, dte, rsAbo!Montant) = -1 Then Exit Sub
                End If
            ElseIf choix = 32 Then
                If dte = Mens2(dte, rsAbo!Mois, rsAbo!Nieme, rsAbo!JourSem, True) Then
                    If EcrireTbl(rsTmp, rsAbo!IdTiers, dte, rsAbo!Montant) = -1 Then Exit Sub
                End If
            ElseIf choix = 41 Then
                If dte = An1(dte, rsAbo!JourMois, rsAbo!Mois, True) Then
                    If EcrireTbl(rsTmp, rsAbo!IdTiers, dte, rsAbo!Montant) = -1 Then Exit Sub
                End If
            ElseIf choix = 42 Then
                dte = An2(dte, rsAbo!Nieme, rsAbo!JourSem, rsAbo!Mois, 0)
                If EcrireTbl(rsTmp, rsAbo!IdTiers, dte, rsAbo!Montant) = -1 Then Exit Sub
            End If
        Else
            Exit Sub
        End If
        
        'Boucle jusque la date de fin
        Do While dte < rsAbo!DateFin
        
            'Calcule la prochaine date selon le type de p�riodeicit�
            Select Case rsAbo!TypePeriod
                Case PERIOD_QUOT
                    dte = Quot1(dte, rsAbo!IntervJour)
                Case PERIOD_HEBDO
                    If rsAbo!Methode = 1 Then
                       dte = Hebdo1(dte, rsAbo!IntervSem)
                    Else
                        dte = Hebdo2(dte, sem, False)
                    End If
                Case PERIOD_MENS
                    If rsAbo!Methode = 1 Then
                        dte = Mens1(dte, rsAbo!IntervMois, rsAbo!JourMois, False)
                    Else
                        dte = Mens2(dte, rsAbo!Mois, rsAbo!Nieme, rsAbo!JourSem, False)
                    End If
                Case PERIOD_ANNUEL
                    If rsAbo!Methode = 1 Then
                        dte = An1(dte, rsAbo!JourMois, rsAbo!Mois, False)
                    Else
                        dte = An2(dte, rsAbo!Nieme, rsAbo!JourSem, rsAbo!Mois, 2)
                    End If
            End Select
            
            'Ecrit la date calcul�e dans la table temporaire
            If EcrireTbl(rsTmp, rsAbo!IdTiers, dte, rsAbo!Montant) = -1 Then Exit Sub
        Loop
        
        rsAbo.MoveNext
    Loop
    
    rsAbo.Close
    rsTmp.Close
    
    Set rsAbo = Nothing
    Set rsTmp = Nothing
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' V�rifie si la date de d�but correspond au ni�me jour de la semaine du mois/ann�e
Private Function PremierJourAn2(DateDebut As Date, Nieme As Long, JourSem As Long, Mois As Long) As Boolean
On Error GoTo erreur
    Dim dte As Date
    dte = An2(DateDebut, Nieme, JourSem, Mois, 1)
    PremierJourAn2 = (dte = DateDebut)
Fin:
    Exit Function
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
' Ouvre le formulaire de la liste des paiements temporaires
Private Sub btnListePaiem_Click()
On Error GoTo Err_btnListePaiem_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "AboTmp"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnListePaiem_Click:
    Exit Sub

Err_btnListePaiem_Click:
    MsgBox Err.Description
    Resume Exit_btnListePaiem_Click
    
End Sub
' Ouvre le formulaire de la liste des paiements temporaires (doublon)
Private Sub btnListepaiement_Click()
On Error GoTo Err_btnListepaiement_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "AboTmp"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnListepaiement_Click:
    Exit Sub

Err_btnListepaiement_Click:
    MsgBox Err.Description
    Resume Exit_btnListepaiement_Click
    
End Sub
