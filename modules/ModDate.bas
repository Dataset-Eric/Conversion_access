Attribute VB_Name = "ModDate"
'=============================================================
' Module : ModDate
' Description : Fonctions utilitaires de manipulation de dates
'   - Conversion numero de mois en nom francais
'   - Calcul de tranches d'echeance pour la balance agee
'   - Validation de dates (limite dans le passe)
'   - Navigation semaine/mois (courante, prochaine)
' Dependances : Requete croisee balAgee_5 (les tranches T0-T8 doivent correspondre)
'=============================================================
Option Compare Database
Option Explicit

Public Const NbrAnnee = 5 'Permet de verifier l'incoherence d'une date trop ancienne

' Retourne le nom francais d'un mois (1=Janvier ... 12=Decembre)
Public Function fctMois(I As Integer) As String
On Error GoTo erreur
    Select Case I
    Case 1
        fctMois = "Janvier"
    Case 2
        fctMois = "F�vrier"
    Case 3
        fctMois = "Mars"
    Case 4
        fctMois = "Avril"
    Case 5
        fctMois = "Mai"
    Case 6
        fctMois = "Juin"
    Case 7
        fctMois = "Juillet"
    Case 8
        fctMois = "Ao�t"
    Case 9
        fctMois = "Septembre"
    Case 10
        fctMois = "Octobre"
    Case 11
        fctMois = "Novembre"
    Case 12
        fctMois = "D�cembre"
    End Select
Fin:
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function

' Determine la tranche d'echeance pour la balance agee
' Tranches basees sur l'ecart en jours entre DateRef et Echeance :
'   T0: <= -90j (tres en retard), T1: -89 a -60j, T2: -59 a -30j, T3: -29 a -1j (en retard)
'   T4: 0 a 29j (a jour), T5: 30 a 59j, T6: 60 a 89j, T7: >= 90j (long terme)
' ATTENTION : modifier les entetes de la requete croisee balAgee_5 si modification des tranches
Public Function Tranche(DateRef As Date, Echeance As Date) As String
    On Error GoTo erreur
    Dim T(9) As String
    Dim NbrJours As Long
    'Attention ne pas oublier de modifier les entetes de la requete crois�e balAgee_5 si modification des Tranches
    T(0) = "T0"
    T(1) = "T1"
    T(2) = "T2"
    T(3) = "T3"
    T(4) = "T4"
    T(5) = "T5"
    T(6) = "T6"
    T(7) = "T7"
    T(8) = "T8"
    NbrJours = DateDiff("d", DateRef, Echeance)
    Select Case NbrJours
        Case Is <= -90
            Tranche = T(0)
        Case -89 To -60
            Tranche = T(1)
        Case -59 To -30
            Tranche = T(2)
        Case -29 To -1
            Tranche = T(3)
        Case 0 To 29
            Tranche = T(4)
        Case 30 To 59
            Tranche = T(5)
        Case 60 To 89
            Tranche = T(6)
        Case Is >= 90
            Tranche = T(7)
        Case Else
            Tranche = T(8)
    End Select
    
Fin:
    Exit Function
    
erreur:
    MsgBox Err.Description & " " & Err.Number
    Resume Fin
    
End Function

' Verifie si une date est anterieure a 2011 (premiere facture). Retourne True si la date est trop ancienne
Public Function DateLimite(maDate As Date, NbrAnnee As Integer) As Boolean
    On Error GoTo erreur
    'modif du 8/12/2018 � la demande de fabrice
    'premi�re fature est en 2011
    If maDate <> "00:00:00" Then
        If Year(maDate) < ANNEE_PREMIERE_FACTURE Then
            MsgBox "date trop loin dans le pass�"
            DateLimite = True
        Else
            DateLimite = False
        End If
    Else
        DateLimite = False
    End If
Fin:
    Exit Function
erreur:
    MsgBox Err.Description
    Resume Fin
End Function

' Renseigne date1 et date2 avec le lundi et dimanche de la semaine prochaine
Public Sub SemProchaine(ByRef date1 As Variant, ByRef date2 As Variant)
    On Error GoTo erreur
    Dim dte1 As Date
    Dim dte2 As Date
    Dim JourSem As Integer

    JourSem = Weekday(Now(), vbMonday)
    dte1 = Format(DateAdd("d", 8 - JourSem, Now()), "dd/mm/yyyy")
    dte2 = Format(DateAdd("d", 6, dte1), "dd/mm/yyyy")

    date1.Value = dte1
    date2.Value = dte2

Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
' Renseigne date1 et date2 avec le lundi et dimanche de la semaine courante
Public Sub SemCourante(ByRef date1, ByRef date2)
    On Error GoTo erreur
    Dim dte1 As Date
    Dim dte2 As Date
    Dim JourSem As Integer

    JourSem = Weekday(Now(), vbMonday)
    dte1 = Format(DateAdd("d", -JourSem + 1, Now()), "dd/mm/yyyy")
    dte2 = Format(DateAdd("d", 6, dte1), "dd/mm/yyyy")

    date1.Value = dte1
    date2.Value = dte2

Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Retourne le nombre de jours dans un mois donne
Public Function DaysInMonth(ByVal nMonth As Integer, ByVal nYear As Integer) As Integer

    DaysInMonth = Day(DateAdd("d", -1, DateAdd("m", 1, DateSerial(nYear, nMonth, 1))))

End Function

' Renseigne date1 et date2 avec le premier et dernier jour du mois courant
Public Sub MoisCourant(ByRef date1, ByRef date2)
    On Error GoTo erreur
    Dim dte1 As Date
    Dim dte2 As Date
    dte1 = DateSerial(Year(Now()), Month(Now()), 1)
    dte2 = DateSerial(Year(dte1), Month(dte1), DaysInMonth(Month(dte1), Year(dte1)))
    date1.Value = dte1
    date2.Value = dte2
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Renseigne date1 et date2 avec le premier et dernier jour du mois prochain
Public Sub MoisProchain(ByRef date1, ByRef date2)
    On Error GoTo erreur
    Dim dte1 As Date
    Dim dte2 As Date
    dte1 = DateSerial(Year(Now()), Month(Now()) + 1, 1)
    dte2 = DateSerial(Year(dte1), Month(dte1), DaysInMonth(Month(dte1), Year(dte1)))
    date1.Value = dte1
    date2.Value = dte2
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
' Borne une echeance a une annee : retourne le 1er janvier si avant, le 31 decembre si apres, sinon la date elle-meme
Public Function DateCalc(ByVal Echeance As Date, ByVal Annee As Integer) As Date
    On Error GoTo erreur
    
    If Year(Echeance) < Annee Then
        DateCalc = DateSerial(Annee, 1, 1)
    ElseIf Year(Echeance) = Annee Then
        DateCalc = Echeance
    Else
        DateCalc = DateSerial(Annee, 12, 31)
    End If
    
Fin:
    Exit Function
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Function
