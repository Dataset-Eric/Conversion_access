Attribute VB_Name = "ModDate"
Option Compare Database
Option Explicit

Public Const NbrAnnee = 5 'Permet de v�rifier la incoh�rence d'une date trop ancienne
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

Public Function DateLimite(maDate As Date, NbrAnnee As Integer) As Boolean
    On Error GoTo erreur
    'modif du 8/12/2018 � la demande de fabrice
    'premi�re fature est en 2011
    If maDate <> "00:00:00" Then
        If Year(maDate) < 2011 Then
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

Public Function DaysInMonth(ByVal nMonth As Integer, ByVal nYear As Integer) As Integer

    DaysInMonth = Day(DateAdd("d", -1, DateAdd("m", 1, DateSerial(nYear, nMonth, 1))))

End Function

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
