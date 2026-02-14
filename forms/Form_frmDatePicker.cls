VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmDatePicker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmDatePicker
' Description : Boite de dialogue modale de selection de date
'               Affiche un calendrier mensuel interactif
' Dependances : Module modDatePicker
'=============================================================
Option Compare Database
Option Explicit

Private myDate As Date     ' current date
Private myYear As Long  ' current year
Private myMonth As Long ' current month
Private myDay As Long   ' current day of month

Private SelectedDate As Date     ' selected date
Private SelectedYear As Long  ' selected year
Private SelectedMonth As Long ' selected month
Private SelectedDay As Long ' selected day

Private cmdCurrentDay As CommandButton ' day button corresponding to myDay

' Initialise le calendrier avec la date courante ou la date transmise
Private Sub Form_Load()

On Error GoTo Err_Handler

' initialize null return value
    modDatePicker.ReturnValue = Null

If modDatePicker.Running Then
    'normal mode for form - use to select dates
    'set dialog box caption
    Me.Caption = modDatePicker.Prompt
    Me.LblHeader.visible = True
    Me.cmdCancel.Caption = "Cancel"
Else
    'use to display calendar only
    Me.cmdCancel.Caption = "Close"
    Me.LblHeader.visible = False
End If

' if there is a valid date to initialize to, use it.
' otherwise, default to current date
    If IsDate(modDatePicker.InitDate) Then
        myDate = modDatePicker.InitDate
        Me.txtSelectedDate = myDate
        Me.txtSelectedDate.visible = True
    Else
        myDate = Date
        Me.txtSelectedDate.visible = False
    End If
    
    SelectedYear = Year(myDate)
    SelectedMonth = Month(myDate)
    SelectedDay = Day(myDate)

' Set myYear, myMonth, and myDay according to myDate and draw calendar grid.
    DateToElements

' If possible, set focus on the date button corresponding to myDay.
    If Not cmdCurrentDay Is Nothing Then cmdCurrentDay.SetFocus

    Me.Repaint

Exit_Handler:
    Exit Sub

Err_Handler:
    MsgBox "Error " & Err.Number & " in Form_Load procedure : " & Err.Description
    Resume Exit_Handler

End Sub

' Set return value and close dialog box (allow calling
' procedure to continue.
Private Sub Done(Optional Cancel As Boolean = False)

On Error GoTo Err_Handler
    If Not Cancel Then
        modDatePicker.ReturnValue = myDate
    End If
    Me.visible = False

Exit_Handler:
    Exit Sub

Err_Handler:
    MsgBox "Error " & Err.Number & " in 'Done' procedure : " & Err.Description
    Resume Exit_Handler
End Sub

' Cancel button quits without returning a value
Private Sub cmdCancel_Click()

On Error GoTo Err_Handler

    Done Cancel:=True

Exit_Handler:
    Exit Sub

Err_Handler:
    MsgBox "Error " & Err.Number & " in cmdCancel_Click procedure : " & Err.Description
    Resume Exit_Handler

End Sub

' House-keeping methods

' This method is called when myDate has been changed. It
' reflects that change in myYear, myMonth, and myDay.
Private Sub DateToElements()

On Error GoTo Err_Handler

    myYear = Year(myDate)
    myMonth = Month(myDate)
    myDay = Day(myDate)
    
    txtYear = myYear
    cboMonth = myMonth
    
    DrawDateButtons

Exit_Handler:
    Exit Sub

Err_Handler:
    MsgBox "Error " & Err.Number & " in DateToElements procedure : " & Err.Description
    Resume Exit_Handler
End Sub

' This method is called when myYear, myMonth, or myDay have
' been changed. It reflects that change in myDate.
Private Sub ElementsToDate()

On Error GoTo Err_Handler

    myDate = DateSerial(myYear, myMonth, myDay)
    DrawDateButtons

Exit_Handler:
    Exit Sub

Err_Handler:
    MsgBox "Error " & Err.Number & " in ElementsToDate procedure : " & Err.Description
    Resume Exit_Handler
End Sub

' This method draws the date buttons on the 7 x 6 grid.
Private Sub DrawDateButtons()

On Error GoTo Err_Handler

Dim MonthDayOne As Date, MonthLength As Long, DayOfWeek As Long
Dim I As Long, Y As Long, x As Long, btn As CommandButton

' first day of this month:
MonthDayOne = DateSerial(myYear, myMonth, 1)
' day of week (Sun = 1) on which the first of the month falls:
DayOfWeek = DatePart("w", MonthDayOne, vbSunday)
' length of this month:
MonthLength = DatePart("d", DateAdd("d", -1, DateAdd("m", 1, MonthDayOne)))

' Initialize i to be what day of the month button (0, 0) will
' be on. If the first of the month is Sun, start with i = 1.
' If the first of the month is Mon or Tue, start with i = 0 or
' i = -1, respectively.

' y and x count the current row and column where we are on the
' grid.

Set cmdCurrentDay = Nothing

I = 2 - DayOfWeek
For Y = 0 To 5
    For x = 0 To 6
        Set btn = Me.Controls("d" & Y & x)
        ' If i falls within legal days for this month, show
        ' this button.
        If (I >= 1) And (I <= MonthLength) Then
            btn.Caption = I
            btn.Tag = I
            btn.visible = True
           ' btn.BackColor = vbWhite
        ' If i isn't a legal day, hide this button.
        Else
            btn.visible = False
        End If
        ' If we've arrived at myDay, make a note so we can
        ' later set focus on this button.
        If I = SelectedDay And txtYear = SelectedYear And cboMonth = SelectedMonth Then
            Set cmdCurrentDay = btn
            btn.BackColor = ColLemon
            btn.ForeColor = ColDarkRed
            btn.FontWeight = 600
            btn.FontSize = 10
        Else
            btn.BackColor = ColPaleGrey
            btn.ForeColor = ColDarkBlue
            btn.FontWeight = 400
            btn.FontSize = 8
        End If
        ' Advance to next day.
        I = I + 1
    Next
Next

Exit_Handler:
    Exit Sub

Err_Handler:
    MsgBox "Error " & Err.Number & " in DrawDateButtons procedure : " & Err.Description
    Resume Exit_Handler

End Sub

' handle on on-screen year and month controls

' Year control: previous button, textbox, and next button
Private Sub cmdPrevYear_Click()

On Error GoTo Err_Handler

myDate = DateAdd("yyyy", -1, myDate) 'go back one year
DateToElements
DoEvents

Exit_Handler:
    Exit Sub

Err_Handler:
    MsgBox "Error " & Err.Number & " in cmdPrevYear_Click procedure : " & Err.Description
    Resume Exit_Handler
    
End Sub

' Repositionne le calendrier sur la date du jour
Private Sub Today_Click()

On Error GoTo Err_Handler

    cboMonth = Month(Date)
    txtYear = Year(Date)

    ElementsToDate
    Me.Refresh

Exit_Handler:
    Exit Sub

Err_Handler:
    MsgBox "Error " & Err.Number & " in Today_Click procedure : " & Err.Description
    Resume Exit_Handler

End Sub

' Met a jour le calendrier apres modification manuelle de l'annee
Private Sub txtYear_AfterUpdate()

On Error GoTo Err_Handler
    myYear = txtYear.Value
    ElementsToDate

Exit_Handler:
    Exit Sub

Err_Handler:
    MsgBox "Error " & Err.Number & " in txtYear_AfterUpdate procedure : " & Err.Description
    Resume Exit_Handler
End Sub
' Avance le calendrier d'une annee
Private Sub cmdNextYear_Click()

On Error GoTo Err_Handler
    myDate = DateAdd("yyyy", 1, myDate) 'go forward one year
    DateToElements
    DoEvents

Exit_Handler:
    Exit Sub

Err_Handler:
    MsgBox "Error " & Err.Number & " in cmdNextYear_Click procedure : " & Err.Description
    Resume Exit_Handler
End Sub

' Month control: previous button, textbox, and next button
Private Sub cmdPrevMonth_Click()

On Error GoTo Err_Handler
    myDate = DateAdd("m", -1, myDate) 'go back one month
    DateToElements
    DoEvents

Exit_Handler:
    Exit Sub

Err_Handler:
    MsgBox "Error " & Err.Number & " in cmdPrevMonth_Click procedure : " & Err.Description
    Resume Exit_Handler
End Sub
' Met a jour le calendrier apres selection d'un mois dans la liste
Private Sub cboMonth_AfterUpdate()

On Error GoTo Err_Handler
    myMonth = cboMonth.Value
    ElementsToDate

Exit_Handler:
    Exit Sub

Err_Handler:
    MsgBox "Error " & Err.Number & " in cboMonth_AfterUpdate procedure : " & Err.Description
    Resume Exit_Handler

End Sub
' Avance le calendrier d'un mois
Private Sub cmdNextMonth_Click()

On Error GoTo Err_Handler
    myDate = DateAdd("m", 1, myDate) 'go forward one month
    DateToElements
    DoEvents

Exit_Handler:
    Exit Sub

Err_Handler:
    MsgBox "Error " & Err.Number & " in cmdNextMonth_Click procedure : " & Err.Description
    Resume Exit_Handler
End Sub

' handle the buttons on the calendar grid

Private Sub DateClick(num As String)

On Error GoTo Err_Handler

    myDay = Me.Controls("d" & num).Tag
    ElementsToDate
    Done ' return to the procedure that called the calendar form

Exit_Handler:
    Exit Sub

Err_Handler:
    MsgBox "Error " & Err.Number & " in DateClick procedure : " & Err.Description
    Resume Exit_Handler
End Sub

' date picker buttons
Private Sub d00_Click()

DateClick "00"

   
End Sub
Private Sub d01_Click()

DateClick "01"

End Sub
Private Sub d02_Click()

DateClick "02"

End Sub
Private Sub d03_Click()

DateClick "03"

End Sub
Private Sub d04_Click()

DateClick "04"

End Sub
Private Sub d05_Click()

DateClick "05"

End Sub
Private Sub d06_Click()

DateClick "06"

End Sub
Private Sub d10_Click()

DateClick "10"

End Sub
Private Sub d11_Click()

DateClick "11"

End Sub
Private Sub d12_Click()

DateClick "12"

End Sub
Private Sub d13_Click()

DateClick "13"

End Sub
Private Sub d14_Click()

DateClick "14"

End Sub
Private Sub d15_Click()

DateClick "15"

End Sub
Private Sub d16_Click()

DateClick "16"

End Sub
Private Sub d20_Click()

DateClick "20"

End Sub
Private Sub d21_Click()

DateClick "21"

End Sub
Private Sub d22_Click()

DateClick "22"

End Sub
Private Sub d23_Click()

DateClick "23"

End Sub
Private Sub d24_Click()

DateClick "24"

End Sub
Private Sub d25_Click()

DateClick "25"

End Sub
Private Sub d26_Click()

DateClick "26"

End Sub

Private Sub d30_Click()

DateClick "30"

End Sub

Private Sub d31_Click()

DateClick "31"

End Sub
Private Sub d32_Click()

DateClick "32"

End Sub
Private Sub d33_Click()

DateClick "33"

End Sub

Private Sub d34_Click()

DateClick "34"

End Sub

Private Sub d35_Click()

DateClick "35"

End Sub

Private Sub d36_Click()

DateClick "36"

End Sub

Private Sub d40_Click()

DateClick "40"

End Sub

Private Sub d41_Click()

DateClick "41"

End Sub
Private Sub d42_Click()

DateClick "42"

End Sub
Private Sub d43_Click()

DateClick "43"

End Sub
Private Sub d44_Click()

DateClick "44"

End Sub
Private Sub d45_Click()

DateClick "45"

End Sub
Private Sub d46_Click()

DateClick "46"

End Sub
Private Sub d50_Click()

DateClick "50"

End Sub
Private Sub d51_Click()

DateClick "51"

End Sub
Private Sub d52_Click()

DateClick "52"

End Sub
Private Sub d53_Click()

DateClick "53"

End Sub
Private Sub d54_Click()

DateClick "54"

End Sub
Private Sub d55_Click()

DateClick "55"

End Sub
Private Sub d56_Click()

DateClick "56"

End Sub
