VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_AboTmp2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub BtnMoisC_Click()
    Call MoisCourant(Me.date1, Me.date2)
    Me.aboTmp.Requery
    If Me.Dirty Then Me.Dirty = False
End Sub

Private Sub btnMoisP_Click()
    Call MoisProchain(Me.date1, Me.date2)
    Me.aboTmp.Requery
    If Me.Dirty Then Me.Dirty = False
End Sub

Private Sub btnSemC_Click()
    Call SemProchaine(Me.date1, Me.date2)
    Me.aboTmp.Requery
    If Me.Dirty Then Me.Dirty = False
End Sub

Private Sub btnSemP_Click()
    Call SemCourante(Me.date1, Me.date2)
    Me.aboTmp.Requery
    If Me.Dirty Then Me.Dirty = False
End Sub

Private Sub Date1_Click()
    modDatePicker.InputDateField Me.date1, "S�lectionner une date"
End Sub

Private Sub Date2_Click()
    modDatePicker.InputDateField Me.date1, "S�lectionner une date"
End Sub

Private Sub Form_Load()
    Call SemProchaine(Me.date1, Me.date2)
    Me.aboTmp.Requery
    If Me.Dirty Then Me.Dirty = False
End Sub
Private Sub btngraph_Click()
On Error GoTo Err_btngraph_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "abograph2"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btngraph_Click:
    Exit Sub

Err_btngraph_Click:
    MsgBox Err.Description
    Resume Exit_btngraph_Click
    
End Sub
Private Sub btnrapp_Click()
On Error GoTo Err_btnrapp_Click

    Dim stDocName As String

    stDocName = "aboReport"
    DoCmd.OpenReport stDocName, acPreview

Exit_btnrapp_Click:
    Exit Sub

Err_btnrapp_Click:
    MsgBox Err.Description
    Resume Exit_btnrapp_Click
    
End Sub
