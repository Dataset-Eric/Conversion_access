VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_AboTmp2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_AboTmp2
' Description : Gestion des abonnements avec filtres par periode
' Dependances : modDatePicker, Form_abograph2, aboReport
'=============================================================
Option Compare Database
Option Explicit

' Filtre les abonnements pour le mois courant
Private Sub BtnMoisC_Click()
    Call MoisCourant(Me.date1, Me.date2)
    Me.aboTmp.Requery
    If Me.Dirty Then Me.Dirty = False
End Sub

' Filtre les abonnements pour le mois prochain
Private Sub btnMoisP_Click()
    Call MoisProchain(Me.date1, Me.date2)
    Me.aboTmp.Requery
    If Me.Dirty Then Me.Dirty = False
End Sub

' Filtre les abonnements pour la semaine courante
Private Sub btnSemC_Click()
    Call SemCourante(Me.date1, Me.date2)
    Me.aboTmp.Requery
    If Me.Dirty Then Me.Dirty = False
End Sub

' Filtre les abonnements pour la semaine prochaine
Private Sub btnSemP_Click()
    Call SemProchaine(Me.date1, Me.date2)
    Me.aboTmp.Requery
    If Me.Dirty Then Me.Dirty = False
End Sub

' Ouvre le selecteur de date pour la date de debut
Private Sub Date1_Click()
    modDatePicker.InputDateField Me.date1, "Sélectionner une date"
End Sub

' Ouvre le selecteur de date pour la date de fin
Private Sub Date2_Click()
    modDatePicker.InputDateField Me.date2, "Sélectionner une date"
End Sub

' Initialise le formulaire avec la semaine prochaine par defaut
Private Sub Form_Load()
    Call SemProchaine(Me.date1, Me.date2)
    Me.aboTmp.Requery
    If Me.Dirty Then Me.Dirty = False
End Sub
' Ouvre le formulaire graphique des abonnements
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
' Ouvre le rapport d'abonnements en apercu avant impression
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
