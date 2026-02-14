
VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_AboFiltre"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub BtnMoisC_Click()
    On Error GoTo erreur
    Dim DateDebut As Date
    Dim dateMoisSuivant As Date
    DateDebut = "01/" & Month(Now()) & "/" & Year(Now())
    dateMoisSuivant = DateAdd("m", 1, DateDebut)
    Me.date1 = DateDebut
    Me.date2 = DateAdd("d", -1, dateMoisSuivant)

Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
   
End Sub

Private Sub btnOk_Click()
    On Error GoTo erreur
    If Me.Dirty Then Me.Dirty = False
    Forms!aboTmp.Requery
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub


Private Sub Form_Current()

End Sub
