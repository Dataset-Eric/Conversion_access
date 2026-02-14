VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_CompteMois2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub cpte_DblClick(Cancel As Integer)
    On Error GoTo erreur
    DoCmd.OpenForm "cat", , , "Cpte='" & Me.Cpte & "'"
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
