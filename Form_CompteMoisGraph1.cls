VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_CompteMoisGraph1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub Cpte_Click()
    On Error GoTo erreur
    Parent!CompteMoisGraph2.Requery
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


Private Sub Form_Current()
On Error GoTo erreur
    Me.Parent.GraphCpte.Requery
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub NomCat_Click()
On Error GoTo erreur
    Parent!CompteMoisGraph2.Requery
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
