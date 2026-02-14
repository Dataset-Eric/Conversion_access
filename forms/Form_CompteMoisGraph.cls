VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_CompteMoisGraph"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_CompteMoisGraph
' Description : Graphique des comptes par mois avec filtre de dates
' Dependances : Form_CompteMoisGraph1, GraphCpte
'=============================================================
Option Compare Database
Option Explicit

' Ouvre le formulaire de selection de date
Private Sub btndate_Click()
On Error GoTo Err_btndate_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "Date"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btndate_Click:
    Exit Sub

Err_btndate_Click:
    MsgBox Err.Description
    Resume Exit_btndate_Click
    
End Sub

' Actualise les donnees du formulaire
Private Sub btnRefresh_Click()
On Error GoTo erreur
    Me.Requery
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
' Ferme le formulaire
Private Sub btnFermer_Click()
On Error GoTo Err_btnFermer_Click


    DoCmd.Close

Exit_btnFermer_Click:
    Exit Sub

Err_btnFermer_Click:
    MsgBox Err.Description
    Resume Exit_btnFermer_Click
    
End Sub

' Actualise le sous-formulaire et le graphique apres changement de la date de debut
Private Sub Debut_AfterUpdate()
On Error GoTo erreur
    Me.CompteMoisGraph1.Requery
    Me.GraphCpte.Requery
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub



' Actualise le sous-formulaire et le graphique apres changement de la date de fin
Private Sub Fin_AfterUpdate()
On Error GoTo erreur
    Me.CompteMoisGraph1.Requery
    Me.GraphCpte.Requery
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
