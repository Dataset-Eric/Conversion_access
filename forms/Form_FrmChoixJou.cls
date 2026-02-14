VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FrmChoixJou"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : FrmChoixJou
' Description : Selection d'un journal pour le formulaire
'               de ventes
' Dependances : Form_frmVentes
'=============================================================
Option Compare Database
Option Explicit

' Fermeture du formulaire : transmet le journal choisi au formulaire de ventes
Private Sub Form_Close()
    If IsNull(ListeJou.Value) Then
        Form_frmVentes.JouChoisi = "Aucun"
    Else
        Form_frmVentes.JouChoisi = Me.ListeJou.Value
    End If
End Sub


' Double-clic sur un journal : valide la selection et ferme le formulaire
Private Sub ListeJou_DblClick(Cancel As Integer)
    Form_frmVentes.JouChoisi = Me.ListeJou.Value
    DoCmd.Close
End Sub
