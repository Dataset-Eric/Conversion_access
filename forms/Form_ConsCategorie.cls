VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_ConsCategorie"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_ConsCategorie
' Description : Consultation des ecritures par categorie comptable
' Dependances : Form_AchatsVentes
'=============================================================
Option Compare Database
Option Explicit

' Ouvre le formulaire AchatsVentes pour la piece selectionnee
Private Sub Piece_DblClick(Cancel As Integer)

On Error GoTo erreur

    DoCmd.OpenForm "AchatsVentes", acNormal, , "codeJ='" & EchapperSQL(Me.JOURNAL) & "'"
    DoCmd.FindRecord Me.Piece
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Exit Sub
End Sub
' Rafraichit l'affichage du formulaire
Private Sub btnActualiser_Click()
On Error GoTo Err_btnActualiser_Click


    DoCmd.RunCommand acCmdRefresh

Exit_btnActualiser_Click:
    Exit Sub

Err_btnActualiser_Click:
    MsgBox Err.Description
    Resume Exit_btnActualiser_Click
    
End Sub
