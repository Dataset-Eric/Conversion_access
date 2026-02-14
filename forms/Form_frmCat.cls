VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmCat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmCat
' Description : Gestion des categories comptables (ajout/modification)
' Dependances : Form_Cat, Form_frmgroupecompte, Type Categorie
'=============================================================
Option Compare Database
Option Explicit

' Ouvre le formulaire de gestion des groupes de comptes
Private Sub btnGroupe_Click()
    On Error GoTo erreur
    DoCmd.OpenForm "frmgroupecompte"
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Ferme le formulaire
Private Sub CmdFermer_Click()
On Error GoTo Err_CmdFermer_Click


    DoCmd.Close

Exit_CmdFermer_Click:
    Exit Sub

Err_CmdFermer_Click:
    MsgBox Err.Description
    Resume Exit_CmdFermer_Click
    
End Sub

' Determine automatiquement le type, sens et taux selon le numero de compte
Private Sub cpte_AfterUpdate()
    On Error GoTo erreur
    Select Case Left(Cpte, 2)
        Case "60"
            Me.TypeCat = "M"
            Me.RD = "D"
            Me.Taux = "6"
        Case "61"
            Me.TypeCat = "S"
            Me.RD = "D"
            Me.Taux = "21"
        Case "62"
            Me.TypeCat = "R"
            Me.RD = "D"
            Me.Taux = "21"
        Case "70"
            Me.TypeCat = "V"
            Me.RD = "R"
            Me.Taux = "21"
        Case Else
            Me.Taux = "0"
    End Select
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Ouvre la fiche categorie correspondant au compte en double-clic
Private Sub cpte_DblClick(Cancel As Integer)
    DoCmd.OpenForm "cat", , , "cpte='" & EchapperSQL(Me.Cpte) & "'"
End Sub
' Ouvre le formulaire des types de categories
Private Sub btnTypecat_Click()
On Error GoTo Err_btnTypecat_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "Type Cat�gorie"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnTypecat_Click:
    Exit Sub

Err_btnTypecat_Click:
    MsgBox Err.Description
    Resume Exit_btnTypecat_Click
    
End Sub
