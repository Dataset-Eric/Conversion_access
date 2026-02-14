VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmGraphGroupeTiers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmGraphGroupeTiers
' Description : Affichage graphique des groupes de tiers
'               Filtrage par type et impression des rapports
' Dependances : formulaire Date, rapports RappGroupeTiers, RappFinTarte
'=============================================================
Option Compare Database
Option Explicit

' Filtrer les enregistrements selon le type de tiers selectionne
Private Sub cboTypeTiers_AfterUpdate()
    On Error GoTo erreur
    Dim rs As Object

    Set rs = Me.Recordset.Clone
    rs.FindFirst "[GrTypeTiers] = '" & EchapperSQL(Me![cboTypeTiers]) & "'"
    If Not rs.NoMatch Then Me.Bookmark = rs.Bookmark
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Rafraichir le graphique apres changement de type
Private Sub cboTypeTiers_Change()
    Me.graph1.Requery
End Sub
' Ouvrir le formulaire de selection de date
Private Sub Commande10_Click()
On Error GoTo Err_Commande10_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "Date"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_Commande10_Click:
    Exit Sub

Err_Commande10_Click:
    MsgBox Err.Description
    Resume Exit_Commande10_Click
    
End Sub
' Ouvrir le rapport des groupes de tiers
Private Sub BtnRapport_Click()
On Error GoTo Err_BtnRapport_Click

    Dim stDocName As String

    stDocName = "RappGroupeTiers"
    DoCmd.OpenReport stDocName, acPreview

Exit_BtnRapport_Click:
    Exit Sub

Err_BtnRapport_Click:
    MsgBox Err.Description
    Resume Exit_BtnRapport_Click
    
End Sub
' Ouvrir le rapport graphique en camembert
Private Sub btnGraphique_Click()
On Error GoTo Err_btnGraphique_Click

    Dim stDocName As String

    stDocName = "RappFinTarte"
    DoCmd.OpenReport stDocName, acPreview

Exit_btnGraphique_Click:
    Exit Sub

Err_btnGraphique_Click:
    MsgBox Err.Description
    Resume Exit_btnGraphique_Click
    
End Sub
