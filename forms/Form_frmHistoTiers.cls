VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmHistoTiers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmHistoTiers
' Description : Historique des factures par tiers avec filtre
'               paye/non paye et recherche par tiers
' Dependances : Sous-formulaire HistoTiers2, formulaire frmTiers,
'               formulaire filtreRapp08
'=============================================================
Option Compare Database
Option Explicit

' Filtre le sous-formulaire selon le statut paye/non paye
Private Sub chkPaye_AfterUpdate()
    On Error GoTo erreur
    Dim SF As Object
    Set SF = Me.HistoTiers2
    If Me.chkPaye = True Then
        SF.Form.FilterOn = False
    Else
        SF.Form.Filter = "pay�=" & chkPaye
        SF.Form.FilterOn = True
    End If
    SF.Requery
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Initialise le filtre paye au chargement du formulaire
Private Sub Form_Load()
    Call chkPaye_AfterUpdate
    Me.Modifiable8.SetFocus
End Sub

' Lance la recherche de tiers apres modification du champ de recherche
Private Sub Modifiable8_AfterUpdate()
    On Error GoTo erreur
    Call RechTiers
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
' Recherche et positionne sur le tiers correspondant a l'identifiant saisi
Private Sub RechTiers()
    On Error GoTo erreur
    ' Rechercher l'enregistrement correspondant au contr�le.
    Dim rs As Object
    Me.FilterOn = False
    Set rs = Me.Recordset.Clone
    rs.FindFirst "[id] = " & str(Me![Modifiable8])
    If Not rs.NoMatch Then
        Me.Bookmark = rs.Bookmark
    End If

Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
' Ouvre le formulaire de filtre par date (filtreRapp08)
Private Sub btndate_Click()
On Error GoTo Err_btndate_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "filtreRapp08"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btndate_Click:
    Exit Sub

Err_btndate_Click:
    MsgBox Err.Description
    Resume Exit_btndate_Click
    
End Sub
' Ouvre la fiche tiers et positionne sur la reference courante
Private Sub btnTiers_Click()
On Error GoTo Err_btnTiers_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmTiers"
    
    DoCmd.OpenForm stDocName
    DoCmd.FindRecord Me.Ref
    
    
Exit_btnTiers_Click:
    Exit Sub

Err_btnTiers_Click:
    MsgBox Err.Description
    Resume Exit_btnTiers_Click
    
End Sub
' Actualise les donnees du formulaire et repositionne sur le tiers courant
Private Sub btnActualiser_Click()
On Error GoTo Err_btnActualiser_Click


    DoCmd.RunCommand acCmdRefresh
    Me.Requery
    Call RechTiers
Exit_btnActualiser_Click:
    Exit Sub

Err_btnActualiser_Click:
    MsgBox Err.Description
    Resume Exit_btnActualiser_Click
    
End Sub
