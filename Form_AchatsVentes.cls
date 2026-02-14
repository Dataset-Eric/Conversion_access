VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_AchatsVentes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub btnNouveau_Click()
    On Error GoTo erreur
    Dim SF As New SubForm
    Dim rst As New ADODB.Recordset
    Dim ssql As String
    Dim num As Double
    'Aller sur le sous formulaire des factures
    Set SF = Forms("AchatsVentes").Form("frmPiece")
    SF.SetFocus
    SF!Piece.SetFocus
    'Trier sur les num�ros de piece
    DoCmd.RunCommand acCmdSortAscending
    'Aller sur le dernier enregistrement
    DoCmd.GoToRecord , , acLast
    num = SF!Piece
    'Ajouter un nouvel enregistrement
    DoCmd.GoToRecord , , acNewRec
    SF!Piece = num + 1
    SF!Date.SetFocus
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub btnPrec_Click()
On Error GoTo Err_btnPrec_Click


    DoCmd.GoToRecord , , acPrevious
    Me.frmPiece.SetFocus
    Call Dernier
    
Exit_btnPrec_Click:
    Exit Sub

Err_btnPrec_Click:
    MsgBox Err.Description
    Resume Exit_btnPrec_Click
    
End Sub
Private Sub btnSuiv_Click()
On Error GoTo Err_btnSuiv_Click


    DoCmd.GoToRecord , , acNext
    Me.frmPiece.SetFocus
    Call Dernier
    
Exit_btnSuiv_Click:
    Exit Sub

Err_btnSuiv_Click:
    MsgBox Err.Description
    Resume Exit_btnSuiv_Click
    
End Sub
Private Sub Commande19_Click()
On Error GoTo Err_Commande19_Click


    If Me.Dirty Then Me.Dirty = False

Exit_Commande19_Click:
    Exit Sub

Err_Commande19_Click:
    MsgBox Err.Description
    Resume Exit_Commande19_Click
    
End Sub


Private Sub Form_Activate()
On Error GoTo erreur
    Me.frmPiece.SetFocus
    Call Dernier
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub Dernier()
On Error GoTo erreur
    Me.frmPiece.SetFocus
    DoCmd.GoToRecord , , acLast
    DoCmd.GoToRecord , , acNewRec
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


Private Sub cboJou_AfterUpdate()
    On Error GoTo erreur
    ' Rechercher l'enregistrement correspondant au contr�le.
    Dim rs As Object

    Set rs = Me.Recordset.Clone
    rs.FindFirst "[CODEJ] = '" & Me![cboJou] & "'"
    Me.Bookmark = rs.Bookmark
    Call Dernier
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub btnClose_Click()
On Error GoTo Err_btnClose_Click


    If Me.Dirty Then Me.Dirty = False
    DoCmd.Close

Exit_btnClose_Click:
    Exit Sub

Err_btnClose_Click:
    MsgBox Err.Description
    Resume Exit_btnClose_Click
    
End Sub
