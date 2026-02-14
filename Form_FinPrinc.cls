VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FinPrinc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Dim fReserve As Form_FinPrinc

Private Sub btnNouveau_Click()
    On Error GoTo erreur
    
    Dim SF As New SubForm
    Dim sfDet As New SubForm
    Dim numInt As Long
    Dim AncDate As Date
    Dim Total As Double
    
    Set SF = Forms("finPrinc").Form("FinExt")
    Set sfDet = Forms("finPrinc").Form("finDet")
    
    SF.SetFocus
    SF!Extrait.SetFocus
    'Trier le sous formulaire par num�ro d'extrait
    'RunCommand acCmdSortAscending
    DoCmd.GoToRecord , , acLast
    
    'Dernier num�ro
    numInt = SF!Extrait

    'Derni�re date
    AncDate = SF!DateExtrait

    If Not IsNull(Form_FinPrinc.FinDet!Total) Then
        Total = Form_FinPrinc.FinDet!Total
    End If
    
    DoCmd.GoToRecord , , acNewRec
    
    SF!Extrait = numInt + 1
    
    If IsDate(AncDate) Then
        SF!DateExtrait = AncDate + 1
    End If
    
    SF!SI = Total
    SF!DateExtrait.SetFocus
    Form_FinDet.DateExt = SF!DateExtrait
    
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

Private Sub btnPrec_Click()
On Error GoTo Err_btnPrec_Click

    DoCmd.GoToRecord , , acPrevious
    Me.FinExt.SetFocus
    DoCmd.GoToRecord , , acNewRec
    DoCmd.GoToRecord , , acPrevious
    DoCmd.GoToRecord , , acNext
    
Exit_btnPrec_Click:
    Exit Sub

Err_btnPrec_Click:
    MsgBox Err.Description
    Resume Exit_btnPrec_Click
    
End Sub
Private Sub btnSuiv_Click()
On Error GoTo Err_btnSuiv_Click
    DoCmd.GoToRecord , , acNext
    Me.FinExt.SetFocus
    DoCmd.GoToRecord , , acNewRec
    DoCmd.GoToRecord , , acPrevious
    DoCmd.GoToRecord , , acNext
    
Exit_btnSuiv_Click:
    Exit Sub

Err_btnSuiv_Click:
    MsgBox Err.Description & Err.Number
    Resume Exit_btnSuiv_Click
    
End Sub

Private Sub cboJou_AfterUpdate()
    On Error GoTo erreur
    Dim rs As Object
    Set rs = Me.Recordset.Clone
    rs.FindFirst "CodeJ='" & Me.cboJou & "'"
    Me.Bookmark = rs.Bookmark
    Call Dernier
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


Private Sub Commande38_Click()
    RunCommand acCmdTileHorizontally
End Sub

Private Sub Form_Load()
On Error GoTo erreur

Call Dernier
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Public Sub Dernier()
    On Error GoTo erreur
    Me.FinExt.SetFocus
    DoCmd.GoToRecord , , acLast
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin

End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error GoTo erreur
    'Form_frmMenu.SetFocus
    'DoCmd.Restore
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub BascRes_Click()
On Error GoTo Err_R�serve_Click
    If BascRes.Value = True Then
        'Minimiser le menu
        Form_frmMenu.SetFocus
        DoCmd.Minimize
        Set fReserve = New Form_FinPrinc
        fReserve.Filter = "CodeJ='RES'"
        fReserve.FilterOn = True
        fReserve.SetFocus
        DoCmd.RunCommand acCmdTileHorizontally
    Else
        DoCmd.Close
    End If


Exit_R�serve_Click:
    Exit Sub

Err_R�serve_Click:
    MsgBox Err.Description
    Resume Exit_R�serve_Click
    
End Sub

Private Sub btnControleCaisse_Click()
On Error GoTo Err_btnControleCaisse_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmLiqBal"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnControleCaisse_Click:
    Exit Sub

Err_btnControleCaisse_Click:
    MsgBox Err.Description
    Resume Exit_btnControleCaisse_Click
    
End Sub
Private Sub btnActualiser_Click()
On Error GoTo Err_btnActualiser_Click


    DoCmd.RunCommand acCmdRefresh

Exit_btnActualiser_Click:
    Exit Sub

Err_btnActualiser_Click:
    MsgBox Err.Description
    Resume Exit_btnActualiser_Click
    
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
