VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmLiqBal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmLiqBal
' Description : Formulaire principal de liquidit�s et balance
'               (contr�le caisse, rapports, comptage)
' D�pendances : Form_FrmLiqBalJour, rapports CtlCaisse et
'               CtlCaisseSynth, requ�tes Ctl00-Ctl05
'=============================================================
Option Compare Database
Option Explicit
' Actualise tous les sous-formulaires via le formulaire journalier
Private Sub btnActualiserTout_Click()
On Error GoTo Err_btnActualiserTout_Click

    Form_FrmLiqBalJour.requeryFrm

Exit_btnActualiserTout_Click:
    Exit Sub

Err_btnActualiserTout_Click:
    MsgBox Err.Description
    Resume Exit_btnActualiserTout_Click
    
End Sub

' Ouvrir le rapport de controle de caisse non definitif
Private Sub btnCtlCaisseND_Click()
    Dim stDocName As String
    runReqCtrlCaisse
    stDocName = "CtlCaisse"
    DoCmd.OpenReport stDocName, acViewPreview, , , , 2
End Sub

' Ouvrir le rapport de controle de caisse total
Private Sub btnCtlCaisseTotal_Click()
    Dim stDocName As String
    runReqCtrlCaisse
    stDocName = "CtlCaisse"
    DoCmd.OpenReport stDocName, acViewPreview, , , , 1
End Sub

' Ouvrir le formulaire principal de gestion financiere
Private Sub btnOuvrirCaisse_Click()
On Error GoTo Err_btnOuvrirCaisse_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "finprinc"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnOuvrirCaisse_Click:
    Exit Sub

Err_btnOuvrirCaisse_Click:
    MsgBox Err.Description
    Resume Exit_btnOuvrirCaisse_Click
    
End Sub

' Positionner sur le dernier enregistrement au chargement
Private Sub Form_Load()
    Dernier
    
End Sub

' Se positionner sur le dernier enregistrement du sous-formulaire
Public Sub Dernier()
    On Error GoTo erreur
    Me.FrmLiqBalJour.SetFocus
    DoCmd.GoToRecord , , acNewRec
    DoCmd.GoToRecord , , acPrevious
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin

End Sub

' Ouvrir le rapport de synthese de controle de caisse complet
Private Sub btnOpenRepSynth_Click()
On Error GoTo Err_btnOpenRepSynth_Click
        
   
    DoCmd.OpenReport "CtlCaisseSynth", acViewPreview, , , , ConstTypeCtrl.TOUT
    

Exit_btnOpenRepSynth_Click:
    Exit Sub

Err_btnOpenRepSynth_Click:
    MsgBox Err.Description
    Resume Exit_btnOpenRepSynth_Click
    
End Sub
' Executer les requetes de controle de caisse (suppression, terminal, credit, mouvements)
Private Sub runReqCtrlCaisse()
    CurrentDb.Execute "Ctl00_supp", dbFailOnError
    CurrentDb.Execute "Ctl02_TermPaiem", dbFailOnError
    CurrentDb.Execute "Ctl03_Credit", dbFailOnError
    CurrentDb.Execute "Ctl05_mvtCaisse", dbFailOnError
End Sub

' Ouvrir le rapport de controle de caisse officiel
Private Sub btnRepCtrlCaisse2_Click()
On Error GoTo Err_btnRepCtrlCaisse2_Click

    runReqCtrlCaisse
    DoCmd.OpenReport "CtlCaisseSynth", acViewPreview, , , , ConstTypeCtrl.OFFIC

Exit_btnRepCtrlCaisse2_Click:
    Exit Sub

Err_btnRepCtrlCaisse2_Click:
    MsgBox Err.Description
    Resume Exit_btnRepCtrlCaisse2_Click
    
End Sub
' Ouvrir le rapport de comptage de caisse
Private Sub btnComptage_Click()
On Error GoTo Err_btnComptage_Click
    Dim stDocName As String
    stDocName = "ComptageRapport"
    DoCmd.OpenReport stDocName, acViewPreview

Exit_btnComptage_Click:
    Exit Sub

Err_btnComptage_Click:
    MsgBox Err.Description
    Resume Exit_btnComptage_Click
    
End Sub
