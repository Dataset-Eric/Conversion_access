VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FinDet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_FinDet
' Description : D�tail des mouvements financiers (paiements)
'               Sous-formulaire de FinPrinc, affiche les lignes
'               de paiement par extrait
' D�pendances : FinPrinc, FinExt, TiersFacture, tables PaiemDet/Jou
'=============================================================
Option Compare Database
Option Explicit

' Date du dernier extrait (report�e entre les enregistrements)
Public DateExt As Date

Private Sub RechTypePaiem()
    On Error GoTo erreur
    Dim rst As DAO.Recordset
    Dim ssql As String
    ssql = "select codej, typepaiem from jou where codej='" & EchapperSQL(Forms!finprinc!CODEJ) & "'"
    Set rst = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    If Not IsNull(rst!TypePaiem) And rst!TypePaiem <> "" Then
        Me.cboTypePaiem = rst!TypePaiem
    End If
Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Sub

erreur:
    Resume Fin
End Sub

Private Sub btnFactAuto_Click()
    On Error GoTo erreur
    If IsNull(Me.cboTiers) Or IsNull(Me.Id) Or IsNull(Me.Date) Or Me.Montant = 0 Then
        MsgBox "Veuillez choisir un enregistrement non vide"
        Exit Sub
    End If
    
    If Me.Pay� = True Then
        MsgBox "la facture est d�j� lettr�e"
        Exit Sub
    End If
    
    If TypeTiers(Me.cboTiers) = "C" Or TypeTiers(Me.cboTiers) = "V" Then
        MsgBox "Veuillez choisir une d�pense"
        Exit Sub
    End If
    
    DoCmd.OpenForm "frmFactAuto1"
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

Private Sub cboTiers_GotFocus()
    Me.cboTiers.Requery
End Sub


Private Sub SauverDate()
On Error GoTo erreur
    DoCmd.GoToRecord , , acLast
    'Sauver date par d�faut
    If Not IsNull(Me.Date) Then
        DateExt = Me.Date
    End If
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

Private Sub DateAuto()
    On Error GoTo erreur

    If IsNull(Me.Date.Value) And DateExt <> 0 And DateExt <> #1/1/1900# Then
        Me.Date = Format(DateExt, "short date")
    End If

Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

Private Sub VerifExt()

    On Error GoTo erreur
    If Me.IdExt = 0 Or IsNull(Me.IdExt) Then
        MsgBox "Attention, veuillez d'abord entrer un num�ro d'extrait!"
        Me.Parent!FinExt.SetFocus
        Forms!finprinc!FinExt!Extrait.SetFocus
        Cancel = True
    End If
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub cboTypePaiem_GotFocus()
    Call RechTypePaiem
End Sub

Private Sub Date_AfterUpdate()
On Error GoTo erreur
    If IsDate(Me.Date) And Not IsNull(Me.Date) Then
        DateExt = Me.Date
    End If
Fin:
    Exit Sub

erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub btnTypeTiers_Click()
On Error GoTo Err_btnTypeTiers_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "TypeTiers"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnTypeTiers_Click:
    Exit Sub

Err_btnTypeTiers_Click:
    MsgBox Err.Description
    Resume Exit_btnTypeTiers_Click
    
End Sub
Private Sub btnLettrage_Click()
On Error GoTo Err_btnLettrage_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "TiersFacture"
    
    stLinkCriteria = "[id]=" & Me![cboTiers]
    DoCmd.OpenForm stDocName, , , stLinkCriteria
    LettrageAuto
Exit_btnLettrage_Click:
    Exit Sub

Err_btnLettrage_Click:
    MsgBox Err.Description
    Resume Exit_btnLettrage_Click
    
End Sub

Private Sub LettrageAuto()
    Dim rs As Object
    Dim f As Form
    Dim SF As SubForm
    Dim Montant As Double
    Set f = Forms!TiersFacture
    Set rs = Form_TiersFactDet.RecordsetClone
    If rs.RecordCount = 1 Then
        f.Form!TiersFact!Pay� = True
        Me.Pay� = True
    End If
End Sub

Private Sub MajDate()
On Error GoTo erreur
    If Not IsNull(Me.DateExt) And IsNull(Me.Date) And Me.DateExt <> 0 Then
        Me.Date = Me.DateExt
    End If
    Call RechTypePaiem
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

Private Sub Date_GotFocus()
    If IsNull(Me.Date) Or Me.Date = 0 Then
        Me.Date = DateExt
    End If
End Sub

Private Sub Form_BeforeUpdate(Cancel As Integer)
    If ctrlData = False Then
        Cancel = True
    Else
        Cancel = False
    End If
    
End Sub

Private Function ctrlData() As Boolean
    On Error GoTo erreur
    Dim flag As Boolean
    flag = True
    
    If Me.Parent!FinExt.Form!Extrait <> 0 Then
        
        If IsNull(Me.cboTiers.Value) Or Me.cboTiers = "" Or Me.cboTiers = 0 Then
            MsgBox "Le tiers est manquant, veuillez le compl�ter"
            Me.cboTiers.SetFocus
            flag = False
        End If
        
        If IsNull(Me.Date) Then
            MsgBox "La date ne peut �tre null"
            flag = False
        Else
            If DateLimite(Me.Date, NbrAnnee) = True Then
                flag = False
            End If
        End If
        
        If Me.cboTiers.Column(1) = TIERS_VIREMENT Then
            If Me.cboCodeVi = "" Or IsNull(Me.cboCodeVi) Then
                MsgBox "Veuillez entrer un type de virement interne"
                Me.cboCodeVi.SetFocus
                flag = False
            End If
        End If
        ctrlData = flag
     Else
        MsgBox ("Veuillez d'abord compl�ter l'extrait parent dans le formulaire � gauche de l'�cran")
        ctrlData = flag
    End If
    
   
    
Fin:
        Exit Function
        
erreur:
        MsgBox Err.Description
        Resume Fin
End Function

Private Sub btnRem_Click()
On Error GoTo Err_btnRem_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "frmRemarques"
    DoCmd.OpenForm stDocName, , , stLinkCriteria

Exit_btnRem_Click:
    Exit Sub

Err_btnRem_Click:
    MsgBox Err.Description
    Resume Exit_btnRem_Click
    
End Sub

Private Sub Form_Load()
    Me.Date = DateExt
End Sub

Private Sub Rem_GotFocus()
    Me.Rem.Requery
End Sub

Private Sub vcs_BeforeUpdate(Cancel As Integer)

On Error GoTo erreur
    If FctVCS(VCS) = False Then
        MsgBox "Le VCS est incorrect"
        Cancel = True
    Else
        Cancel = False
    End If
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
