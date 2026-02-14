VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmPiece2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_frmPiece2
' Description : Sous-formulaire de pièce comptable - gestion des
'               échéances, années et validation des VCS
' Dépendances : Form_frmPiece, Form_frmAVDetail, FctVCS
'=============================================================
Option Compare Database
Option Explicit

Private Sub Echeance_GotFocus()
    If IsNull(Me.Echeance) Then
        Me.Echeance = Me.Parent.Form!frmPiece!Date
    End If
End Sub

Private Sub Form_BeforeInsert(Cancel As Integer)
    If IsNull(Me.Echeance) Then
        MsgBox "La date d'échéance ne peut être nulle !"
        Me.Echeance.SetFocus
        Cancel = True
    End If
End Sub

Private Sub Form_BeforeUpdate(Cancel As Integer)
    If IsNull(Me.Echeance) Then
        MsgBox "La date d'échéance ne peut être nulle !"
        Me.Echeance.SetFocus
        Cancel = True
    Else
        If DateLimite(Me.Echeance, NbrAnnee) Then
            Cancel = True
        End If
    End If
    If IsNull(Me.Annee) Then
        MsgBox "Veuillez indiquer l'année"
        Me.Annee.SetFocus
        Cancel = True
    End If

End Sub

Private Sub Form_GotFocus()
    On Error GoTo erreur
    Me.Echeance.SetFocus
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


Private Sub Rem_LostFocus()
On Error GoTo erreur
    Me.Parent.Form!frmAVDetail.SetFocus
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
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
