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
' Description : Sous-formulaire de pi�ce comptable - gestion des
'               �ch�ances, ann�es et validation des VCS
' D�pendances : Form_frmPiece, Form_frmAVDetail, FctVCS
'=============================================================
Option Compare Database
Option Explicit

' Initialiser la date d'echeance avec la date de la piece parente
Private Sub Echeance_GotFocus()
    If IsNull(Me.Echeance) Then
        Me.Echeance = Me.Parent.Form!frmPiece!Date
    End If
End Sub

' Empecher l'ajout si la date d'echeance est nulle
Private Sub Form_BeforeInsert(Cancel As Integer)
    If IsNull(Me.Echeance) Then
        MsgBox "La date d'�ch�ance ne peut �tre nulle !"
        Me.Echeance.SetFocus
        Cancel = True
    End If
End Sub

' Valider l'echeance et l'annee avant la mise a jour
Private Sub Form_BeforeUpdate(Cancel As Integer)
    If IsNull(Me.Echeance) Then
        MsgBox "La date d'�ch�ance ne peut �tre nulle !"
        Me.Echeance.SetFocus
        Cancel = True
    Else
        If DateLimite(Me.Echeance, NbrAnnee) Then
            Cancel = True
        End If
    End If
    If IsNull(Me.Annee) Then
        MsgBox "Veuillez indiquer l'ann�e"
        Me.Annee.SetFocus
        Cancel = True
    End If

End Sub

' Positionner le focus sur le champ echeance
Private Sub Form_GotFocus()
    On Error GoTo erreur
    Me.Echeance.SetFocus
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


' Deplacer le focus vers le sous-formulaire de detail
Private Sub Rem_LostFocus()
On Error GoTo erreur
    Me.Parent.Form!frmAVDetail.SetFocus
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Valider le numero VCS avant la mise a jour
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
