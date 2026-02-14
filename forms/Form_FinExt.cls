VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_FinExt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_FinExt
' Description : Sous-formulaire de gestion des extraits
'               financiers (dates, suppression, navigation)
' Dépendances : Form_FinPrinc, Form_FinDet, table paiemExt
'=============================================================
Option Compare Database
Option Explicit

' Vérifie la validité de la date d'extrait après modification
Private Sub DateExtrait_AfterUpdate()
    On Error GoTo erreur
    If Not IsDate(Me.DateExtrait) Then
        MsgBox "La date n'est pas correcte"
        Me.DateExtrait.SetFocus
    ElseIf Not IsNull(Me.DateExtrait) Then
        'Form_FinDet.DateExt = Me.DateExtrait
        
    
    End If
    
Fin:
    Exit Sub
erreur:
    MsgBox Err.Number & " " & Err.Description & " "
    Resume Fin
End Sub

' Contrôle la date avant sauvegarde (non nulle et dans la limite autorisée)
Private Sub Form_BeforeUpdate(Cancel As Integer)
    On Error GoTo erreur
    If IsNull(Me.DateExtrait) Then
        MsgBox ("La date ne peut être nulle")
        Cancel = True
    Else
        If DateLimite(Me.DateExtrait, NbrAnnee) = True Then
            Cancel = True
        End If
    End If
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin
End Sub

' Actualise le sous-formulaire détail lors du changement d'enregistrement
Sub Form_Current()
    On Error Resume Next
    Dim ParentDocName As String
    
    ParentDocName = Me.Parent.Name

    If Err <> 0 Then
        GoTo Form_Current_Exit
    Else
        On Error GoTo Form_Current_Err
        Me.Parent![FinDet].Requery
    End If

Form_Current_Exit:
    Exit Sub

Form_Current_Err:
    MsgBox Err.Description
    Resume Form_Current_Exit

End Sub


' Supprime l'extrait courant après confirmation de l'utilisateur
Private Sub BtnSupp_Click()
On Error GoTo Err_BtnSupp_Click

Dim ssql As String
ssql = "delete * from paiemExt where id=" & Me.Id
If MsgBox("Voulez-vous supprimer cet extrait ?", vbYesNo, "Suppression") = vbYes Then
    CurrentDb.Execute ssql, dbFailOnError
    MsgBox "Extrait supprimé !"
    Me.Requery
    DoCmd.GoToRecord , , acLast
End If
Exit_BtnSupp_Click:
    Exit Sub

Err_BtnSupp_Click:
    MsgBox Err.Description
    Resume Exit_BtnSupp_Click
    
End Sub


' Donne le focus au sous-formulaire de détail pour saisie
Private Sub btnSF_Click()
On Error GoTo Err_btnSF_Click
    If Me.Extrait <> 0 Then
        Forms!finprinc!FinDet.SetFocus
        Forms!finprinc!FinDet!Date.SetFocus
        DoCmd.GoToRecord , , acLast
    Else
        MsgBox "Le numéro d'extrait doit être différent de 0 !" & vbCrLf & " cliquer sur Nouvel extrait"
        Me.Parent.btnNouveau.SetFocus
    End If
Exit_btnSF_Click:
    Exit Sub

Err_btnSF_Click:
    MsgBox Err.Description
    Resume Exit_btnSF_Click
    
End Sub

