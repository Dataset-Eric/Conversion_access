VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmEtiquettes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmEtiquettes
' Description : Generation et impression d'etiquettes pour les tiers
' Dependances : Tables Etiquettes, Etiquettes2, Rapport etiquettes
'=============================================================
Option Compare Database
Option Explicit

' Genere les etiquettes et ouvre le rapport en apercu
Private Sub BtnEtiquette_Click()
On Error GoTo Err_BtnEtiquette_Click

    Dim stDocName As String
        
    Call Copie
    stDocName = "�tiquettes"
    DoCmd.OpenReport stDocName, acPreview
    

Exit_BtnEtiquette_Click:
    Exit Sub

Err_BtnEtiquette_Click:
    MsgBox Err.Description
    Resume Exit_BtnEtiquette_Click
    
End Sub

' Copie les donnees de l'etiquette selectionnee dans la table temporaire
Private Sub Copie()
    On Error GoTo erreur
    Dim I As Long
    Dim ssql As String
    'Ajout d'un enregistrement de etiquettes vers etiquettes2
    ssql = "INSERT INTO Etiquettes2 ( Nom1, Prenom, Adresse, Cp, Ville, Cpte )"
    ssql = ssql & "SELECT Etiquettes.Nom1, Etiquettes.Prenom, Etiquettes.Adresse, Etiquettes.Cp, Etiquettes.Ville, Etiquettes.Cpte "
    ssql = ssql & "FROM Etiquettes where id=" & Me.Id
    'Suppression des enregistrements de �tiquettes2
    CurrentDb.Execute "Delete * from etiquettes2", dbFailOnError
    'Ajout du nombre d'�tiquettes du formulaire
    For I = 0 To Me.nbr - 1
        CurrentDb.Execute ssql, dbFailOnError
    Next I
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Gestion des marges (non implemente)
Private Sub marges()
    
End Sub
