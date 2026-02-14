VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Report_Vente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Rapport : Vente
' Description : Rapport d'impression de facture de vente avec gestion de visibilite des champs
' Dependances : Formulaires frmPiedsV, frmVentes
'=============================================================
Option Compare Database
Option Explicit

' Masque les colonnes de detail si aucun article sur la ligne
Private Sub D�tail_Print(Cancel As Integer, PrintCount As Integer)
    If IsNull(Me.art) Then
        DateLiv.visible = False
        Q.visible = False
        Pu.visible = False
        Remise.visible = False
        TotalHtva.visible = False
        TauxTva.visible = False
        Total.visible = False
    Else
        DateLiv.visible = True
        Q.visible = True
        Pu.visible = True
        Remise.visible = True
        TotalHtva.visible = True
        TauxTva.visible = True
        Total.visible = True
    End If
End Sub

Private Sub Report_Activate()
    'MsgBox "report_activate"
End Sub

' Verification de l'impression et mise a jour du statut imprime dans piedsV
Private Sub Report_Close()
    On Error GoTo erreur
    Dim rep As Long
    Dim ssql As String
    If Nz(Me.Imprim�, False) = False Then
        rep = MsgBox("As-tu imprim� ce document ? ", vbYesNo, "Impression ?")
        If rep = vbYes Then
            ssql = "update piedsV set imprim�=true where id=" & Form_frmPiedsV.Id
            CurrentDb.Execute ssql, dbFailOnError
        End If
    End If
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


' Application du filtre sur l'identifiant de la piece a l'ouverture
Private Sub Report_Open(Cancel As Integer)
    On Error GoTo erreur
    Me.Filter = "id=" & Forms!frmventes.Form!frmPiedsV!Id
    Me.FilterOn = True
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Cancel = True
    Resume Fin
End Sub

Private Sub Report_Page()
      'MsgBox "report_page"
End Sub

' Gestion de la visibilite des elements de fin de page selon la pagination
' Les controles avec Tag="FINPAGE" ne sont visibles que sur la derniere page
Private Sub Cacher()
    On Error GoTo erreur
    Dim obj As Object
    If Page < Pages Then
        For Each obj In Me
            If obj.Tag = "FINPAGE" Then
                obj.visible = False
            Else
                obj.visible = True
            End If
        Next
    Else
        For Each obj In Me
            If obj.Tag = "FINPAGE" Then
                obj.visible = True
            End If
        Next
    End If
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Masquage du champ Imprime dans l'en-tete de page
Private Sub ZoneEnt�tePage_Print(Cancel As Integer, PrintCount As Integer)
    Me.Imprim�.visible = False
    'If IsNull(Me.Fax) Then
    '    Me.Fax.Visible = False
    'Else
    '    Me.Fax.Visible = True
    'End If
End Sub

Private Sub ZonePiedPage_Format(Cancel As Integer, FormatCount As Integer)
    'MsgBox "formatage pieds formulaire"
    
End Sub

' Appel de la procedure Cacher lors de l'impression du pied de page
Private Sub ZonePiedPage_Print(Cancel As Integer, PrintCount As Integer)
    'MsgBox "Impression"
    Call Cacher
End Sub
