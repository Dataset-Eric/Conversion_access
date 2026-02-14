VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Report_facture 17049"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Rapport : facture 17049
' Description : Rapport d'impression de facture avec gestion de visibilite des champs
' Dependances : Formulaire frmPiedsV, frmVentes
'=============================================================
Option Compare Database
Option Explicit

' Gestion de la visibilite des champs selon la presence d'un article
Private Sub Dôtail_Print(Cancel As Integer, PrintCount As Integer)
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

' Verification de l'impression et mise a jour du statut imprime
Private Sub Report_Close()
    Dim rep As Long
    Dim ssql As String
    If Me.Imprimé = False Then
        rep = MsgBox("As-tu imprimé ce document ? ", vbYesNo, "Impression ?")
        If rep = vbYes Then
            ssql = "update piedsV set imprimé=true where id=" & Form_frmPiedsV.Id
            CurrentDb.Execute ssql, dbFailOnError
        End If
    End If
    'MsgBox "report_close"
End Sub


' Application du filtre sur l'identifiant de la piece a l'ouverture
Private Sub Report_Open(Cancel As Integer)
    'MsgBox "Report_Open"
    Me.Filter = "id=" & Forms!frmventes.Form!frmPiedsV!Id
    Me.FilterOn = True
End Sub

Private Sub Report_Page()
      'MsgBox "report_page"
End Sub

' Gestion de la visibilite des elements de fin de page selon la pagination
Private Sub Cacher()
    Dim obj As Object
    'MsgBox Page & " " & Pages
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
End Sub

' Masquage du champ Imprime dans l'en-tete de page
Private Sub ZoneEntôtePage_Print(Cancel As Integer, PrintCount As Integer)
    Me.Imprimé.visible = False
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
