VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Report_facture 17049"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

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

Private Sub Report_Close()
    Dim rep As Long
    Dim ssql As String
    If Me.Imprim� = False Then
        rep = MsgBox("As-tu imprim� ce document ? ", vbYesNo, "Impression ?")
        If rep = vbYes Then
            ssql = "update piedsV set imprim�=true where id=" & Form_frmPiedsV.Id
            CurrentDb.Execute ssql, dbFailOnError
        End If
    End If
    'MsgBox "report_close"
End Sub


Private Sub Report_Open(Cancel As Integer)
    'MsgBox "Report_Open"
    Me.Filter = "id=" & Forms!frmventes.Form!frmPiedsV!Id
    Me.FilterOn = True
End Sub

Private Sub Report_Page()
      'MsgBox "report_page"
End Sub

Private Sub Cacher()
    Dim obj As Object
    'MsgBox Page & " " & Pages
    If Page < Pages Then
        For Each obj In Report_Vente
            If obj.Tag = "FINPAGE" Then
                obj.visible = False
            Else
                obj.visible = True
            End If
        Next
    Else
        For Each obj In Report_Vente
            If obj.Tag = "FINPAGE" Then
                obj.visible = True
            End If
        Next
    End If
End Sub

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

Private Sub ZonePiedPage_Print(Cancel As Integer, PrintCount As Integer)
    'MsgBox "Impression"
    Call Cacher
End Sub
