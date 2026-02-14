VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Report_CtlCaisse"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Rapport : CtlCaisse
' Description : Rapport de controle de caisse avec affichage conditionnel des montants
' Dependances : OpenArgs pour determiner le type de controle
'=============================================================
Option Compare Database
Option Explicit

' Configuration de la visibilite des colonnes selon le type de controle (OpenArgs)
Private Sub Report_Load()
    On Error GoTo erreur
    If CInt(Nz(Me.OpenArgs, 0)) = 1 Then
        Me.Montant1.visible = True
        Me.AccessTotalsMONTANT1.visible = True
        Me.AccessTotalsMONTANT11.visible = True
        Me.Montant2.visible = False
        Me.AccessTotalsMONTANT2.visible = False
        Me.AccessTotalsMONTANT21.visible = False
        Me.Filter = ""
        Me.FilterOn = False
    Else
        Me.Montant1.visible = False
        Me.AccessTotalsMONTANT1.visible = False
        Me.AccessTotalsMONTANT11.visible = False
        Me.Montant2.visible = True
        Me.AccessTotalsMONTANT2.visible = True
        Me.AccessTotalsMONTANT21.visible = True
        Me.Filter = "montant2<>0"
        Me.FilterOn = True
    End If
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
