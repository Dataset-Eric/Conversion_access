VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Report_CtlCaisseSynth"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Rapport : CtlCaisseSynth
' Description : Rapport synthetique du controle de caisse
' Dependances : OpenArgs pour le type de controle
'=============================================================
Option Compare Database
Option Explicit

' Chargement du rapport (code desactive)
Private Sub Report_Load()
   'Me.typeCtrl.ControlSource = "=" & CInt(Me.OpenArgs)
   
End Sub

' Configuration de la source du type de controle a l'ouverture du rapport
Private Sub Report_Open(Cancel As Integer)
    On Error GoTo erreur
    If IsNull(Me.OpenArgs) Then
        Cancel = True
        Exit Sub
    End If
    Dim s As String
    s = "=" & Me.OpenArgs
    Me.typeCtrl.ControlSource = s
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
