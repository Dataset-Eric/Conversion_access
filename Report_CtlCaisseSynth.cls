VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Report_CtlCaisseSynth"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub Report_Load()
   'Me.typeCtrl.ControlSource = "=" & CInt(Me.OpenArgs)
   
End Sub

Private Sub Report_Open(Cancel As Integer)
    Dim s As String
    s = "=" & Me.OpenArgs
    Me.typeCtrl.ControlSource = s
End Sub
