VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_frmHistoCli"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : frmHistoCli
' Description : Historique des documents d'un client avec
'               navigation vers le document au double-clic
' Dependances : Module RechDoc
'=============================================================
Option Compare Database
Option Explicit

' Double-clic sur la cle : ouvre le document correspondant
Private Sub Cle1_DblClick(Cancel As Integer)
    Call RechDoc(Me.Jou, Me.Doc)
End Sub

' Double-clic sur la date : ouvre le document correspondant
Private Sub Date_DblClick(Cancel As Integer)
    Call RechDoc(Me.Jou, Me.Doc)
End Sub

' Double-clic sur la date d'echeance : ouvre le document correspondant
Private Sub DateEch_DblClick(Cancel As Integer)
    Call RechDoc(Me.Jou, Me.Doc)
End Sub

' Double-clic sur le numero de document : ouvre le document correspondant
Private Sub Doc_DblClick(Cancel As Integer)
    Call RechDoc(Me.Jou, Me.Doc)
End Sub

' Double-clic sur l'identifiant : ouvre le document correspondant
Private Sub Id_DblClick(Cancel As Integer)
     Call RechDoc(Me.Jou, Me.Doc)
End Sub

' Double-clic sur le journal : ouvre le document correspondant
Private Sub Jou_DblClick(Cancel As Integer)
    Call RechDoc(Me.Jou, Me.Doc)
End Sub

' Double-clic sur la reference : ouvre le document correspondant
Private Sub Ref_DblClick(Cancel As Integer)
   Call RechDoc(Me.Jou, Me.Doc)
End Sub
