VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Listing_Tva"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Listing_Tva
' Description : Listing TVA avec export Excel et apercu rapport
' Dependances : Formulaire Date, Rapport Listing_tva2, Excel
'=============================================================
Option Compare Database
Option Explicit

' Ouvre le formulaire de selection de date
Private Sub btndate_Click()
On Error GoTo Err_btndate_Click

    Dim stDocName As String
    Dim stLinkCriteria As String

    stDocName = "Date"
    DoCmd.OpenForm stDocName, , , stLinkCriteria
    

Exit_btndate_Click:
    Exit Sub

Err_btndate_Click:
    MsgBox Err.Description
    Resume Exit_btndate_Click
    
End Sub
' Actualise les donnees du formulaire
Private Sub btnactu_Click()
On Error GoTo Err_btnactu_Click
    Me.Requery
    DoCmd.RunCommand acCmdRefresh

Exit_btnactu_Click:
    Exit Sub

Err_btnactu_Click:
    MsgBox Err.Description
    Resume Exit_btnactu_Click
    
End Sub

' Exporte le listing TVA vers un fichier Excel
Private Sub btnExportXls_Click()

    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel12Xml, "Listing_tva2", "Listing_tva", True
    
End Sub

' Rafraichit les donnees a l'activation du formulaire
Private Sub Form_Activate()
    Me.Requery
End Sub
' Ouvre une instance d'Excel
Private Sub Commande34_Click()
On Error GoTo Err_Commande34_Click

    Dim oApp As Object

    Set oApp = CreateObject("Excel.Application")
    oApp.visible = True
    'Only XL 97 supports UserControl Property
    On Error Resume Next
    oApp.UserControl = True

Exit_Commande34_Click:
    Exit Sub

Err_Commande34_Click:
    MsgBox Err.Description
    Resume Exit_Commande34_Click
    
End Sub
' Ouvre le rapport Listing_tva2 en apercu
Private Sub btnetat_Click()
On Error GoTo Err_btnetat_Click

    Dim stDocName As String

    stDocName = "Listing_tva2"
    DoCmd.OpenReport stDocName, acPreview

Exit_btnetat_Click:
    Exit Sub

Err_btnetat_Click:
    MsgBox Err.Description
    Resume Exit_btnetat_Click
    
End Sub
