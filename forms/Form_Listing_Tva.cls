VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Listing_Tva"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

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

Private Sub btnExportXls_Click()

    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel12Xml, "Listing_tva2", "Listing_tva", True
    
End Sub

Private Sub Form_Activate()
    Me.Requery
End Sub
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
