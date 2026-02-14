VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Importation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub btnImport_Click()
    On Error GoTo erreur
    CurrentDb.Execute "delete * from articlesXls", dbFailOnError
    DoCmd.TransferSpreadsheet acImport, acSpreadsheetTypeExcel12Xml, "ArticlesXls", Me.txtFile, True
    MsgBox "Veuillez v�rifier les donn�es avant de les importer puis cliquer sur Mise � jour"
    DoCmd.OpenTable "articlesXls", acViewNormal, acEdit
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    GoTo Fin

End Sub

Private Sub btnMaj_Click()
    Call MajArt
End Sub


Private Sub btnOuvrir_click()
    Dim fd As Office.FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)

    fd.Title = "Importation aricles"
    fd.Filters.Add "Excel", "*.xls", 1
    fd.Show
    Me.txtFile = fd.SelectedItems(1)
    Set fd = Nothing
End Sub
Private Sub MajArt()
    On Error GoTo erreur
    Dim ArtXls As ADODB.Recordset
    Dim art As ADODB.Recordset
    Dim ssql As String
    
    Set ArtXls = New ADODB.Recordset
    Set art = New ADODB.Recordset
    ssql = "SELECT PLU, Description, Price1 FROM ArticlesXls WHERE ArticlesXls.Description Is Not Null;"
    ArtXls.Open ssql, CurrentProject.Connection, adOpenStatic, adLockReadOnly
    ssql = "Select cle1, designation, pu, tauxTva, tva, tvac from art"
    art.Open ssql, CurrentProject.Connection, adOpenDynamic, adLockOptimistic
    
    Do While Not ArtXls.EOF
        'Rechercher le plu du xls dans la table art pour savoir si il existe d�j�
        art.Filter = "Cle1=" & ArtXls!plu
        If art.EOF Then
            art.AddNew
            art!Cle1 = Left(ArtXls!plu, 100)
        End If
        'Existe alors mise � jour
        art!Designation = ArtXls!Description
        art!Tvac = ArtXls![price1]
        'If ArtXls!Tva = 0 Then
        '   art!TauxTva = 0
        'ElseIf ArtXls!Tva = 1 Then
        '    art!TauxTva = 6
        'ElseIf ArtXls!Tva = 2 Then
        '    art!TauxTva = 21
        'Else
            art!TauxTva = 6
        'End If
        
        art!Pu = art!Tvac / (1 + art!TauxTva / 100)
        
        If art!TauxTva <> 0 Then
            art!Tva = art!Pu * (art!TauxTva / 100)
        End If
        
        art.Update
        ArtXls.MoveNext
    Loop
    
    MsgBox "Mise � jour des articles termin�e!"
    DoCmd.OpenForm "frmArtListe", acFormDS
    ArtXls.Close
    art.Close
    Set ArtXls = Nothing
    Set art = Nothing
    
Fin:
    Exit Sub
    
erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Next
    
End Sub
