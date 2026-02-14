VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_Importation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Importation
' Description : Importation d'articles depuis un fichier Excel
'               avec mise a jour de la table Art
' Dependances : Table ArticlesXls, Art, Formulaire frmArtListe
'=============================================================
Option Compare Database
Option Explicit

' Importe les articles depuis le fichier Excel selectionne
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

' Lance la mise a jour des articles
Private Sub btnMaj_Click()
    Call MajArt
End Sub


' Ouvre la boite de dialogue pour selectionner le fichier Excel
Private Sub btnOuvrir_click()
    On Error GoTo erreur
    Dim fd As Office.FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)

    fd.Title = "Importation aricles"
    fd.Filters.Add "Excel", "*.xls", 1
    If fd.Show = -1 Then
        Me.txtFile = fd.SelectedItems(1)
    End If
Fin:
    Set fd = Nothing
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
' Met a jour la table Art avec les donnees importees depuis ArticlesXls
Private Sub MajArt()
    On Error GoTo erreur
    Dim ArtXls As DAO.Recordset
    Dim art As DAO.Recordset
    Dim ssql As String

    ssql = "SELECT PLU, Description, Price1 FROM ArticlesXls WHERE ArticlesXls.Description Is Not Null;"
    Set ArtXls = CurrentDb.OpenRecordset(ssql, dbOpenSnapshot)
    ssql = "Select cle1, designation, pu, tauxTva, tva, tvac from art"
    Set art = CurrentDb.OpenRecordset(ssql, dbOpenDynaset)

    Do While Not ArtXls.EOF
        'Rechercher le plu du xls dans la table art pour savoir si il existe d�j�
        art.FindFirst "Cle1=" & ArtXls!plu
        If art.NoMatch Then
            art.AddNew
            art!Cle1 = Left(ArtXls!plu, 100)
        Else
            art.Edit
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

Fin:
    If Not ArtXls Is Nothing Then ArtXls.Close
    If Not art Is Nothing Then art.Close
    Set ArtXls = Nothing
    Set art = Nothing
    Exit Sub

erreur:
    MsgBox Err.Number & " " & Err.Description
    Resume Fin

End Sub
