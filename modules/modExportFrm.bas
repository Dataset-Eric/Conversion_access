Attribute VB_Name = "modExportFrm"
'=============================================================
' Module : modExportFrm
' Description : Utilitaires d'export/import du code VBA depuis/vers Access
'   - Export de tous les formulaires en fichiers texte
'   - Export/import via l'editeur VBE (fichiers .cls, .bas)
' Notes : Ces fonctions necessitent l'acces a l'editeur VBE
'         (Outils > Options > Onglet Editeur > "Acceder au projet VBA")
'=============================================================
Option Compare Database
Option Explicit

' Exporte le code source de tous les formulaires en fichiers texte (SaveAsText)
Public Sub ExportCodeOfAllForms()

    Dim obj As AccessObject
    Dim exportPath As String
    Dim f As Integer
    Dim log As String
    
    ' Dossier o� seront enregistr�s les fichiers
    exportPath = "C:\export"
    
    If Dir(exportPath, vbDirectory) = "" Then
        MkDir exportPath
    End If
    
   ' Log pour v�rifier
    f = FreeFile
    log = exportPath & "\export_log.txt"
    Open log For Append As #f
    Print #f, "----- Nouvelle ex�cution : " & Now()
    
    For Each obj In CurrentProject.AllForms
        Print #f, "Export du formulaire : " & obj.Name
        Application.SaveAsText acForm, obj.Name, exportPath & "\" & obj.Name & ".txt"
        Print #f, " -> OK"
    Next obj
    
    Print #f, "Fin de l'export."
    Close #f
    
    MsgBox "Export termin� ! Consulte le fichier " & log

End Sub

' Fonction de test : recherche un formulaire par nom (debug)
Public Sub exp()
    Dim exportPath As String
    Dim FormName As String
    Dim obj As AccessObject
    exportPath = "C:\export"
    FormName = "Cat"
    For Each obj In CurrentProject.AllForms
        If obj.Name = FormName Then
            Debug.Print "hello"
        End If
    Next
End Sub

' Verifie si un composant VBE existe par son nom
Private Function ModuleExists(modName As String) As Boolean
    Dim vbComp As Object
    On Error Resume Next
    Set vbComp = Application.VBE.ActiveVBProject.VBComponents(modName)
    ModuleExists = Not vbComp Is Nothing
End Function

' Exporte les modules de type Document (formulaires/rapports, type=100) en fichiers .cls
Sub ExporterCodeFormulaires()
    On Error GoTo erreur
    Dim vbComp As Object
    Dim chemin As String

    chemin = CurrentProject.Path & "\"

    For Each vbComp In Application.VBE.ActiveVBProject.VBComponents
        If vbComp.Type = 100 Then  ' 100 = vbext_ct_Document (modules de formulaires/�tats)
            If vbComp.CodeModule.CountOfLines > 0 Then
                vbComp.Export chemin & vbComp.Name & ".cls"
                Debug.Print "Export� : " & vbComp.Name
            End If
        End If
    Next vbComp

    MsgBox "Export termin� dans " & chemin
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub
' Importe tous les fichiers .cls d'un repertoire dans le projet VBA
Sub ImporterTousLesCLS()
    On Error GoTo erreur
    Dim chemin As String
    Dim fichier As String

    chemin = "Z:\Documents\Conversion_access\" ' adapter le chemin
    fichier = Dir(chemin & "*.cls")

    Do While fichier <> ""
        Application.VBE.ActiveVBProject.VBComponents.Import chemin & fichier
        Debug.Print "Import� : " & fichier
        fichier = Dir()
    Loop

    MsgBox "Import termin� !"
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


' Exporte tous les composants VBE (modules .bas, classes .cls, formulaires .frm)
' Types : 1=StdModule, 2=ClassModule, 3=MSForm, 11=ActiveXDesigner, 100=Document
Public Sub ExportAllModules()
    On Error GoTo erreur
    Dim vbProj As Object
    Dim vbComp As Object
    Dim sExportPath As String
    Dim sExt As String
    Dim iCount As Integer

    ' R�pertoire d'export = dossier de la base + \modules\
    sExportPath = "Z:\Documents\Conversion_access" & "\modules\"

    ' Cr�er le r�pertoire s'il n'existe pas
    If Dir(sExportPath, vbDirectory) = "" Then
        MkDir sExportPath
    End If

    Set vbProj = Application.VBE.ActiveVBProject

    For Each vbComp In vbProj.VBComponents
        ' D�terminer l'extension selon le type
        Select Case vbComp.Type
            Case 1  ' vbext_ct_StdModule
                sExt = ".bas"
            Case 2  ' vbext_ct_ClassModule
                sExt = ".cls"
            Case 3  ' vbext_ct_MSForm
                sExt = ".frm"
            Case 11 ' vbext_ct_ActiveXDesigner (formulaires/rapports Access)
                sExt = ".cls"
            Case 100 ' Document (formulaires/rapports Access)
                sExt = ".cls"
            Case Else
                sExt = ".cls"
        End Select

        vbComp.Export sExportPath & vbComp.Name & sExt
        iCount = iCount + 1
    Next vbComp

    MsgBox iCount & " modules export�s dans :" & vbCrLf & sExportPath, _
           vbInformation, "Export termin�"

Fin:
    Set vbComp = Nothing
    Set vbProj = Nothing
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

