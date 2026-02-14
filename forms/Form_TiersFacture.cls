VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Form_TiersFacture"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'=============================================================
' Formulaire : Form_TiersFacture
' Description : Consultation et lettrage des factures par tiers
'               Filtrage par montant, par statut pay�/non pay�
' D�pendances : TiersFactDet, FinDet, table Pieds
'=============================================================
Option Compare Database
Option Explicit

' Bascule l'activation du filtre
Private Sub BascFiltre_Click()
    Me.FilterOn = Not BascFiltre.Value
End Sub

' Recherche et positionne sur le tiers selectionne dans la liste
Private Sub cboTiersRech_AfterUpdate()
    On Error GoTo erreur
    ' Rechercher l'enregistrement correspondant au contr�le.
    Dim rs As Object

    Set rs = Me.Recordset.Clone
    rs.FindFirst "[id] = " & str(Nz(Me![cboTiersRech], 0))
    If Not rs.NoMatch Then Me.Bookmark = rs.Bookmark
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


' Active ou desactive le filtre par nom
Private Sub chkNom_AfterUpdate()
    On Error GoTo erreur
    If chkNom.Value = True Then
        Me.FilterOn = True
    Else
        Me.FilterOn = False
    End If
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub

' Filtre les factures par montant exact
Private Sub btnFiltreM_Click()
   
    If Me.btnFiltreM.Value = True Then
        
        TiersFact.Form.Filter = "Total=" & Me.Montant
        TiersFact.Form.FilterOn = True
    Else
        TiersFact.Form.Filter = ""
        TiersFact.Form.FilterOn = False
        Me.FilterOn = True
    End If
End Sub

' Filtre les factures par fourchette de montants
Private Sub btnFiltreM2_Click()
    If Me.btnFiltreM2.Value = True Then
        TiersFact.Form.Filter = "Total>=" & Me.Montant1 & " and Total<=" & Me.Montant2
        TiersFact.Form.FilterOn = True
    Else
        TiersFact.Form.Filter = ""
        TiersFact.Form.FilterOn = False
        Me.FilterOn = True
    End If
End Sub

' Applique le filtre paye/non paye lors du changement de la case a cocher
Private Sub chkPaye_AfterUpdate()
    Call FiltreNonPaye
End Sub
' Filtre le sous-formulaire pour afficher uniquement les factures non payees
Private Sub FiltreNonPaye()
    On Error GoTo erreur
    Dim fact As Object
    Set fact = TiersFact
    
    If chkPaye.Value = True Then
        fact.Form.Filter = "Pay�=0"
        fact.Form.FilterOn = True
    Else
        fact.Form.FilterOn = False
        Me.FilterOn = True
    End If
Fin:
    Exit Sub
erreur:
    MsgBox Err.Description
    Resume Fin
End Sub


' Initialise les filtres au chargement du formulaire
Private Sub Form_Load()
    Dim rs As DAO.Recordset
    Me.chkPaye = True
    Me.btnFiltreM.Value = True
    Call FiltreNonPaye
    Call btnFiltreM_Click
End Sub
' Sauvegarde et ferme le formulaire
Private Sub btnFermer_Click()
On Error GoTo Err_btnFermer_Click


    If Me.Dirty Then Me.Dirty = False
    DoCmd.Close

Exit_btnFermer_Click:
    Exit Sub

Err_btnFermer_Click:
    MsgBox Err.Description
    Resume Exit_btnFermer_Click
    
End Sub
