Attribute VB_Name = "ModConst"
'=============================================================
' Module : ModConst
' Description : Constantes metier centralisees pour l'application
'   Regroupe les codes d'operation, journaux, tiers speciaux,
'   formats de date et autres valeurs de reference
'=============================================================
Option Compare Database
Option Explicit

' --- Codes d'operation balance liquide ---
Public Const CODEOP_BAL_OFFICIEL As String = "REC_BAL"       ' Balance officielle (declares uniquement)
Public Const CODEOP_BAL_COMPLET As String = "REC_BAL_ND"     ' Balance complete (inclut non-declares)
Public Const CODEOP_BANCONTACT As String = "BANC"             ' Terminal Bancontact
Public Const CODEOP_VISA As String = "VISA"                   ' Terminal VISA

' --- Codes journaux ---
Public Const JOU_CAISSE As String = "caiss"                   ' Journal de caisse
Public Const JOU_FOND_CAISSE As String = "FC"                 ' Fond de caisse (reserve)

' --- Codes types de paiement ---
Public Const TYPEPAIEM_CHEQUE_REPAS As String = "chRep"       ' Cheque-repas (exclu du comptage caisse)

' --- Tiers speciaux ---
Public Const TIERS_COMPTOIR As String = "COMPTOIR"            ' Vente au comptoir (sans client)
Public Const TIERS_VIREMENT As String = "VI"                  ' Virement bancaire
Public Const TIERS_ECART_POS As String = "+ECART"             ' Ecart de caisse positif
Public Const TIERS_ECART_NEG As String = "-ECART"             ' Ecart de caisse negatif

' --- Format de date pour les requetes SQL Access ---
Public Const FORMAT_DATE_SQL As String = "MM/dd/yyyy"         ' Format US pour les dates SQL (#mm/dd/yyyy#)

' --- Validation VCS (Virement Communication Structuree belge) ---
Public Const VCS_LONGUEUR As Integer = 12                     ' Longueur du code VCS
Public Const VCS_MODULO As Integer = 97                       ' Diviseur modulo pour la validation
Public Const VCS_DIGITS_CONTROLE As Integer = 2               ' Nombre de chiffres de controle
Public Const VCS_DIGITS_BASE As Integer = 10                  ' Nombre de chiffres de base

' --- Precision decimale ---
Public Const PRECISION_MONTANT As Integer = 2                 ' Arrondi a 2 decimales pour les montants

' --- Limite de date ---
Public Const ANNEE_PREMIERE_FACTURE As Integer = 2011         ' Annee de la premiere facture (borne inferieure)
