# Architecture de l'application

## Domaines m&eacute;tier

L'application est organis&eacute;e en 6 domaines fonctionnels :

### 1. Ventes (Facturation clients)
- **Form_frmVentes** : Formulaire principal des ventes
  - **Form_frmPiedsV** : En-t&ecirc;te du document de vente (sous-formulaire)
  - **Form_frmLigneV** : Lignes de d&eacute;tail (sous-formulaire)
  - **Form_frmRem** : Remarques associ&eacute;es
- Tables : `PiedsV`, `LignesV`, `Tva`

### 2. Achats/Ventes comptables
- **Form_AchatsVentes** : Formulaire principal achats/ventes
  - **Form_frmPiece** : En-t&ecirc;te de la pi&egrave;ce comptable
  - **Form_frmPiece2** : Compl&eacute;ment de l'en-t&ecirc;te
  - **Form_frmAVDetail** : D&eacute;tail de la pi&egrave;ce
  - **Form_Lignes Sous-formulaire** : Lignes comptables
- Tables : `Pieds`, `Lignes`, `Cat`

### 3. Tiers (Clients/Fournisseurs)
- **Form_frmTiers** : Gestion des tiers
- **Form_frmCli** : Fiche client d&eacute;taill&eacute;e
- **Form_frmCliListe** : Liste des clients
- **Form_TiersFacture** : Factures par tiers / lettrage
  - **Form_TiersFactDet** : D&eacute;tail des factures tiers
- **Form_frmHistoTiers** / **Form_HistoTiers2** : Historique des tiers
- Tables : `Tiers`, `TypeTiers`

### 4. Abonnements
- **Form_Abonnement** : Configuration des abonnements r&eacute;currents
- **Form_AboTmp** / **Form_AboTmp2** : R&eacute;sultats temporaires du traitement
- **Form_AboListe** : Liste des abonnements
- **Form_AboFiltre** : Filtre des abonnements
- Tables : `Abonnement`, `AboTmp`

### 5. Finances (Paiements)
- **Form_FinPrinc** : Formulaire principal des finances
  - **Form_FinExt** : Extraits (sous-formulaire)
  - **Form_FinDet** : D&eacute;tail des paiements (sous-formulaire)
- **Form_frmFactAuto** / **Form_frmFactAuto1** : Factures automatiques
- **Form_frmParamFactAuto** : Param&eacute;trage des factures auto
- **Form_frmLettrageVcs** : Lettrage VCS
- Tables : `PaiemExt`, `PaiemDet`

### 6. Caisse et Contr&ocirc;le
- **Form_frmLiqBal** : Liquidit&eacute;s et balances
- **Form_FrmLiqBalJour** : Balance journali&egrave;re
- **Form_frmControlCaisseSynth** : Synth&egrave;se contr&ocirc;le de caisse
- **Form_frmControlCaiss** : Contr&ocirc;le de caisse d&eacute;taill&eacute;
- **Form_frmComptage** / **Form_frmComptageFondCaisse** / **Form_frmComptageReserve** : Comptage
- **Form_frmTerminalPaiement** : Terminal de paiement
- **Form_frmControlReserve** : Contr&ocirc;le de la r&eacute;serve

## Rapports

| Rapport | Description |
|---------|-------------|
| `Report_Vente` | Facture de vente |
| `Report_facture 17049` | Mod&egrave;le de facture sp&eacute;cifique |
| `Report_BalTiers` | Balance des tiers |
| `Report_BalCat` | Balance par cat&eacute;gorie comptable |
| `Report_JournalFact` | Journal des factures |
| `Report_JournalPaiem` | Journal des paiements |
| `Report_HistoTiers` | Historique par tiers |
| `Report_TotalTiers` | Totaux par tiers |
| `Report_CtlCaisse` | Contr&ocirc;le de caisse |
| `Report_CtlCaisseSynth` | Synth&egrave;se contr&ocirc;le caisse |
| `Report_Test` | Rapport de test |

## Formulaires utilitaires

| Formulaire | R&ocirc;le |
|------------|------|
| `Form_frmMain` | &Eacute;cran d'accueil principal |
| `Form_MENU` | Menu de navigation |
| `Form_frmDatePicker` | S&eacute;lecteur de date |
| `Form_frmRech` | Recherche g&eacute;n&eacute;rale |
| `Form_frmEtiquettes` | Impression d'&eacute;tiquettes |
| `Form_frmReouverture` | R&eacute;ouverture d'exercice |
| `Form_FrmChoixJou` | Choix du journal comptable |
| `Form_FiltreRapp01..11` | Filtres des rapports |
| `Form_FiltrePer` | Filtre par p&eacute;riode |

## Variables globales partag&eacute;es

Les variables et fonctions partag&eacute;es sont d&eacute;finies dans les modules standards :
- **ModTiers** : Fonctions de validation et manipulation des tiers (`isValidTypeJou`, `TypeTiers`)
- **modDatePicker** : Fonctions de s&eacute;lection de date (`InputDateField`)
- Fonctions globales : `CalculHtva`, `CalculTva`, `CalculTotal`, `NumSuivant`, `DateLimite`, `NbrAnnee`, `IsObjectLoaded`, `FctVCS`, `CatDefaut`, `Lib`, `idCat`

## Tables principales

| Table | Description |
|-------|-------------|
| `PiedsV` | En-t&ecirc;tes des documents de vente |
| `LignesV` | Lignes de d&eacute;tail des ventes |
| `Pieds` | En-t&ecirc;tes des pi&egrave;ces comptables |
| `Lignes` | Lignes des pi&egrave;ces comptables |
| `Tiers` | Clients, fournisseurs, comptes |
| `TypeTiers` | Types de tiers |
| `Art` | Articles |
| `Cat` | Cat&eacute;gories comptables |
| `Tva` | Codes et taux TVA |
| `Jou` | Journaux comptables |
| `PaiemExt` | Extraits de paiement |
| `PaiemDet` | D&eacute;tail des paiements |
| `Abonnement` | D&eacute;finition des abonnements |
| `AboTmp` | Table temporaire pour le traitement des abonnements |
