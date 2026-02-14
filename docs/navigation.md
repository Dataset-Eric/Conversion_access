# Flux de navigation

## Arbre de navigation depuis le menu principal

```
Form_frmMain (Accueil)
│
├── Form_MENU (Menu principal)
│
├─── VENTES ──────────────────────────────────────────
│    └── Form_frmVentes
│        ├── Form_frmPiedsV (en-t&ecirc;te vente)
│        │   └── Form_frmCli (fiche client, via btnCli)
│        ├── Form_frmLigneV (lignes de d&eacute;tail)
│        │   └── Form_frmArtListe (recherche article)
│        │       └── Form_frmArt (fiche article)
│        └── Form_frmRem (remarques)
│
├─── ACHATS / VENTES COMPTABLES ──────────────────────
│    └── Form_AchatsVentes
│        ├── Form_frmPiece (en-t&ecirc;te pi&egrave;ce)
│        │   └── Form_TypeTiers (gestion types tiers)
│        ├── Form_frmPiece2 (compl&eacute;ment en-t&ecirc;te)
│        ├── Form_frmAVDetail (d&eacute;tail)
│        └── Form_Lignes Sous-formulaire (lignes)
│            └── Form_frmCat (cat&eacute;gories comptables)
│
├─── TIERS ───────────────────────────────────────────
│    ├── Form_frmTiers (liste/gestion tiers)
│    ├── Form_frmCli (fiche client)
│    ├── Form_frmCliListe (liste clients)
│    ├── Form_TiersFacture (factures par tiers)
│    │   └── Form_TiersFactDet (d&eacute;tail)
│    ├── Form_frmHistoTiers (historique)
│    └── Form_HistoTiers2 (historique d&eacute;taill&eacute;)
│
├─── FINANCES ────────────────────────────────────────
│    └── Form_FinPrinc
│        ├── Form_FinExt (extraits)
│        ├── Form_FinDet (d&eacute;tail paiements)
│        │   ├── Form_TiersFacture (lettrage)
│        │   ├── Form_frmFactAuto1 (facture auto)
│        │   └── Form_frmRemarques (remarques)
│        └── Form_frmLettrageVcs (lettrage VCS)
│
├─── CAISSE ──────────────────────────────────────────
│    └── Form_frmLiqBal (liquidit&eacute;s et balances)
│        ├── Form_FrmLiqBalJour (balance journali&egrave;re)
│        ├── Form_frmControlCaisseSynth (synth&egrave;se)
│        ├── Form_frmControlCaiss (contr&ocirc;le d&eacute;taill&eacute;)
│        ├── Form_frmComptage (comptage)
│        ├── Form_frmComptageFondCaisse (fond de caisse)
│        ├── Form_frmComptageReserve (r&eacute;serve)
│        ├── Form_frmTerminalPaiement (terminal)
│        └── Form_frmControlReserve (contr&ocirc;le r&eacute;serve)
│
├─── ABONNEMENTS ─────────────────────────────────────
│    ├── Form_Abonnement (configuration)
│    ├── Form_AboTmp / Form_AboTmp2 (traitement)
│    ├── Form_AboListe (liste)
│    └── Form_AboFiltre (filtre)
│
├─── RAPPORTS ────────────────────────────────────────
│    ├── Form_FiltreRapp01..11 (filtres de rapport)
│    ├── Form_FiltrePer (filtre p&eacute;riode)
│    ├── Form_frmfiltresoldeMens (filtre solde mensuel)
│    └── Report_* (rapports imprimables)
│
├─── CONSULTATIONS ───────────────────────────────────
│    ├── Form_ConsCategorie (par cat&eacute;gorie)
│    ├── Form_frmConsGroupe / Form_frmConsGroupePrinc (par groupe)
│    ├── Form_CompteMois / Form_CompteMois2 (par mois)
│    ├── Form_frmTotalParCompte (total par compte)
│    ├── Form_frmBalAgee / Form_frmBalAgeeTot (balance &acirc;g&eacute;e)
│    └── Form_frmBalanceCredit (balance cr&eacute;dit)
│
├─── GRAPHIQUES ──────────────────────────────────────
│    ├── Form_CompteMoisGraph / Form_CompteMoisGraph1
│    ├── Form_frmGraphTiers / Form_frmGraphGroupeTiers
│    ├── Form_GraphGroupeTiers / Form_frmGraphGroupeTiers2
│    └── Form_Graph_pourc
│
└─── UTILITAIRES ─────────────────────────────────────
     ├── Form_frmDatePicker (s&eacute;lecteur de date)
     ├── Form_frmRech (recherche)
     ├── Form_frmEtiquettes (&eacute;tiquettes)
     ├── Form_frmReouverture (r&eacute;ouverture d'exercice)
     ├── Form_Importation (import de donn&eacute;es)
     ├── Form_FrmChoixJou (choix du journal)
     ├── Form_ListPieds (liste des pi&egrave;ces)
     └── Form_Listing_Tva (listing TVA)
```

## Relations entre formulaires

### Formulaires parents &rarr; sous-formulaires

| Parent | Sous-formulaire | Lien |
|--------|----------------|------|
| frmVentes | frmPiedsV | En-t&ecirc;te de vente |
| frmVentes | frmLigneV | Lignes de d&eacute;tail |
| frmVentes | frmRem | Remarques |
| AchatsVentes | frmPiece | En-t&ecirc;te pi&egrave;ce |
| AchatsVentes | frmPiece2 | Compl&eacute;ment en-t&ecirc;te |
| AchatsVentes | frmAVDetail | D&eacute;tail |
| AchatsVentes | Lignes Sous-formulaire | Lignes |
| FinPrinc | FinExt | Extraits |
| FinPrinc | FinDet | D&eacute;tail paiements |
| TiersFacture | TiersFactDet | D&eacute;tail factures |
| frmLiqBal | FrmLiqBalJour | Balance jour |
| frmLiqBal | frmControlCaisseSynth | Synth&egrave;se |

### Formulaires ouverts par DoCmd.OpenForm

| Depuis | Ouvre | Contexte |
|--------|-------|----------|
| frmPiedsV.btnCli | frmCli | Fiche client s&eacute;lectionn&eacute; |
| frmLigneV.RechArt | frmArtListe | Recherche article |
| frmLigneV.btnArt | frmArt | Fiche article |
| FinDet.btnFactAuto | frmFactAuto1 | Cr&eacute;ation facture auto |
| FinDet.btnLettrage | TiersFacture | Lettrage tiers |
| FinDet.btnTypeTiers | TypeTiers | Gestion types |
| Abonnement.btnTrait | AboTmp | R&eacute;sultat traitement |
