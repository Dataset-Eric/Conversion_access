# Application de Gestion Commerciale et Comptable

## Description

Application de gestion commerciale et comptable d&eacute;velopp&eacute;e sous Microsoft Access. Elle couvre la facturation, la gestion des tiers (clients/fournisseurs), les abonnements, les paiements, la gestion de caisse, et la g&eacute;n&eacute;ration de rapports comptables.

Initialement d&eacute;velopp&eacute;e sous Access 2007, l'application a &eacute;t&eacute; convertie pour fonctionner sous **Access 365** (conversion ADODB &rarr; DAO).

## Pr&eacute;requis

- **Microsoft Access 365** (ou version compatible)
- Biblioth&egrave;que **DAO** (Microsoft Office xx.0 Access Database Engine Object Library)
- Pas de d&eacute;pendance ADODB (enti&egrave;rement converti en DAO)

## Structure des fichiers

```
/
├── Form_*.cls           # Modules VBA des formulaires (~80 fichiers)
├── Report_*.cls         # Modules VBA des rapports (~11 fichiers)
├── docs/                # Documentation du projet
│   ├── README.md        # Ce fichier
│   ├── architecture.md  # Architecture de l'application
│   ├── navigation.md    # Flux de navigation entre formulaires
│   ├── modules-externes.md  # Modules partag&eacute;s et fonctions globales
│   └── conversion-notes.md  # Notes de conversion Access 2007 → 365
```

## Conventions de code

- **Option Explicit** dans tous les modules
- **DAO** exclusivement (pas d'ADODB)
- Tout recordset dynaset requiert `.Edit` avant modification et `.Update` apr&egrave;s
- Tous les recordsets sont ferm&eacute;s (`rst.Close` + `Set rst = Nothing`)
- Commentaires en fran&ccedil;ais
- Gestion d'erreurs syst&eacute;matique (`On Error GoTo erreur`)

## Domaines m&eacute;tier

| Domaine | Description |
|---------|-------------|
| **Ventes** | Facturation clients, lignes de d&eacute;tail, TVA |
| **Achats** | Pi&egrave;ces comptables fournisseurs |
| **Tiers** | Gestion clients/fournisseurs/comptes |
| **Abonnements** | Paiements r&eacute;currents (quotidien, hebdo, mensuel, annuel) |
| **Finances** | Paiements, extraits, lettrage |
| **Caisse** | Contr&ocirc;le de caisse, comptage, r&eacute;serve |
| **Rapports** | Balances, journaux, historiques, factures |
