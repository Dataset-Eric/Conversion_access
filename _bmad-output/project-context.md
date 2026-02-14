---
project_name: 'Conversion_access'
user_name: 'Eric'
date: '2026-02-14'
sections_completed: ['technology_stack', 'language_rules', 'framework_rules', 'code_quality', 'workflow_rules', 'critical_rules']
status: 'complete'
rule_count: 45
optimized_for_llm: true
---

# Contexte projet pour agents IA

_Ce fichier contient les regles et patterns critiques que les agents IA doivent suivre lors de l'implementation de code dans ce projet. Focus sur les details non evidents qu'un agent pourrait manquer._

---

## Stack technologique

- **Plateforme** : Microsoft Access 365 (format .accdb)
- **Langage** : VBA (Visual Basic for Applications)
- **Acces donnees** : DAO exclusivement (converti depuis ADODB — toute reference ADODB est un bug)
- **Architecture** : Split database (front-end interface + back-end `_be.accdb` donnees)
- **Bibliotheques requises** :
  - Microsoft Office xx.0 Access Database Engine Object Library (DAO)
  - Microsoft Scripting Runtime (FileSystemObject)
- **Encodage fichiers .cls/.bas** : Windows-1252 (ANSI) — ne jamais convertir en UTF-8
- **Interface** : Ruban personnalise via fichier `menu.xml` (Ribbon XML)

## Regles VBA/DAO critiques

### Acces aux donnees DAO

- **`.Edit` OBLIGATOIRE** avant toute modification sur un recordset dynaset :
  ```vb
  rst.Edit          ' OBLIGATOIRE avant modification
  rst!Champ = valeur
  rst.Update
  ```
  L'oubli provoque l'erreur 3027. `.AddNew` n'a PAS besoin de `.Edit`.

- **Fermeture systematique** de tout recordset dans le bloc `Fin:` :
  ```vb
  Fin:
      If Not rst Is Nothing Then rst.Close
      Set rst = Nothing
      Exit Sub/Function
  ```

- **Types de recordset** :
  - `dbOpenSnapshot` : lecture seule (requetes SELECT)
  - `dbOpenDynaset` : lecture/ecriture (modifications)
  - `dbOpenForwardOnly` : lecture seule performante (parcours unique)

- **Execution SQL sans recordset** : `CurrentDb.Execute sql, dbFailOnError`

- **Acces aux champs** : utiliser la notation bang `rst!NomChamp` (pas `rst.Fields("NomChamp").Value`)

### Format des dates SQL Access

- Les dates dans les requetes SQL Access utilisent le format US entre dieses : `#MM/dd/yyyy#`
- Utiliser `FormatDateSQL()` de ModDatabase pour formater les dates
- Constante : `FORMAT_DATE_SQL = "MM/dd/yyyy"`

### Echappement SQL

- Echapper les apostrophes avec `EchapperSQL()` : remplace `'` par `''`
- TOUJOURS echapper les chaines utilisateur avant insertion dans du SQL

### Declarations obligatoires

- `Option Explicit` dans TOUS les modules (pas de variables implicites)
- `Option Compare Database` dans TOUS les modules

## Regles specifiques Access Forms

### Architecture formulaires

- **Pattern parent/sous-formulaire** : les formulaires principaux contiennent des sous-formulaires lies
  - `frmVentes` → `frmPiedsV` (en-tete) + `frmLigneV` (lignes) + `frmRem` (remarques)
  - `AchatsVentes` → `frmPiece` + `frmPiece2` + `frmAVDetail` + `Lignes Sous-formulaire`
  - `FinPrinc` → `FinExt` (extraits) + `FinDet` (detail paiements)

- **Acces aux sous-formulaires** : via la syntaxe `Forms!NomParent.Form!NomSousFrm`
  ```vb
  Forms!frmventes.Form!frmPiedsV   ' sous-formulaire PiedsV dans frmVentes
  Forms!frmventes.Form!frmLigneV.Requery  ' rafraichir les lignes
  ```

- **Requery apres modification** : toujours appeler `.Requery` sur les sous-formulaires apres changement de donnees (selection client, ajout ligne, etc.)

### Etats de formulaire

- Variable globale `Etat As Etats` (Enum : AJOUTER, CONSULTER, EDITER)
- Gerer le mode courant du formulaire via cette enumeration

### Validation avant sauvegarde

- Utiliser `Form_BeforeUpdate(Cancel As Integer)` pour valider les champs obligatoires
- Mettre `Cancel = True` pour empecher la sauvegarde si invalide
- Pattern : `If Me.Dirty Then Me.Dirty = False` pour forcer la sauvegarde

### Navigation et ouverture

- Ouverture de formulaires : `DoCmd.OpenForm "nomForm", acNormal, , strFiltre`
- Formulaires modaux/dialogues : `DoCmd.OpenForm "nomForm", , , , , acDialog`
- Verification si ouvert : `IsObjectLoaded(strNom, acForm)` via ModForm

## Qualite du code et conventions

### Structure des modules

- **En-tete standardise** pour chaque module :
  ```vb
  '=============================================================
  ' Module : NomModule
  ' Description : Description courte
  ' Dependances : Tables/formulaires utilises
  '=============================================================
  ```

- **Organisation par domaine** : chaque module `.bas` couvre un domaine metier
  - `ModVentes` : calculs TVA, numerotation ventes
  - `ModTiers` : recherche/validation tiers
  - `ModPaiement` : validation VCS
  - `ModDate` : utilitaires dates, tranches echeance
  - `ModTable` : lookup generique (NumSuivant, Lib)
  - `ModDatabase` : utilitaires acces donnees (LookupSQL, TotalSQL, FormatDateSQL, EchapperSQL)
  - `ModConst` : constantes metier centralisees
  - `ModEnum` : enumerations (Etats formulaire)
  - `ModForm` : utilitaires formulaires (IsObjectLoaded)
  - `CtrlCaisse` : controle de caisse (totaux, comptages, ecarts)
  - `ModuleLiaison` : liaison front-end/back-end
  - `Ribbon` : dispatch du ruban personnalise

### Pattern de gestion d'erreurs

- **Systematique** dans toute procedure :
  ```vb
  Public Sub/Function MaProcedure()
      On Error GoTo erreur
      ' ... code ...
  Fin:
      ' cleanup (fermeture recordsets, Set Nothing)
      Exit Sub/Function
  erreur:
      MsgBox Err.Description  ' ou Err.Number & " " & Err.Description
      Resume Fin
  End Sub/Function
  ```
- Labels : `erreur` (minuscule) pour le handler, `Fin:` (majuscule initiale) pour le cleanup

### Conventions de nommage

- **Variables SQL** : `ssql` (minuscule)
- **Recordsets** : `rst` (ou parfois `rs`)
- **Formulaires** : prefixe `Form_frm` (ex: `Form_frmVentes`)
- **Rapports** : prefixe `Report_` (ex: `Report_BalTiers`)
- **Sous-formulaires** : `sf` + nom (ex: `sfPieds`)
- **Commentaires** : en francais
- **Messages utilisateur** : en francais

### Fonctions utilitaires a reutiliser

- Ne PAS reimplementer les fonctions existantes dans les modules :
  - `EchapperSQL()`, `FormatDateSQL()`, `LookupSQL()`, `TotalSQL()` (ModDatabase)
  - `NumSuivant()`, `Lib()` (ModTable)
  - `CalculHtva()`, `CalculTva()`, `CalculTotal()` (ModVentes)
  - `IsObjectLoaded()` (ModForm)
  - Constantes de `ModConst` (codes operations, journaux, tiers speciaux, format date)

## Workflow de developpement

### Structure des fichiers

- **Formulaires** (.cls) : dans le repertoire `forms/`
- **Modules standards** (.bas) : dans le repertoire `modules/`
- **Tables** (definitions .txt) : dans le repertoire `tables/`
- **Requetes** (.sql) : dans le repertoire `query/`
- **Documentation** : dans le repertoire `docs/`

### Architecture de la base de donnees

- **Split database** : front-end (formulaires, requetes, VBA) + back-end `_be.accdb` (tables)
- La liaison est geree par `ModuleLiaison.Liaison()` qui relie automatiquement toutes les tables
- Le back-end porte le meme nom que le front-end avec le suffixe `_be`

### Gestion des commits

- Les fichiers exportes depuis Access sont en Windows-1252
- Les messages de commit sont en francais
- Phases de conversion documentees : compatibilite Access 365, bugs, qualite, documentation

### Relations entre tables (18 relations)

- `Pieds` ← `Lignes` (id → IdPieds, cascade MAJ + suppression)
- `PiedsV` ← `LignesV` (Id → IdVente, cascade MAJ + suppression)
- `PaiemExt` ← `PaiemDet` (Id → IdExt, cascade MAJ + suppression)
- `Tiers` ← `Pieds` (id → TiersId, cascade MAJ)
- `Tiers` ← `PaiemDet` (id → Tiers, cascade MAJ)
- `Cat` ← `Lignes` (Id → Cat, cascade MAJ)
- `Jou` ← `Pieds` (CODEJ → Journal)
- `Jou` ← `PaiemExt` (CODEJ → IdJou, cascade MAJ)
- `JouFact` ← `PiedsV` (Jou → Jou, cascade MAJ)
- `Art` ← `LignesV` (Id → IdArt, relation 1-1)
- `TypeTiers` ← `Tiers` (TypeTiers → TypeTiers, cascade MAJ)
- `TypeCat` ← `Cat` (idType → TypeCat, cascade MAJ)
- `GroupeCompte` ← `Cat` (Id → Groupe)
- `GroupeTiers` ← `Tiers` (ID → GroupeTiers)
- `GrTypeTiers` ← `TypeTiers` (GrTypeTiers → Groupe, cascade MAJ)
- `TypePaiem` ← `PaiemDet` (IdPaiem → TypePaiem, cascade MAJ)
- `LiquideBalance` ← `LiquideBalanceHisto` (CodeOp → CodeOp, cascade MAJ)
- `LiquideBalanceJour` ← `Comptage` (DateTicket → DateComptage, cascade MAJ)

## Regles critiques — Pieges a eviter

### Anti-patterns INTERDITS

- **JAMAIS d'ADODB** : pas de `ADODB.Connection`, `ADODB.Recordset`, `rs.Open`, `adOpenStatic`, etc. Tout est DAO.
- **JAMAIS de `.Update` sans `.Edit`** sur un recordset dynaset existant (erreur 3027)
- **JAMAIS de recordset non ferme** : toute ouverture doit avoir son `rst.Close` + `Set rst = Nothing`
- **JAMAIS de date non formatee** dans du SQL : utiliser `FormatDateSQL()` avec `#MM/dd/yyyy#`, jamais de format europeen `dd/MM/yyyy`
- **JAMAIS de conversion UTF-8** des fichiers .cls/.bas exportes depuis Access

### Logique metier belge

- **TVA** : taux multiples par document (codes A, B, C... dans table `Tva`), calcul HTVA → TVA → TTC via `CalculHtva()`, `CalculTva()`, `CalculTotal()`
- **VCS** (Virement Communication Structuree) : code a 12 chiffres, validation modulo 97, les 2 derniers chiffres sont le reste. Utiliser `FctVCS()` de ModPaiement
- **Tiers speciaux** : `COMPTOIR` (vente sans client), `VI` (virement), `+ECART`/`-ECART` (ecarts de caisse) — utiliser les constantes de `ModConst`
- **Journaux** : `caiss` (caisse), `FC` (fond de caisse/reserve) — utiliser `JOU_CAISSE`, `JOU_FOND_CAISSE`
- **Controle caisse** : deux modes — `TOUT` (complet) et `OFFIC` (officiel, hors non-declares `nd=false`)
- **Premiere facture** : annee 2011 (`ANNEE_PREMIERE_FACTURE`), toute date anterieure est rejetee par `DateLimite()`
- **Precision montants** : arrondi a 2 decimales (`PRECISION_MONTANT`)

### Cas limites a gerer

- Verifier `rst.EOF` avant d'acceder aux champs d'un recordset
- Verifier `IsNull()` sur les champs avant utilisation (utiliser `Nz()` pour les valeurs par defaut)
- La table `[Date]` est un mot reserve SQL — toujours l'encadrer entre crochets `[Date]`
- Les noms de formulaires avec espaces existent (ex: `Form_Lignes Sous-formulaire`) — les encadrer entre crochets si necessaire
- `Date = "00:00:00"` est un piege : comparer avec `Date = 0` plutot

### Securite

- Toujours echapper les chaines avec `EchapperSQL()` avant injection dans du SQL pour eviter l'injection SQL
- Ne pas exposer de chemins absolus dans le code (la liaison `_be` est relative au front-end)

---

## Directives d'utilisation

**Pour les agents IA :**

- Lire ce fichier AVANT d'implementer du code
- Suivre TOUTES les regles exactement comme documentees
- En cas de doute, preferer l'option la plus restrictive
- Reutiliser les fonctions utilitaires existantes (ModDatabase, ModTable, ModVentes, ModConst)

**Pour les humains :**

- Garder ce fichier concis et concentre sur les besoins des agents
- Mettre a jour lors de changements du stack technologique
- Revoir periodiquement pour retirer les regles devenues evidentes

Derniere mise a jour : 2026-02-14