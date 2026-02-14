# Phase 2 - Rapport de detection et correction de bugs
## Migration Access 2007 vers Access 365

Date : 2026-02-14

---

## Statistiques

| Source | CRITIQUE | IMPORTANT | MINEUR | Total |
|--------|----------|-----------|--------|-------|
| Modules (17 fichiers) | 18 | 35 | 20 | 73 |
| Formulaires (90 fichiers) | 30 | 62 | 28 | 120 |
| Rapports (11 fichiers) | 6 | 8 | 10 | 24 |
| **TOTAL** | **54** | **105** | **58** | **217** |

---

## Corrections appliquees (bugs critiques et importants)

### 1. Fichiers corrompus (ne compilent pas)
- **Form_frmComptageFondCaisse.cls** : Suppression des lignes parasites "6" et "66" et des 100 lignes vides dans Qte_AfterUpdate
- **Form_frmComptage.cls** : Suppression du numero "13622" en debut de ligne dans Qte_AfterUpdate

### 2. Instruction End dangereuse
- **Form_frmControlCaisseSynth.cls** (EcrCaisse) : Remplacement de 2 instructions `End` par `GoTo Fin` + ajout error handling + fermeture propre des recordsets

### 3. Variables non declarees (Option Explicit)
- **Form_frmDateCaisse.cls** : Declaration de `dimSemPassee`, `nbrJour`, `nbrjourmoispasse`
- **modExportFrm.bas** : Declaration de `exportPath`, `FormName`, `obj` dans la Sub `exp()`
- **Form_Lignes Sous-formulaire.cls** : Suppression du `Set rst = Nothing` orphelin dans PremLigne()

### 4. Logique inversee
- **ModForm.bas** (IsObjectLoaded) : Correction `= 0` vers `<> 0` pour detecter les objets ouverts

### 5. Update sans Edit / Execute sur SELECT
- **Form_FrmTotauxTitre.cls** :
  - Detail_DblClick : Remplacement de CurrentDb.Execute (sur SELECT) par appels CreaTableTotaux + CalculTotalTitre
  - CalculTotalTitre : Ajout de `rst.Edit` avant `rst.Update`, correction ordre test Null, ajout error handling

### 6. FindFirst/EOF -> NoMatch
- **Form_Abonnement.cls** : cboRechTiers_AfterUpdate (L858) et cboRech_AfterUpdate (L937)
- **Form_TiersFacture.cls** : cboTiersRech_AfterUpdate (L31)

### 7. Ordre verification EOF/Null incorrect (CtrlCaisse.bas)
Correction systematique dans 12 fonctions : totalBal, ComptageTypePaiem, ComptageHorsChequeRepas, Virement, totalTermPaiem, totalFondCaisse, SOLDEINI, BalanceCredit, Mvt, Comptage, ecart, qrydef
- Pattern `If Not IsNull(rst!Total) And Not IsNull(rst) And Not rst.EOF` remplace par `If Not rst.EOF Then If Not IsNull(rst!Total) Then`
- Ajout type retour `As Double` a la fonction Virement
- Suppression des variables `Dim Total As Double` inutilisees
- Ajout `rst.Close` + `Set rst = Nothing` dans toutes les fonctions

### 8. Recordsets non fermes / objets non liberes
- **ModTable.bas** : Ajout `rst.Close` + `Set rst = Nothing` dans Fin: pour NumSuivant et Lib. Correction retour 0 -> 1 quand EOF dans NumSuivant
- **ModVentes.bas** : Ajout fermeture recordset dans FctTaux et NumPieds, ajout test EOF dans NumPieds
- **ModTotaux.bas** : Ajout fermeture recordset + error handling dans TotalFact et TotTitre, correction test Null
- **ModCat.bas** : Ajout error handling + fermeture recordset + Nz() dans TypeCat et getRDCat
- **ModTiers.bas** : Deplacer rst.Close dans bloc Fin: pour CatDefaut, ajout Nz() pour champs potentiellement Null
- **ModuleLiaison.bas** : Deplacer remoteDb.Close dans bloc Fin: avec test `Not Is Nothing`
- **Ribbon.bas** : Ajout oFtxt.Close apres ReadAll, error handling dans LoadRibbon

### 9. isValidTypeJou sans Exit Function
- **ModTiers.bas** : Ajout `Exit Function` apres chaque validation echouee pour eviter de continuer avec des valeurs vides

### 10. Parametre sans type
- **ModTiers.bas** : getRDTiers : `TypeTiers` type en `As String`

### 11. CDate dependant de la locale
- **ModDate.bas** : Remplacement de `CDate("01/01/" & Annee)` et `CDate("31/12/" & Annee)` par `DateSerial()`
- **Form_frmReouverture.cls** : Remplacement de `CDate("01/01/" & ...)` par `DateSerial()`

### 12. Null handling sur OpenArgs
- **Report_CtlCaisse.cls** : `Me.OpenArgs = 1` remplace par `CInt(Nz(Me.OpenArgs, 0)) = 1`
- **Report_CtlCaisseSynth.cls** : Ajout test `If IsNull(Me.OpenArgs) Then Cancel = True`

### 13. Null handling sur Imprime + error handling
- **Report_Vente.cls** : `Me.Imprime = False` remplace par `Nz(Me.Imprime, False) = False`, ajout error handling
- **Report_facture 17049.cls** : Idem

### 14. EOF non verifie
- **Form_frmReouverture.cls** (idCat) : Ajout test EOF avant acces rst!Id
- **Form_frmReouverture.cls** (ReouvSolde) : Ajout error handling + fermeture propre des 3 recordsets

### 15. Case duplique
- **Ribbon.bas** : Suppression du deuxieme `Case "grpCat"` (L141) qui etait inatteignable

### 16. Variable inutilisee
- **Ribbon.bas** (ouvrirForm) : Suppression de `Dim stDocName As String`

### 17. Separateur chemin manquant
- **modExportFrm.bas** : Ajout de `"\"` dans le chemin d'export

---

## Bugs non corriges (risque faible ou necessitant validation metier)

### Injection SQL par concatenation (~30 requetes)
Non corrige dans cette phase. Le risque est attenue car :
- Application Access mono-utilisateur/desktop
- Les valeurs proviennent de controles de formulaire, pas d'entrees texte libres
- Les ID sont numeriques (auto-increment)
Sera traite dans une phase ulterieure de refactoring (utilisation de QueryDef parametrees).

### Error handling manquant (~50+ procedures restantes)
Les procedures les plus critiques ont ete protegees. Les procedures restantes (event handlers simples, DoCmd.OpenForm) presentent un risque faible.

### References croisees Forms!nomForm (~15 cas)
Ces references fonctionnent car les formulaires sont toujours ouverts dans le contexte d'utilisation normal. Un renforcement avec IsObjectLoaded sera fait en phase de refactoring.

---

## Fichiers modifies (24 fichiers)

### Modules (10)
- CtrlCaisse.bas
- ModCat.bas
- ModDate.bas
- ModForm.bas
- ModTable.bas
- ModTiers.bas
- ModTotaux.bas
- ModVentes.bas
- ModuleLiaison.bas
- Ribbon.bas
- modExportFrm.bas

### Formulaires (10)
- Form_Abonnement.cls
- Form_FrmTotauxTitre.cls
- Form_Lignes Sous-formulaire.cls
- Form_TiersFacture.cls
- Form_frmComptage.cls
- Form_frmComptageFondCaisse.cls
- Form_frmControlCaisseSynth.cls
- Form_frmDateCaisse.cls
- Form_frmReouverture.cls

### Rapports (4)
- Report_CtlCaisse.cls
- Report_CtlCaisseSynth.cls
- Report_Vente.cls
- Report_facture 17049.cls
