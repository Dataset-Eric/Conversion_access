# Notes de conversion Access 2007 &rarr; Access 365

## Conversion ADODB &rarr; DAO

### Changements effectu&eacute;s

La conversion principale a consist&eacute; &agrave; remplacer tous les objets ADODB par leurs &eacute;quivalents DAO :

| ADODB (ancien) | DAO (nouveau) |
|----------------|---------------|
| `ADODB.Connection` | `CurrentDb` (pas de variable connexion) |
| `ADODB.Recordset` | `DAO.Recordset` |
| `rs.Open sql, conn` | `Set rs = CurrentDb.OpenRecordset(sql, type)` |
| `adOpenStatic` | `dbOpenSnapshot` |
| `adOpenDynamic` | `dbOpenDynaset` |
| `adOpenForwardOnly` | `dbOpenForwardOnly` |
| `adLockOptimistic` | (implicite dans DAO) |
| `adLockReadOnly` | `dbOpenSnapshot` |
| `rs.Fields("nom").Value` | `rs!nom` |
| `conn.Execute sql` | `CurrentDb.Execute sql, dbFailOnError` |

### Diff&eacute;rences critiques DAO vs ADODB

#### 1. `.Edit` obligatoire avant modification

En DAO, il faut appeler `.Edit` sur un recordset dynaset avant de modifier ses champs. En ADODB, ce n'&eacute;tait pas n&eacute;cessaire.

```vb
' ADODB (ancien) - pas besoin de .Edit
rs!Champ = valeur
rs.Update

' DAO (nouveau) - .Edit obligatoire
rs.Edit                ' <-- OBLIGATOIRE
rs!Champ = valeur
rs.Update
```

**Attention** : L'oubli de `.Edit` provoque l'erreur 3027 "Cannot update. Database or object is read-only."

#### 2. `.AddNew` n'a pas besoin de `.Edit`

Pour l'ajout d'un nouvel enregistrement, `.AddNew` suffit (pas de `.Edit` n&eacute;cessaire).

```vb
rs.AddNew
rs!Champ = valeur
rs.Update
```

#### 3. Fermeture syst&eacute;matique des recordsets

En DAO, il est important de fermer les recordsets pour &eacute;viter les fuites m&eacute;moire :

```vb
rs.Close
Set rs = Nothing
```

#### 4. Types de recordset

| Type | Usage | Modifiable |
|------|-------|------------|
| `dbOpenSnapshot` | Lecture seule, image fig&eacute;e | Non |
| `dbOpenDynaset` | Lecture/&eacute;criture, donn&eacute;es live | Oui (avec `.Edit`) |
| `dbOpenForwardOnly` | Lecture seule, avanc&eacute;e uniquement | Non |

### Probl&egrave;mes corrig&eacute;s lors de la conversion

#### `.Edit` manquants
Les fichiers suivants ont &eacute;t&eacute; corrig&eacute;s pour ajouter `.Edit` avant les modifications :
- `Form_frmPiedsV.cls` : `MajTotTva()`, `MajDetail()`, `RemiseZeroPieds()`
- `Form_frmControlCaisseSynth.cls` : `EcrCaisse()`

#### Recordsets non ferm&eacute;s
Tous les recordsets ouverts via `OpenRecordset` sont maintenant ferm&eacute;s dans un bloc `Fin:` avec le pattern :
```vb
Fin:
    If Not rst Is Nothing Then rst.Close
    Set rst = Nothing
    Exit Sub
```

#### Comparaisons Date/String
Les comparaisons incorrectes `Date = "00:00:00"` ont &eacute;t&eacute; remplac&eacute;es par `Date = 0`.

## Probl&egrave;mes d'encodage des caract&egrave;res fran&ccedil;ais

Les fichiers .cls export&eacute;s depuis Access utilisent l'encodage **Windows-1252** (ANSI). Les caract&egrave;res accentu&eacute;s (�, &eacute;, &egrave;, &ecirc;, &agrave;, &ccedil;, etc.) peuvent appara&icirc;tre comme `�` si ouverts en UTF-8.

### Lors de l'import dans Access

- Access 365 g&egrave;re automatiquement l'encodage Windows-1252 lors de l'import VBA
- Si des caract&egrave;res sont corrompus, v&eacute;rifier que l'&eacute;diteur de texte n'a pas converti en UTF-8
- En cas de probl&egrave;me, r&eacute;-exporter depuis Access et comparer

### Recommandations

- Ne pas convertir les fichiers .cls en UTF-8
- Utiliser un &eacute;diteur compatible Windows-1252 pour les modifications manuelles
- Lors du copier-coller, s'assurer que l'encodage est pr&eacute;serv&eacute;

## Points d'attention Access 365

### Fonctionnalit&eacute;s supprim&eacute;es ou modifi&eacute;es

1. **Macros de s&eacute;curit&eacute;** : Access 365 peut bloquer le code VBA. Activer les macros dans les param&egrave;tres de s&eacute;curit&eacute;.
2. **R&eacute;f&eacute;rences** : V&eacute;rifier que la r&eacute;f&eacute;rence `Microsoft Office xx.0 Access Database Engine Object Library` est bien coch&eacute;e dans Outils &rarr; R&eacute;f&eacute;rences.
3. **DoCmd.Restore** : Cette commande peut se comporter diff&eacute;remment selon la version d'Access.

### V&eacute;rifications &agrave; effectuer apr&egrave;s import

- [ ] Compiler le projet VBA (D&eacute;bogage &rarr; Compiler)
- [ ] V&eacute;rifier les r&eacute;f&eacute;rences (Outils &rarr; R&eacute;f&eacute;rences)
- [ ] Tester l'ouverture de chaque formulaire
- [ ] Tester les op&eacute;rations CRUD (cr&eacute;ation, lecture, modification, suppression)
- [ ] V&eacute;rifier les calculs TVA
- [ ] Tester le contr&ocirc;le de caisse
- [ ] Tester la r&eacute;ouverture d'exercice
