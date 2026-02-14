# Modules partag&eacute;s et fonctions globales

## Modules standards (bas)

Ces modules contiennent les fonctions utilitaires appel&eacute;es depuis les formulaires. Ils ne sont pas export&eacute;s en .cls (modules de classe) mais en .bas (modules standards).

### ModTiers

Module de gestion des tiers (clients/fournisseurs).

| Fonction | Signature | Description |
|----------|-----------|-------------|
| `isValidTypeJou` | `(TiersId, TypeJ) As Boolean` | V&eacute;rifie si un tiers est compatible avec le type de journal |
| `TypeTiers` | `(IdTiers) As String` | Retourne le type du tiers ("C" client, "V" vente, etc.) |

### modDatePicker

Module de gestion du s&eacute;lecteur de date.

| Fonction | Signature | Description |
|----------|-----------|-------------|
| `InputDateField` | `(ctrl As Control, titre As String)` | Affiche le s&eacute;lecteur de date pour un contr&ocirc;le |

## Fonctions globales

Ces fonctions sont appel&eacute;es depuis plusieurs formulaires et doivent &ecirc;tre d&eacute;finies dans un module standard accessible.

### Calculs TVA

| Fonction | Description |
|----------|-------------|
| `CalculHtva(Q, Pu, Remise) As Double` | Calcule le montant HTVA |
| `CalculTva(Q, Pu, Remise, TauxTva) As Double` | Calcule le montant TVA |
| `CalculTotal(Q, Pu, Remise, TauxTva) As Double` | Calcule le montant TTC |

### Gestion de documents

| Fonction | Description |
|----------|-------------|
| `NumSuivant(table, champ, journal) As Long` | G&eacute;n&egrave;re le prochain num&eacute;ro de pi&egrave;ce |
| `IsObjectLoaded(nom, type) As Boolean` | V&eacute;rifie si un formulaire/rapport est ouvert |

### Gestion des dates

| Fonction | Description |
|----------|-------------|
| `DateLimite(uneDate, nbrAnnee) As Boolean` | V&eacute;rifie si une date d&eacute;passe la limite autoris&eacute;e |
| `NbrAnnee` | Nombre d'ann&eacute;es autoris&eacute;es (variable ou constante globale) |

### Gestion des comptes

| Fonction | Description |
|----------|-------------|
| `CatDefaut(IdTiers) As Long` | Retourne la cat&eacute;gorie comptable par d&eacute;faut d'un tiers |
| `Lib(table, id, champ) As String` | Retourne le libell&eacute; d'un enregistrement |

### Gestion VCS

| Fonction | Description |
|----------|-------------|
| `FctVCS(VCS) As Boolean` | Valide un num&eacute;ro de communication structur&eacute;e (VCS) |

## Constantes globales

| Constante | Description |
|-----------|-------------|
| `NbrAnnee` | Nombre d'ann&eacute;es pour la limite de saisie des dates |

## Notes d'utilisation

- Ces fonctions sont r&eacute;f&eacute;renc&eacute;es dans le code des formulaires mais ne sont pas export&eacute;es dans les fichiers .cls
- Pour les retrouver dans Access, ouvrir l'&eacute;diteur VBA (Alt+F11) et chercher dans les modules standards
- Les modules standards doivent &ecirc;tre export&eacute;s s&eacute;par&eacute;ment si n&eacute;cessaire
