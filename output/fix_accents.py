#!/usr/bin/env python3
"""
Réparation contextuelle des accents français corrompus (U+FFFD → accent correct).
Les fichiers VBA exportés depuis Access 2007 ont perdu leurs accents lors d'une
conversion d'encodage incorrecte. Ce script les reconstitue par analyse contextuelle.
"""

import os
import re
import sys

REPLACEMENT = '\ufffd'

# Dictionnaire de fragments français connus : (avant, après) → caractère
# Classés par priorité (les plus spécifiques d'abord)
WORD_PATTERNS = [
    # ê - e circumflex
    ('en-t\ufffdte', 'en-tête'),
    ('fen\ufffdtre', 'fenêtre'),
    ('fen\ufffdt', 'fenêt'),
    ('\ufffdtre ', 'être '),
    ('\ufffdtre"', 'être"'),
    (r"\ufffdtre'", "être'"),
    ('pr\ufffdt', 'prêt'),
    ('m\ufffdme', 'même'),
    ('Enqu\ufffdte', 'Enquête'),
    ('enqu\ufffdte', 'enquête'),
    ('Arr\ufffdt', 'Arrêt'),
    ('arr\ufffdt', 'arrêt'),

    # ô - o circumflex
    ('contr\ufffdle', 'contrôle'),
    ('Contr\ufffdle', 'Contrôle'),
    ('CONTR\ufffdLE', 'CONTRÔLE'),
    ('cl\ufffdtur', 'clôtur'),
    ('Cl\ufffdtur', 'Clôtur'),
    ('r\ufffdle', 'rôle'),
    ('R\ufffdle', 'Rôle'),
    ('t\ufffdt', 'tôt'),
    ('c\ufffdt\ufffd', 'côté'),
    ('dep\ufffdt', 'depôt'),
    ('Dep\ufffdt', 'Depôt'),
    ('D\ufffdt', 'Dôt'),

    # î - i circumflex
    ('rafra\ufffdch', 'rafraîch'),
    ('Rafra\ufffdch', 'Rafraîch'),
    ('bo\ufffdte', 'boîte'),
    ('Bo\ufffdte', 'Boîte'),
    ('cha\ufffdn', 'chaîn'),
    ('ma\ufffdt', 'maît'),
    ('conna\ufffdt', 'connaît'),
    ('appara\ufffdt', 'apparaît'),
    ('dispara\ufffdt', 'disparaît'),
    ('na\ufffdt', 'naît'),
    ('ni\ufffdme', 'nième'),

    # ï - i trema
    ('mosa\ufffdque', 'mosaïque'),

    # ç - c cedilla
    ('aper\ufffdu', 'aperçu'),
    ('Aper\ufffdu', 'Aperçu'),
    ('fa\ufffdon', 'façon'),
    ('Fa\ufffdon', 'Façon'),
    ('re\ufffdu', 'reçu'),
    ('Re\ufffdu', 'Reçu'),
    ('le\ufffdon', 'leçon'),
    ('Le\ufffdon', 'Leçon'),
    ('gar\ufffdon', 'garçon'),
    ('Gar\ufffdon', 'Garçon'),
    ('fran\ufffdais', 'français'),
    ('Fran\ufffdais', 'Français'),
    ('commen\ufffdon', 'commençon'),
    ('Commen\ufffdon', 'Commençon'),

    # à - a grave
    (r"d\ufffdj\ufffd", "déjà"),   # déjà (2 accents: é + à)
    (' \ufffd ', ' à '),
    (' \ufffd l', ' à l'),
    ('"\ufffd ', '"à '),
    (r"'\ufffd ", "'à "),
    (' \ufffd\n', ' à\n'),
    (' \ufffd\r', ' à\r'),
    ('l\ufffd ', 'là '),
    ('l\ufffd"', 'là"'),
    ('l\ufffd,', 'là,'),
    ('l\ufffd.', 'là.'),
    ('voil\ufffd', 'voilà'),

    # è - e grave
    ('pi\ufffdce', 'pièce'),
    ('Pi\ufffdce', 'Pièce'),
    ('derni\ufffdr', 'dernièr'),
    ('Derni\ufffdr', 'Dernièr'),
    ('premi\ufffdr', 'premièr'),
    ('Premi\ufffdr', 'Premièr'),
    ('enti\ufffdr', 'entièr'),
    ('Enti\ufffdr', 'Entièr'),
    ('mani\ufffdr', 'manièr'),
    ('Mani\ufffdr', 'Manièr'),
    ('crit\ufffdr', 'critèr'),
    ('Crit\ufffdr', 'Critèr'),
    ('compl\ufffdt', 'complèt'),
    ('Compl\ufffdt', 'Complèt'),
    ('apr\ufffds', 'après'),
    ('Apr\ufffds', 'Après'),
    ('APR\ufffdS', 'APRÈS'),
    ('acc\ufffds', 'accès'),
    ('Acc\ufffds', 'Accès'),
    ('succ\ufffds', 'succès'),
    ('proc\ufffds', 'procès'),
    ('exc\ufffds', 'excès'),
    ('progr\ufffds', 'progrès'),
    ('troisi\ufffdme', 'troisième'),
    ('Troisi\ufffdme', 'Troisième'),
    ('deuxi\ufffdme', 'deuxième'),
    ('Deuxi\ufffdme', 'Deuxième'),
    ('quatri\ufffdme', 'quatrième'),
    ('Quatri\ufffdme', 'Quatrième'),
    ('cinqui\ufffdme', 'cinquième'),

    # é - e acute (le plus courant, en dernier car fallback)
    ('r\ufffdcur', 'récur'),
    ('R\ufffdcur', 'Récur'),
    ('r\ufffdserv', 'réserv'),
    ('R\ufffdserv', 'Réserv'),
    ('r\ufffdouv', 'réouv'),
    ('R\ufffdouv', 'Réouv'),
    ('r\ufffdcup', 'récup'),
    ('R\ufffdcup', 'Récup'),
    ('r\ufffdpond', 'répond'),
    ('r\ufffdpar', 'répar'),
    ('r\ufffdsult', 'résult'),
    ('R\ufffdsult', 'Résult'),
    ('r\ufffdf\ufffdren', 'référen'),
    ('R\ufffdf\ufffdren', 'Référen'),
    ('r\ufffda', 'réa'),
    ('R\ufffda', 'Réa'),
    ('s\ufffdlect', 'sélect'),
    ('S\ufffdlect', 'Sélect'),
    ('d\ufffdpend', 'dépend'),
    ('D\ufffdpend', 'Dépend'),
    ('d\ufffdcid', 'décid'),
    ('D\ufffdcid', 'Décid'),
    ('d\ufffdfin', 'défin'),
    ('D\ufffdfin', 'Défin'),
    ('d\ufffdfaut', 'défaut'),
    ('D\ufffdfaut', 'Défaut'),
    ('d\ufffdbut', 'début'),
    ('D\ufffdbut', 'Début'),
    ('d\ufffdtail', 'détail'),
    ('D\ufffdtail', 'Détail'),
    ('d\ufffdtermin', 'détermin'),
    ('D\ufffdtermin', 'Détermin'),
    ('d\ufffdpass', 'dépass'),
    ('D\ufffdpass', 'Dépass'),
    ('d\ufffdpens', 'dépens'),
    ('D\ufffdpens', 'Dépens'),
    ('m\ufffdthod', 'méthod'),
    ('M\ufffdthod', 'Méthod'),
    ('p\ufffdriod', 'période'),  # will match partial
    ('P\ufffdriod', 'Période'),
    ('p\ufffdriodicit', 'périodicit'),
    ('P\ufffdriodicit', 'Périodicit'),
    ('g\ufffdn\ufffdr', 'génér'),
    ('G\ufffdn\ufffdr', 'Génér'),
    ('g\ufffdn\ufffdr', 'génér'),
    ('g\ufffdrer', 'gérer'),
    ('G\ufffdrer', 'Gérer'),
    ('g\ufffdre', 'gère'),
    ('G\ufffdr', 'Gér'),
    ('g\ufffdr', 'gér'),
    ('v\ufffdrif', 'vérif'),
    ('V\ufffdrif', 'Vérif'),
    ('cr\ufffda', 'créa'),
    ('Cr\ufffda', 'Créa'),
    ('cr\ufffde', 'crée'),
    ('Cr\ufffde', 'Crée'),
    ('cr\ufffdit', 'crédit'),
    ('Cr\ufffdit', 'Crédit'),
    ('num\ufffdro', 'numéro'),
    ('Num\ufffdro', 'Numéro'),
    ('NUM\ufffdRO', 'NUMÉRO'),
    ('cat\ufffdgor', 'catégor'),
    ('Cat\ufffdgor', 'Catégor'),
    ('incr\ufffdment', 'incrément'),
    ('Incr\ufffdment', 'Incrément'),
    ('pr\ufffdc\ufffdd', 'précéd'),
    ('Pr\ufffdc\ufffdd', 'Précéd'),
    ('z\ufffdro', 'zéro'),
    ('Z\ufffdro', 'Zéro'),
    ('ant\ufffdrieu', 'antérieu'),
    ('inf\ufffdrieu', 'inférieu'),
    ('sup\ufffdrieu', 'supérieu'),
    ('post\ufffdrieu', 'postérieu'),
    ('ext\ufffdrieu', 'extérieu'),
    ('int\ufffdrieu', 'intérieu'),
    ('diff\ufffdren', 'différen'),
    ('Diff\ufffdren', 'Différen'),
    ('ann\ufffde', 'année'),
    ('Ann\ufffde', 'Année'),
    ('donn\ufffde', 'donnée'),
    ('Donn\ufffde', 'Donnée'),
    ('trouv\ufffde', 'trouvée'),
    ('Trouv\ufffde', 'Trouvée'),
    ('supprim\ufffde', 'supprimée'),
    ('effac\ufffde', 'effacée'),
    ('pay\ufffd', 'payé'),
    ('Pay\ufffd', 'Payé'),
    ('PAY\ufffd', 'PAYÉ'),
    ('imprim\ufffd', 'imprimé'),
    ('Imprim\ufffd', 'Imprimé'),
    ('coch\ufffd', 'coché'),
    ('Coch\ufffd', 'Coché'),
    ('filtr\ufffd', 'filtré'),
    ('Filtr\ufffd', 'Filtré'),
    ('s\ufffdlectionn\ufffd', 'sélectionné'),
    ('S\ufffdlectionn\ufffd', 'Sélectionné'),
    ('renseign\ufffd', 'renseigné'),
    ('Renseign\ufffd', 'Renseigné'),
    ('registr\ufffd', 'registré'),
    ('utilis\ufffd', 'utilisé'),
    ('Utilis\ufffd', 'Utilisé'),
    ('report\ufffd', 'reporté'),
    ('Report\ufffd', 'Reporté'),
    ('calcul\ufffd', 'calculé'),
    ('Calcul\ufffd', 'Calculé'),
    ('termin\ufffde', 'terminée'),
    ('Termin\ufffde', 'Terminée'),
    ('termin\ufffd', 'terminé'),
    ('Termin\ufffd', 'Terminé'),
    ('lettr\ufffde', 'lettrée'),
    ('lettr\ufffd', 'lettré'),
    ('Lettr\ufffd', 'Lettré'),
    ('chang\ufffd', 'changé'),
    ('crois\ufffd', 'croisé'),
    ('Crois\ufffd', 'Croisé'),
    ('autoris\ufffde', 'autorisée'),
    ('autoris\ufffd', 'autorisé'),
    ('pass\ufffde', 'passée'),
    ('pass\ufffd', 'passé'),
    ('interm\ufffddiair', 'intermédiair'),
    ('libell\ufffd', 'libellé'),
    ('Libell\ufffd', 'Libellé'),
    ('pr\ufffdfixe', 'préfixe'),
    ('Pr\ufffdfixe', 'Préfixe'),
    ('liquid', 'liquid'),
    ('liquidit\ufffd', 'liquidité'),
    ('Liquidit\ufffd', 'Liquidité'),
    ('synth\ufffds', 'synthès'),
    ('Synth\ufffds', 'Synthès'),
    ('mon\ufffdt', 'monét'),
    ('Mon\ufffdt', 'Monét'),
    ('quantit\ufffd', 'quantité'),
    ('Quantit\ufffd', 'Quantité'),
    ('unit\ufffd', 'unité'),
    ('Unit\ufffd', 'Unité'),
    ('requ\ufffdte', 'requête'),
    ('Requ\ufffdte', 'Requête'),
    ('compl\ufffdt', 'complét'),
    ('Compl\ufffdt', 'Complét'),
    ('sp\ufffdci', 'spéci'),
    ('esp\ufffdce', 'espèce'),
    ('Esp\ufffdce', 'Espèce'),
    ('validit\ufffd', 'validité'),
    ('intervale', 'intervale'),  # pas d'accent
    ('ent\ufffdte', 'entête'),  # could be en-tête but also ZoneEntêtePage
    ('Ent\ufffdte', 'Entête'),
    ('\ufffdch\ufffdance', 'échéance'),
    ('\ufffdcart', 'écart'),
    ('\ufffdcran', 'écran'),
    ('\ufffdt\ufffd ', 'été '),
    ('\ufffdt\ufffd"', 'été"'),
    ('\ufffdtiquet', 'étiquet'),
    ('\ufffdtiquette', 'étiquette'),
    ('\ufffdtiquettes', 'étiquettes'),
    ('Est\ufffd', 'Esté'),  # probably EstCoché
    ('EstCoch\ufffd', 'EstCoché'),
    ('coh\ufffdren', 'cohéren'),
    ('Coh\ufffdren', 'Cohéren'),
    ('Ex\ufffdcut', 'Exécut'),
    ('ex\ufffdcut', 'exécut'),
    ('effectu\ufffd', 'effectué'),
    ('Effectu\ufffd', 'Effectué'),
    ('compt\ufffd', 'compté'),   # could be also comptabilisé
    ('enl\ufffdve', 'enlève'),
    ('Enl\ufffdve', 'Enlève'),
    ('param\ufffdt', 'paramèt'),
    ('Param\ufffdt', 'Paramèt'),
    ('ZoneEnt\ufffdtePage', 'ZoneEntêtePage'),
    ('D\ufffdtail_', 'Détail_'),
    ('P\ufffdriode_', 'Période_'),
    ('R\ufffdserve_', 'Réserve_'),
    ('Met \ufffd jour', 'Met à jour'),
    ('met \ufffd jour', 'met à jour'),
    ('Mise \ufffd jour', 'Mise à jour'),
    ('mise \ufffd jour', 'mise à jour'),
    ('Mets \ufffd jour', 'Mets à jour'),
    ('mets \ufffd jour', 'mets à jour'),
    ('Mettre \ufffd jour', 'Mettre à jour'),
    ('mettre \ufffd jour', 'mettre à jour'),
]

# Heuristiques par contexte de caractère (avant, après le remplacement)
# Utilisé en fallback si aucun pattern de mot ne correspond
CHAR_HEURISTICS = [
    # ê - avant consonant + e pattern
    # ô
    # é - le plus courant, fallback par défaut
]


def fix_file(filepath, dry_run=False):
    """Répare les accents corrompus dans un fichier."""
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            content = f.read()
    except UnicodeDecodeError:
        try:
            with open(filepath, 'r', encoding='latin-1') as f:
                content = f.read()
        except Exception as e:
            return [], f"Erreur lecture: {e}"

    if REPLACEMENT not in content:
        return [], None

    replacements = []
    result = content

    # Passe 1 : Patterns de mots connus (du plus spécifique au moins spécifique)
    for pattern, replacement in WORD_PATTERNS:
        if pattern in result:
            count = result.count(pattern)
            result = result.replace(pattern, replacement)
            replacements.append((pattern.replace('\ufffd', '[?]'),
                                replacement, count))

    # Passe 2 : Heuristiques par contexte pour les restants
    remaining = result.count(REPLACEMENT)
    if remaining > 0:
        # Analyser chaque remplacement restant
        new_result = []
        i = 0
        while i < len(result):
            if result[i] == REPLACEMENT:
                # Contexte : 20 chars avant et après
                before = result[max(0, i-20):i]
                after = result[i+1:min(len(result), i+21)]

                guessed = guess_accent(before, after)
                new_result.append(guessed)
                replacements.append((
                    f"...{before[-10:]}[?]{after[:10]}...",
                    f"...{before[-10:]}{guessed}{after[:10]}...",
                    1
                ))
                i += 1
            else:
                new_result.append(result[i])
                i += 1
        result = ''.join(new_result)

    if not dry_run:
        # Écrire en Windows-1252 avec CRLF
        with open(filepath, 'w', encoding='cp1252', newline='\r\n') as f:
            f.write(result)

    return replacements, None


def guess_accent(before, after):
    """Devine l'accent correct en fonction du contexte."""
    before_lower = before.lower()
    after_lower = after.lower()

    # Contexte immédiat
    char_before = before[-1] if before else ''
    char_after = after[0] if after else ''

    # Patterns spécifiques
    # à : préposition isolée
    if char_before in (' ', '"', "'", '(', '\n', '\r') and char_after in (' ', '\r', '\n'):
        return 'à'
    if before_lower.endswith(' ') and after_lower.startswith(' l'):
        return 'à'
    if before_lower.endswith(' ') and after_lower.startswith(' partir'):
        return 'à'

    # ê : être
    if after_lower.startswith('tre'):
        if not before or before[-1] in (' ', '"', "'", '(', '\n', '\r', '!'):
            return 'ê'
        # Peut aussi être "être" après "peut", "doit", etc.
        return 'ê'

    # ô : après contr
    if before_lower.endswith('contr') and after_lower.startswith('l'):
        return 'ô'

    # é : le cas par défaut pour le français (le plus fréquent)
    # Vérifier d'abord les cas è
    if after_lower.startswith('ce') or after_lower.startswith('ces'):
        if before_lower.endswith('pi'):
            return 'è'
    if after_lower.startswith('re') and char_before in ('i', 'u'):
        return 'è'
    if after_lower.startswith('s ') or after_lower.startswith('s"'):
        if before_lower.endswith('apr') or before_lower.endswith('acc') or before_lower.endswith('succ'):
            return 'è'
    if after_lower.startswith('me ') or after_lower.startswith('me"'):
        if before_lower.endswith('m'):
            return 'ê'

    # Par défaut : é (accent le plus fréquent en français)
    return 'é'


def main():
    dirs = [
        '/Users/etnic/Documents/Conversion_access/forms',
        '/Users/etnic/Documents/Conversion_access/modules',
        '/Users/etnic/Documents/Conversion_access/reports'
    ]

    dry_run = '--dry-run' in sys.argv

    total_replacements = 0
    total_files = 0
    report_lines = []
    unresolved = 0

    report_lines.append("=" * 70)
    report_lines.append("RAPPORT DE RÉPARATION DES ACCENTS")
    report_lines.append("=" * 70)
    if dry_run:
        report_lines.append("MODE: Simulation (aucune modification)")
    else:
        report_lines.append("MODE: Réparation effective")
    report_lines.append("")

    for d in dirs:
        if not os.path.exists(d):
            continue
        for fname in sorted(os.listdir(d)):
            if not (fname.endswith('.cls') or fname.endswith('.bas')):
                continue
            fpath = os.path.join(d, fname)

            # Compter les remplacements avant
            try:
                with open(fpath, 'r', encoding='utf-8') as f:
                    before_count = f.read().count(REPLACEMENT)
            except:
                continue

            if before_count == 0:
                continue

            replacements, error = fix_file(fpath, dry_run)

            if error:
                report_lines.append(f"ERREUR {fname}: {error}")
                continue

            if replacements:
                total_files += 1
                total_replacements += before_count
                report_lines.append(f"--- {fname} ({before_count} corrections) ---")
                for old, new, count in replacements:
                    report_lines.append(f"  {count}x  {old}  →  {new}")
                report_lines.append("")

    report_lines.append("=" * 70)
    report_lines.append(f"TOTAL: {total_replacements} accents réparés dans {total_files} fichiers")
    report_lines.append("=" * 70)

    # Écrire le rapport
    report_path = '/Users/etnic/Documents/Conversion_access/output/rapport_accents.txt'
    with open(report_path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(report_lines))

    # Afficher le résumé
    print(f"\n{total_replacements} accents réparés dans {total_files} fichiers")
    print(f"Rapport détaillé: {report_path}")

    if dry_run:
        print("\n(Mode simulation - relancer sans --dry-run pour appliquer)")


if __name__ == '__main__':
    main()