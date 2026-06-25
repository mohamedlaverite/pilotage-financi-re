# Pilotage Financier — générateur de gamme

Génère des classeurs Excel de pilotage financier personnel, pilotés par
configuration. Voir `BRIEF_INDUSTRIALISATION.md` (à la racine du projet) pour
le cahier des charges complet.

## Utilisation

```bash
pip install -r requirements.txt
python build.py --variant etudiant      # un classeur dans dist/
python build.py --all                    # toute la gamme (config/*.yaml)
python build.py --variant etudiant --no-demo    # version vierge (tblTx vide)
python build.py --variant etudiant --preview    # + export PDF dans dist/_preview/
```

Le build échoue (code de sortie ≠ 0) si la porte de qualité (`core/qa.py`)
détecte une fonction Excel 365-only, une erreur de formule après recalcul
LibreOffice headless, ou des KPI du tableau de bord non calculés.

LibreOffice (`soffice`) doit être installé et accessible (PATH, ou un des
emplacements standards macOS/Linux/Windows codés dans `core/qa.find_soffice`).

## Architecture

```
core/             theme, styles, moteur de période, modèle de données, QA
modules/          un module = une feuille, build(wb, theme, cfg, ctx)
config/<id>.yaml  tout ce qui distingue une variante : catégories, comptes,
                  budgets, langue, devise, modules activés, options
seed_data.py      données d'exemple déterministes, une fonction par variante
build.py          CLI : résout la config, appelle les modules dans l'ordre,
                  réordonne les onglets, lance la porte de qualité
```

Chaque module expose `build(wb, theme, cfg, ctx)` et lit/écrit dans `ctx`
(plages de cellules exposées aux modules suivants — ex. `parameters` publie
les plages de catégories, `data_model` publie les références `tblTx[...]`,
`budgets` publie ses plages, `dashboard` publie les cellules KPI vérifiées
par la porte QA).

## Ajouter une variante

1. Créer `config/<id>.yaml` (copier `config/etudiant.yaml` comme gabarit) :
   catégories, comptes, budgets par défaut, langue, devise, thème, modules
   à activer, options.
2. Si la variante a des données d'exemple dédiées, ajouter une fonction dans
   `seed_data.py` et l'enregistrer dans `SEED_GENERATORS[id]`. Sans entrée,
   la variante démarre avec `tblTx` vide.
3. Si la variante a besoin d'une feuille spécifique (ex. module de
   répartition coloc, module TVA freelance), l'ajouter sous `modules/extras/`
   et la référencer dans la liste `modules:` de sa config — jamais de code
   spécifique à une variante dans les modules `core/`/`modules/` partagés.
4. `python build.py --variant <id>` — la porte de qualité valide
   automatiquement 0 erreur de formule et des KPI non nuls.

## Pièges openpyxl connus (voir BRIEF §12)

- Références structurées **de ligne** (`[@Colonne]`) : non résolues par
  LibreOffice → toujours des références relatives dans les colonnes
  calculées (`EOMONTH($A4;0)`). Les références de colonne entière
  (`tblTx[Montant]`) sont, elles, sans risque.
- Ne jamais écrire dans une `MergedCell` déjà fusionnée : écrire puis fusionner.
- `TEXT(...)` avec un jeton de format **localisé** (ex. `"aaaa"`, valide
  uniquement sous locale française) casse sous toute autre locale moteur —
  préférer les jetons canoniques (`"yyyy"`) et ne localiser que le rendu
  (`"mmmm"`).
- openpyxl n'évalue jamais les formules : un recalcul LibreOffice headless
  est obligatoire avant livraison (`core/qa.recalc`), sinon le fichier livré
  est vide à l'ouverture.
