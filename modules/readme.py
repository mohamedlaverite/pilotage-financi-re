# ============================================================
#  Module MODE D'EMPLOI : pas à pas générique, indépendant des
#  catégories de la variante (texte stable).
# ============================================================
from core.styles import S

TITLE = "Mode d'emploi"


def _steps(cfg):
    horizon = cfg.get("horizon_prevision", 3)
    return [
        ("1. Saisir vos transactions",
         "Onglet « Transactions » : une ligne par mouvement (revenu ou dépense). Tout part de là — "
         "c'est l'unique endroit où vous tapez des données. Le bloc « Saisie rapide » à droite du "
         "tableau permet de remplir une ligne avec les mêmes listes déroulantes puis de la copier-coller "
         "dans la première ligne vide."),
        ("2. Définir vos budgets",
         "Onglet « Budgets » : un montant mensuel par catégorie. Le suivi budgétaire du tableau de bord "
         "s'y réfère automatiquement."),
        ("3. Piloter par mois",
         "Onglet « Tableau de bord » : choisissez un mois dans le menu déroulant. KPI, variations vs mois "
         "précédent, graphiques et alertes se recalculent instantanément."),
        ("4. Analyser la tendance",
         f"Onglet « Analyse 12 mois » : flux mensuels, solde cumulé et prévision à {horizon} mois "
         "par tendance linéaire."),
        ("5. Personnaliser",
         "Onglet « Paramètres » : catégories et comptes. Tout le classeur suit."),
        ("6. (Excel uniquement) Formulaire de saisie natif",
         "Pour une saisie encore plus rapide sous Excel : sélectionnez une cellule du tableau "
         "Transactions, puis Fichier > Options > Barre d'outils Accès rapide > liste « Toutes les "
         "commandes » > « Formulaire... » > Ajouter > OK. Le bouton ouvre une fenêtre de saisie "
         "champ par champ qui ajoute directement la ligne dans le tableau."),
    ]


def build(wb, theme, cfg, ctx):
    g = wb.create_sheet(TITLE)
    g.sheet_view.showGridLines = False
    g.merge_cells("A1:F1")
    S(theme, g["A1"], b=True, sz=18, col=theme.white, fill=theme.indigo)
    g["A1"] = "  Mode d'emploi"
    g.row_dimensions[1].height = 34

    r = 3
    for ti, de in _steps(cfg):
        S(theme, g.cell(r, 1, value=ti), b=True, sz=12, col=theme.teal)
        g.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        S(theme, g.cell(r + 1, 1, value=de), sz=11, wrap=True)
        g.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=6)
        g.row_dimensions[r + 1].height = 46
        r += 3

    footer = ("Aucune macro. Fonctionne dans Excel 2016+, Microsoft 365 et Google Sheets. "
              "Cellules jaunes = à remplir ; tout le reste est calculé.")
    S(theme, g.cell(r + 1, 1, value=footer), it=True, col=theme.grey, sz=10)
    g.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=6)
    for c in "ABCDEF":
        g.column_dimensions[c].width = 19
    return g
