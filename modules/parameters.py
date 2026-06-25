# ============================================================
#  Module PARAMÈTRES : calendrier mensuel + listes (catégories,
#  comptes). Tout vient de cfg — rien en dur.
# ============================================================
from core.styles import S
from core.period_engine import build_month_calendar, month_starts_range

TITLE = "Paramètres"


def build(wb, theme, cfg, ctx):
    p = wb.create_sheet(TITLE)
    p.sheet_view.showGridLines = False
    S(theme, p["A1"], b=True, sz=14, col=theme.white, fill=theme.indigo)
    p["A1"] = "  Paramètres"
    p.merge_cells("A1:F1")
    p.row_dimensions[1].height = 26

    S(theme, p["A3"], b=True, col=theme.white, fill=theme.teal, al="center", bd=True)
    p["A3"] = "Mois"
    S(theme, p["B3"], b=True, col=theme.white, fill=theme.teal, al="center", bd=True)
    p["B3"] = "Début"
    S(theme, p["C3"], b=True, col=theme.white, fill=theme.teal, al="center", bd=True)
    p["C3"] = "Libellé"

    cal = build_month_calendar(p, theme, cfg["annee_demo"], first_row=4)

    exp_cats = cfg["categories_depenses"]
    inc_cats = cfg["categories_revenus"]
    comptes = cfg["comptes"]

    S(theme, p["E3"], b=True, col=theme.white, fill=theme.amber, al="center", bd=True)
    p["E3"] = "Cat. dépenses"
    S(theme, p["G3"], b=True, col=theme.white, fill=theme.amber, al="center", bd=True)
    p["G3"] = "Cat. revenus"
    S(theme, p["I3"], b=True, col=theme.white, fill=theme.amber, al="center", bd=True)
    p["I3"] = "Comptes"
    for i, c in enumerate(exp_cats):
        S(theme, p.cell(4 + i, 5, value=c), bd=True, fill=theme.soft2 if i % 2 else theme.white)
    for i, c in enumerate(inc_cats):
        S(theme, p.cell(4 + i, 7, value=c), bd=True, fill=theme.soft2 if i % 2 else theme.white)
    for i, c in enumerate(comptes):
        S(theme, p.cell(4 + i, 9, value=c), bd=True, fill=theme.soft2 if i % 2 else theme.white)

    S(theme, p["A18"], it=True, col=theme.grey, sz=9)
    p["A18"] = "Modifiez librement les catégories : tout le classeur se met à jour automatiquement."
    p.merge_cells("A18:I18")
    for col, w in {"A": 6, "B": 13, "C": 18, "D": 3, "E": 18, "F": 3, "G": 20, "H": 3, "I": 16}.items():
        p.column_dimensions[col].width = w

    # plages exposées aux autres modules (sans le "=" préfixe ; ajouté par l'appelant)
    acc_last_row = 3 + len(comptes)
    ctx["ranges"] = {
        "month_starts": month_starts_range(TITLE, cal),
        "acc": f"{TITLE}!$I$4:$I${acc_last_row}",
        # union dépenses+revenus : volontairement alignée sur la même hauteur
        # que le calendrier mensuel (12 lignes), quitte à inclure des cellules
        # vides en fin de plage — piège connu, accepté (voir BRIEF §12).
        "cat_union": f"{TITLE}!$E$4:$G${cal['last_row']}",
    }
    ctx["param_sheet"] = TITLE
    ctx["calendar"] = cal
    return p
