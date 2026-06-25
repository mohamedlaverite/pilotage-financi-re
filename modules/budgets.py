# ============================================================
#  Module BUDGETS : un budget mensuel par catégorie de dépense,
#  monté depuis cfg["budgets_defaut"].
# ============================================================
from core.styles import S

TITLE = "Budgets"


def build(wb, theme, cfg, ctx):
    b = wb.create_sheet(TITLE)
    b.sheet_view.showGridLines = False
    S(theme, b["A1"], b=True, sz=16, col=theme.white, fill=theme.indigo)
    b["A1"] = "  Budgets mensuels par catégorie"
    b.merge_cells("A1:C1")
    b.row_dimensions[1].height = 30
    S(theme, b["A3"], b=True, col=theme.white, fill=theme.ink, al="center", bd=True)
    b["A3"] = "Catégorie"
    S(theme, b["B3"], b=True, col=theme.white, fill=theme.ink, al="center", bd=True)
    b["B3"] = "Budget mensuel (€)"

    exp_cats = cfg["categories_depenses"]
    defaults = cfg["budgets_defaut"]
    param_sheet = ctx["param_sheet"]

    first_row = 4
    for i, cat in enumerate(exp_cats):
        r = first_row + i
        zebra = theme.soft2 if i % 2 else theme.white
        S(theme, b.cell(r, 1, value=f"={param_sheet}!E{4 + i}"), bd=True, fill=zebra)
        S(theme, b.cell(r, 2, value=defaults[cat]), bd=True, fill=theme.input, al="right", nf=theme.eur)
    last_row = first_row + len(exp_cats) - 1
    total_row = last_row + 1
    S(theme, b.cell(total_row, 1, value="TOTAL"), b=True, col=theme.white, fill=theme.teal, bd=True)
    S(theme, b.cell(total_row, 2, value=f"=SUM(B{first_row}:B{last_row})"),
      b=True, col=theme.white, fill=theme.teal, al="right", bd=True, nf=theme.eur)

    b.column_dimensions["A"].width = 20
    b.column_dimensions["B"].width = 20

    ctx["budgets"] = {
        "categorie": f"{TITLE}!$A${first_row}:$A${last_row}",
        "valeur": f"{TITLE}!$B${first_row}:$B${last_row}",
    }
    return b
