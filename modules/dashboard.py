# ============================================================
#  Module TABLEAU DE BORD : KPI, suivi budgétaire, graphiques.
#  Piloté par le sélecteur de mois (core.period_engine).
# ============================================================
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import FormulaRule, CellIsRule, DataBarRule, IconSetRule
from openpyxl.chart import BarChart, PieChart, Reference
from core.styles import S
from core.period_engine import build_selector, build_engine_cells

TITLE = "Tableau de bord"


def build(wb, theme, cfg, ctx):
    d = wb.create_sheet(TITLE)
    d.sheet_view.showGridLines = False
    d.merge_cells("A1:M1")
    S(theme, d["A1"], b=True, sz=20, col=theme.white, fill=theme.indigo)
    d["A1"] = "  PILOTAGE FINANCIER MENSUEL"
    d.row_dimensions[1].height = 40

    # ---- moteur de période (colonnes P/Q, hors zone d'impression) ----
    engine = build_engine_cells(d, theme, "$C$3", anchor_col=16, anchor_row=1)
    FIN, PRC = engine["fin"], engine["prc"]

    S(theme, d["A3"], b=True, sz=12, col=theme.indigo, al="right")
    d["A3"] = "Période :"
    mois_defaut = cfg.get("mois_selection_defaut", 1)
    default_row = ctx["calendar"]["first_row"] + (mois_defaut - 1)
    build_selector(
        d, theme, "C3",
        default_formula=f"={ctx['param_sheet']}!B{default_row}",
        month_starts_formula=ctx["ranges"]["month_starts"],
        hint="◀ Choisissez un mois : tous les indicateurs et graphiques se recalculent.",
        hint_range="G3:M3",
    )
    d.merge_cells("C3:E3")

    # ---- cartes KPI ----
    TX_M, TX_T, TX_C, TX_K = (ctx["tx"]["montant"], ctx["tx"]["type"],
                               ctx["tx"]["categorie"], ctx["tx"]["cle_mois"])

    def sumifs(typ, key):
        return f'=SUMIFS({TX_M},{TX_T},"{typ}",{TX_K},{key})'

    kpis = [
        ("Revenus", sumifs("Revenu", FIN), theme.teal, theme.eur),
        ("Dépenses", sumifs("Dépense", FIN), theme.crimson, theme.eur),
        ("Épargne nette", "=C6-F6", theme.indigo, theme.eur),
        ("Taux d'épargne", "=IF(C6=0,0,I6/C6)", "6D597A", theme.pct),
    ]
    card_cols = ["C", "F", "I", "L"]
    for (lab, frm, clr, nf), cc in zip(kpis, card_cols):
        nx = chr(ord(cc) + 1)
        S(theme, d[f"{cc}5"], b=True, sz=10, col=theme.white, fill=clr, al="center", bd=True)
        d[f"{cc}5"] = lab
        d.merge_cells(f"{cc}5:{nx}5")
        vc = d[f"{cc}6"]
        S(theme, vc, b=True, sz=16, col=clr, fill=theme.soft, al="center", bd=True, nf=nf)
        vc.value = frm
        d.merge_cells(f"{cc}6:{nx}6")
    d["C6"] = sumifs("Revenu", FIN)
    d["F6"] = sumifs("Dépense", FIN)
    d["I6"] = "=C6-F6"
    d["L6"] = "=IF(C6=0,0,I6/C6)"
    d.row_dimensions[6].height = 30

    d["C7"] = f'=C6-SUMIFS({TX_M},{TX_T},"Revenu",{TX_K},{PRC})'
    d["F7"] = f'=F6-SUMIFS({TX_M},{TX_T},"Dépense",{TX_K},{PRC})'
    d["I7"] = "=C7-F7"
    for cc in ["C", "F", "I"]:
        nx = chr(ord(cc) + 1)
        d.merge_cells(f"{cc}7:{nx}7")
        S(theme, d[f"{cc}7"], sz=9, al="center", col=theme.grey, nf=theme.delta_eur)
    S(theme, d["L7"], sz=9, al="center", col=theme.grey, it=True)
    d["L7"] = "vs mois précédent"
    d.merge_cells("L7:M7")

    for cell in ["C7", "I7"]:
        d.conditional_formatting.add(cell, CellIsRule(operator="greaterThan", formula=["0"], font=Font(name=theme.font, color="1B7A4B")))
        d.conditional_formatting.add(cell, CellIsRule(operator="lessThan", formula=["0"], font=Font(name=theme.font, color="B42318")))
    d.conditional_formatting.add("F7", CellIsRule(operator="greaterThan", formula=["0"], font=Font(name=theme.font, color="B42318")))
    d.conditional_formatting.add("F7", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=theme.font, color="1B7A4B")))

    # ---- suivi par catégorie ----
    HR = 9
    exp_cats = cfg["categories_depenses"]
    S(theme, d.cell(HR - 1, 1, value="SUIVI BUDGÉTAIRE — MOIS SÉLECTIONNÉ"), b=True, sz=12, col=theme.indigo)
    heads = ["Catégorie", "Budget (€)", "Réel (€)", "Écart (€)", "% conso.", "Poids des dépenses"]
    for h, jc in zip(heads, range(1, 7)):
        S(theme, d.cell(HR, jc, value=h), b=True, col=theme.white, fill=theme.ink, al="center", bd=True)
    d.row_dimensions[HR].height = 20

    BUD_C, BUD_V = ctx["budgets"]["categorie"], ctx["budgets"]["valeur"]
    DF = HR + 1
    for i, cat in enumerate(exp_cats):
        r = DF + i
        zebra = theme.soft2 if i % 2 else theme.white
        S(theme, d.cell(r, 1, value=f"={ctx['param_sheet']}!E{4 + i}"), bd=True, fill=zebra)
        S(theme, d.cell(r, 2, value=f"=SUMIFS({BUD_V},{BUD_C},A{r})"), bd=True, al="right", fill=zebra, nf=theme.eur)
        S(theme, d.cell(r, 3, value=f'=SUMIFS({TX_M},{TX_T},"Dépense",{TX_C},A{r},{TX_K},{FIN})'), bd=True, al="right", fill=zebra, nf=theme.eur)
        S(theme, d.cell(r, 4, value=f"=B{r}-C{r}"), bd=True, al="right", fill=zebra, nf=theme.eur)
        S(theme, d.cell(r, 5, value=f"=IF(B{r}=0,0,C{r}/B{r})"), bd=True, al="center", fill=zebra, nf=theme.pct)
        S(theme, d.cell(r, 6, value=f'=IF($F$6=0,"",REPT("▮",ROUND(C{r}/$F$6*22,0)))'), bd=True, fill=zebra, col=theme.teal, sz=10)
    DL = DF + len(exp_cats) - 1
    TR = DL + 1
    S(theme, d.cell(TR, 1, value="TOTAL"), b=True, col=theme.white, fill=theme.teal, bd=True)
    for col, jc in [("B", 2), ("C", 3), ("D", 4)]:
        S(theme, d.cell(TR, jc, value=f"=SUM({col}{DF}:{col}{DL})"), b=True, col=theme.white, fill=theme.teal, al="right", bd=True, nf=theme.eur)
    S(theme, d.cell(TR, 5, value=f"=IF(B{TR}=0,0,C{TR}/B{TR})"), b=True, col=theme.white, fill=theme.teal, al="center", bd=True, nf=theme.pct)
    d.cell(TR, 6).fill = PatternFill("solid", fgColor=theme.teal)

    d.conditional_formatting.add(f"D{DF}:D{DL}", FormulaRule(formula=[f"D{DF}<0"], fill=PatternFill("solid", fgColor=theme.red_fill), font=Font(name=theme.font, color="9B1C1C")))
    d.conditional_formatting.add(f"D{DF}:D{DL}", FormulaRule(formula=[f"D{DF}>=0"], fill=PatternFill("solid", fgColor=theme.green_fill)))
    d.conditional_formatting.add(f"C{DF}:C{DL}", DataBarRule(start_type="num", start_value=0, end_type="max", color=theme.teal))
    d.conditional_formatting.add(f"E{DF}:E{DL}", IconSetRule("3TrafficLights1", "percent", [0, 75, 100], showValue=True, reverse=True))

    # ---- graphiques ----
    pie = PieChart()
    pie.title = "Répartition des dépenses (mois)"
    pie.add_data(Reference(d, min_col=3, min_row=HR, max_row=DL), titles_from_data=True)
    pie.set_categories(Reference(d, min_col=1, min_row=DF, max_row=DL))
    pie.height = 7.2
    pie.width = 11.5
    d.add_chart(pie, "A20")

    bar = BarChart()
    bar.type = "bar"
    bar.title = "Budget vs Réel"
    bar.add_data(Reference(d, min_col=2, min_row=HR, max_row=DL), titles_from_data=True)
    bar.add_data(Reference(d, min_col=3, min_row=HR, max_row=DL), titles_from_data=True)
    bar.set_categories(Reference(d, min_col=1, min_row=DF, max_row=DL))
    bar.height = 7.2
    bar.width = 12.5
    d.add_chart(bar, "G20")

    for col, w in {"A": 20, "B": 12, "C": 12, "D": 12, "E": 11, "F": 22, "G": 4, "H": 8, "I": 10, "J": 4, "K": 4, "L": 12, "M": 6}.items():
        d.column_dimensions[col].width = w
    d.print_area = "A1:M34"
    d.page_setup.orientation = "landscape"
    d.page_setup.fitToWidth = 1
    d.page_setup.fitToHeight = 1
    d.sheet_properties.pageSetUpPr.fitToPage = True

    ctx["kpi_cells"] = [f"{TITLE}!C6", f"{TITLE}!F6", f"{TITLE}!I6", f"{TITLE}!L6"]
    return d
