# ============================================================
#  Module ANALYSE 12 MOIS : matrice mensuelle, graphique combiné,
#  prévision par tendance linéaire (TREND) sur `horizon_prevision`.
# ============================================================
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.utils import get_column_letter
from core.styles import S

TITLE = "Analyse 12 mois"


def build(wb, theme, cfg, ctx):
    a = wb.create_sheet(TITLE)
    a.sheet_view.showGridLines = False
    a.merge_cells("A1:O1")
    S(theme, a["A1"], b=True, sz=18, col=theme.white, fill=theme.indigo)
    a["A1"] = "  ANALYSE & PRÉVISION SUR 12 MOIS"
    a.row_dimensions[1].height = 34

    year = cfg["annee_demo"]
    TX_M, TX_T, TX_K = ctx["tx"]["montant"], ctx["tx"]["type"], ctx["tx"]["cle_mois"]

    mrow = 3
    S(theme, a.cell(mrow, 1, value="(€)"), b=True, col=theme.white, fill=theme.ink, bd=True, al="center")
    for k in range(12):
        c = a.cell(mrow, 2 + k, value=f"=EOMONTH(DATE({year},1,1),{k})")
        S(theme, c, b=True, col=theme.white, fill=theme.ink, bd=True, al="center", nf="mmm")

    labels = ["Revenus", "Dépenses", "Épargne nette", "Solde cumulé"]
    for li, lab in enumerate(labels):
        rr = mrow + 1 + li
        S(theme, a.cell(rr, 1, value=lab), b=True, bd=True, fill=theme.soft2)
        for k in range(12):
            col = 2 + k
            cl = a.cell(rr, col)
            colL = cl.column_letter
            mcell = f"{colL}${mrow}"
            if lab == "Revenus":
                cl.value = f'=SUMIFS({TX_M},{TX_T},"Revenu",{TX_K},{mcell})'
            elif lab == "Dépenses":
                cl.value = f'=SUMIFS({TX_M},{TX_T},"Dépense",{TX_K},{mcell})'
            elif lab == "Épargne nette":
                cl.value = f"={colL}{mrow + 1}-{colL}{mrow + 2}"
            else:
                prev = "0" if k == 0 else f"{a.cell(rr, col - 1).column_letter}{rr}"
                cl.value = f"={prev}+{colL}{mrow + 3}"
            S(theme, cl, bd=True, al="right", nf=theme.eur)
    NETROW = mrow + 3
    CUMROW = mrow + 4
    a.conditional_formatting.add(
        f"B{NETROW}:M{NETROW}",
        ColorScaleRule(start_type="min", start_color=theme.red_fill, mid_type="num", mid_value=0,
                        mid_color="FFF3CD", end_type="max", end_color=theme.green_fill),
    )

    horizon = cfg.get("horizon_prevision", 3)
    S(theme, a.cell(mrow, 14, value="Prév. →"), b=True, al="center", col=theme.white, fill=theme.amber, bd=True)
    for k in range(horizon):
        hh = a.cell(mrow, 15 + k, value=f"=EOMONTH(DATE({year},1,1),{12 + k})")
        S(theme, hh, b=True, col=theme.white, fill=theme.amber, bd=True, al="center", nf="mmm")
    for k in range(horizon):
        cc = a.cell(NETROW, 15 + k)
        cc.value = f"=TREND($B${NETROW}:$M${NETROW},$B${mrow}:$M${mrow},EOMONTH(DATE({year},1,1),{12 + k}))"
        S(theme, cc, bd=True, al="right", fill="FFF7E6", nf=theme.eur)

    barc = BarChart()
    barc.type = "col"
    barc.grouping = "clustered"
    barc.title = "Flux mensuels & trajectoire de solde"
    rev_ref = Reference(a, min_col=1, min_row=mrow + 1, max_col=13, max_row=mrow + 1)
    dep_ref = Reference(a, min_col=1, min_row=mrow + 2, max_col=13, max_row=mrow + 2)
    barc.add_data(rev_ref, titles_from_data=True, from_rows=True)
    barc.add_data(dep_ref, titles_from_data=True, from_rows=True)
    barc.set_categories(Reference(a, min_col=2, min_row=mrow, max_col=13, max_row=mrow))
    linec = LineChart()
    cum_ref = Reference(a, min_col=1, min_row=mrow + 4, max_col=13, max_row=mrow + 4)
    linec.add_data(cum_ref, titles_from_data=True, from_rows=True)
    linec.y_axis.axId = 200
    linec.y_axis.title = "Solde cumulé (€)"
    linec.y_axis.crosses = "max"
    barc.y_axis.title = "Mensuel (€)"
    barc.x_axis.delete = False
    barc.y_axis.delete = False
    barc += linec
    barc.height = 8.5
    barc.width = 22
    a.add_chart(barc, "A10")

    S(theme, a.cell(9, 1, value="Tendance épargne nette (12 mois) :"), b=True, col=theme.indigo)
    a.merge_cells("A9:E9")

    for k in range(13):
        a.column_dimensions[get_column_letter(1 + k)].width = 10
    a.column_dimensions["A"].width = 15
    a.column_dimensions["N"].width = 15
    a.print_area = "A1:Q28"
    a.page_setup.orientation = "landscape"
    a.page_setup.fitToWidth = 1
    a.sheet_properties.pageSetUpPr.fitToPage = True

    ctx["analysis"] = {"net_row": NETROW, "cum_row": CUMROW, "month_row": mrow}
    return a
