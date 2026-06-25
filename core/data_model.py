# ============================================================
#  Modèle à source unique : la table structurée `tblTx`.
#  Tout le reste du classeur se dérive de cette table via des
#  références structurées de COLONNE ENTIÈRE (tblTx[Montant]...).
#  Piège connu : ne jamais utiliser [@Colonne] dans les colonnes
#  calculées — utiliser des références relatives (voir BRIEF §12).
# ============================================================
from openpyxl.worksheet.table import Table, TableStyleInfo
from core.styles import S, add_list_validation
import seed_data

TITLE = "Transactions"
COLUMNS = ["Date", "Type", "Catégorie", "Description", "Montant", "Compte", "Récurrent", "CléMois"]
HEADER_ROW = 3
FIRST_DATA_ROW = 4


def build(wb, theme, cfg, ctx):
    t = wb.create_sheet(TITLE)
    t.sheet_view.showGridLines = False
    S(theme, t["A1"], b=True, sz=16, col=theme.white, fill=theme.indigo)
    t["A1"] = "  Journal des transactions"
    t.merge_cells("A1:H1")
    t.row_dimensions[1].height = 30
    S(theme, t["A2"], it=True, col=theme.grey, sz=10)
    t["A2"] = ("Saisissez une ligne par mouvement. Les listes déroulantes garantissent "
               "des données propres ; la colonne « Mois » se calcule seule.")
    t.merge_cells("A2:H2")

    capacity = cfg.get("capacite_transactions", 300)
    last_row = FIRST_DATA_ROW + capacity - 1

    for j, h in enumerate(COLUMNS, 1):
        S(theme, t.cell(HEADER_ROW, j, value=h), b=True, col=theme.white, fill=theme.ink, al="center")
    for r in range(FIRST_DATA_ROW, last_row + 1):
        t.cell(r, 8, value=f'=IF($A{r}="","",EOMONTH($A{r},0))')

    tab = Table(displayName="tblTx", ref=f"A{HEADER_ROW}:H{last_row}")
    tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium9", showRowStripes=True, showColumnStripes=False)
    t.add_table(tab)

    rows = seed_data.generate(cfg) if ctx.get("demo", True) else []
    for i, (d, ty, cat, desc, mt, acc, rec) in enumerate(rows):
        r = FIRST_DATA_ROW + i
        t.cell(r, 1, value=d)
        t.cell(r, 2, value=ty)
        t.cell(r, 3, value=cat)
        t.cell(r, 4, value=desc)
        t.cell(r, 5, value=mt)
        t.cell(r, 6, value=acc)
        t.cell(r, 7, value=rec)

    for r in range(FIRST_DATA_ROW, last_row + 1):
        t.cell(r, 1).number_format = "DD/MM/YYYY"
        t.cell(r, 5).number_format = theme.eur2
        t.cell(r, 8).number_format = "DD/MM/YYYY"

    ranges = ctx["ranges"]
    add_list_validation(t, f"B{FIRST_DATA_ROW}:B{last_row}", '"Revenu,Dépense"')
    add_list_validation(t, f"C{FIRST_DATA_ROW}:C{last_row}", f"={ranges['cat_union']}")
    add_list_validation(t, f"F{FIRST_DATA_ROW}:F{last_row}", f"={ranges['acc']}")
    add_list_validation(t, f"G{FIRST_DATA_ROW}:G{last_row}", '"Oui,Non"')

    for col, w in {"A": 12, "B": 11, "C": 20, "D": 26, "E": 14, "F": 15, "G": 12, "H": 12}.items():
        t.column_dimensions[col].width = w
    t.column_dimensions["H"].hidden = True
    t.freeze_panes = "A4"

    ctx["tx_sheet"] = TITLE
    ctx["tx"] = {
        "montant": "tblTx[Montant]",
        "type": "tblTx[Type]",
        "categorie": "tblTx[Catégorie]",
        "cle_mois": "tblTx[CléMois]",
    }
    return t
