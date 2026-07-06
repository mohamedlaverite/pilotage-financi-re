# ============================================================
#  Modèle à source unique : la table structurée `tblTx`.
#  Tout le reste du classeur se dérive de cette table via des
#  références structurées de COLONNE ENTIÈRE (tblTx[Montant]...).
#  Piège connu : ne jamais utiliser [@Colonne] dans les colonnes
#  calculées — utiliser des références relatives (voir BRIEF §12).
# ============================================================
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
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

    _build_quick_entry(t, theme, ctx)

    ctx["tx_sheet"] = TITLE
    ctx["tx"] = {
        "montant": "tblTx[Montant]",
        "type": "tblTx[Type]",
        "categorie": "tblTx[Catégorie]",
        "cle_mois": "tblTx[CléMois]",
    }
    return t


QE_COLS = ["Date", "Type", "Catégorie", "Description", "Montant", "Compte", "Récurrent"]
QE_FIRST_COL = 10  # colonne J — à droite de la table, ne touche jamais à A:H


def _build_quick_entry(t, theme, ctx):
    """Bloc de saisie rapide : une ligne de cellules avec les mêmes listes
    déroulantes que tblTx, dans le même ordre de colonnes. L'utilisateur la
    remplit puis copie/colle (Ctrl+C / Ctrl+V) dans la première ligne vide du
    tableau — fonctionne identiquement sous Excel, Google Sheets, LibreOffice
    (pas de macro)."""
    last_col = QE_FIRST_COL + len(QE_COLS) - 1
    first_letter = get_column_letter(QE_FIRST_COL)
    last_letter = get_column_letter(last_col)

    S(theme, t.cell(1, QE_FIRST_COL), b=True, sz=16, col=theme.white, fill=theme.teal)
    t.cell(1, QE_FIRST_COL, value="  Saisie rapide")
    t.merge_cells(start_row=1, start_column=QE_FIRST_COL, end_row=1, end_column=last_col)

    S(theme, t.cell(2, QE_FIRST_COL), it=True, col=theme.grey, sz=10, wrap=True)
    t.cell(2, QE_FIRST_COL, value="Remplissez la ligne ci-dessous, sélectionnez-la (Ctrl+C) puis "
                                   "collez-la (Ctrl+V) dans la 1ère ligne vide du tableau à gauche.")
    t.merge_cells(start_row=2, start_column=QE_FIRST_COL, end_row=2, end_column=last_col)
    t.row_dimensions[2].height = 28

    header_row, input_row = 3, 4
    for k, h in enumerate(QE_COLS):
        col = QE_FIRST_COL + k
        S(theme, t.cell(header_row, col, value=h), b=True, col=theme.white, fill=theme.ink, al="center")

    date_cell = t.cell(input_row, QE_FIRST_COL, value="=TODAY()")
    S(theme, date_cell, fill=theme.input, bd=True, al="center", nf="DD/MM/YYYY")
    desc_cells = {
        QE_FIRST_COL + 1: ("type", '"Revenu,Dépense"'),
        QE_FIRST_COL + 2: ("categorie", f"={ctx['ranges']['cat_union']}"),
        QE_FIRST_COL + 5: ("compte", f"={ctx['ranges']['acc']}"),
        QE_FIRST_COL + 6: ("recurrent", '"Oui,Non"'),
    }
    for col in range(QE_FIRST_COL + 1, last_col + 1):
        c = t.cell(input_row, col)
        nf = theme.eur2 if col == QE_FIRST_COL + 4 else None
        S(theme, c, fill=theme.input, bd=True, al="right" if nf else "left", nf=nf)
        if col in desc_cells:
            _, formula1 = desc_cells[col]
            add_list_validation(t, c.coordinate, formula1)
    t.row_dimensions[input_row].height = 22

    for k in range(len(QE_COLS)):
        col_letter = get_column_letter(QE_FIRST_COL + k)
        t.column_dimensions[col_letter].width = [12, 11, 20, 26, 14, 15, 12][k]

    ctx["quick_entry_range"] = f"{first_letter}{input_row}:{last_letter}{input_row}"
