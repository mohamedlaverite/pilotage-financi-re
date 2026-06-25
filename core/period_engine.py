# ============================================================
#  Moteur de période réutilisable : calendrier mensuel,
#  sélecteur (menu déroulant) et bornes EOMONTH — sans macro.
#  Toute feuille pilotée par mois (Tableau de bord, futures
#  feuilles de trésorerie) s'appuie sur ces mêmes helpers.
# ============================================================
from openpyxl.utils import get_column_letter
from core.styles import S, add_list_validation


def build_month_calendar(ws, theme, year, first_row=4, num_col=1, start_col=2, label_col=3):
    """Écrit les 12 lignes Mois / Début / Libellé. Retourne les métadonnées
    (lignes, colonnes) nécessaires pour construire les plages nommées."""
    last_row = first_row + 11
    for k in range(12):
        r = first_row + k
        zebra = theme.soft2 if k % 2 else theme.white
        S(theme, ws.cell(r, num_col, value=k + 1), al="center", bd=True, fill=zebra)
        start_letter = get_column_letter(start_col)
        num_letter = get_column_letter(num_col)
        db = ws.cell(r, start_col, value=f"=DATE({year},{num_letter}{r},1)")
        S(theme, db, al="center", bd=True, nf="DD/MM/YYYY", fill=zebra)
        # "yyyy" (pas "aaaa") : le jeton année doit rester reconnu quelle que
        # soit la locale du moteur de calcul — "aaaa" n'est valide que sous
        # locale française et produit un résultat aberrant ailleurs (bug latent
        # découvert pendant ce refactor, voir le rapport de non-régression).
        lb = ws.cell(r, label_col, value=f'=PROPER(TEXT({start_letter}{r},"mmmm yyyy"))')
        S(theme, lb, al="center", bd=True, fill=zebra)
    return {"first_row": first_row, "last_row": last_row, "start_col": start_col}


def month_starts_range(sheet_title, calendar_meta):
    col = get_column_letter(calendar_meta["start_col"])
    return f"{sheet_title}!${col}${calendar_meta['first_row']}:${col}${calendar_meta['last_row']}"


def build_selector(ws, theme, cell_addr, default_formula, month_starts_formula, hint=None, hint_range=None):
    """Cellule de sélection du mois + liste déroulante sur le calendrier."""
    sel = ws[cell_addr]
    S(theme, sel, b=True, sz=12, fill=theme.input, bd=True, al="center", nf="mmmm aaaa")
    sel.value = default_formula
    add_list_validation(ws, cell_addr, f"={month_starts_formula}", allow_blank=False)
    if hint and hint_range:
        S(theme, ws[hint_range.split(":")[0]], it=True, col=theme.grey, sz=10)
        ws[hint_range.split(":")[0]] = hint
        ws.merge_cells(hint_range)
    return sel


def build_engine_cells(ws, theme, sel_cell_addr, anchor_col=16, anchor_row=1):
    """Cellules moteur cachées (Début / Fin / Préc.) dérivées de la sélection.
    Retourne les références locales ($Q$3, $Q$4...) à réutiliser en SUMIFS."""
    label_col = get_column_letter(anchor_col)
    val_col = get_column_letter(anchor_col + 1)
    S(theme, ws[f"{label_col}{anchor_row}"], b=True, sz=9, col=theme.grey)
    ws[f"{label_col}{anchor_row}"] = "Moteur (ne pas modifier)"

    rows = [
        ("Début", f"={sel_cell_addr}"),
        ("Fin", f"=EOMONTH({sel_cell_addr},0)"),
        ("Préc.", f"=EOMONTH({sel_cell_addr},-1)"),
    ]
    refs = {}
    for i, (label, formula) in enumerate(rows):
        r = anchor_row + 1 + i
        ws[f"{label_col}{r}"] = label
        vc = ws[f"{val_col}{r}"]
        vc.value = formula
        vc.number_format = "DD/MM/YYYY"
        refs[label] = f"${val_col}${r}"
    return {
        "debut": refs["Début"],
        "fin": refs["Fin"],
        "prc": refs["Préc."],
    }
