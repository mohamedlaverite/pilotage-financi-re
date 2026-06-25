# ============================================================
#  Helpers de stylage de cellule, paramétrés par le Theme.
# ============================================================
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation


def border(theme):
    side = Side(style="thin", color=theme.line)
    return Border(side, side, side, side)


def S(theme, c, *, b=False, sz=11, col="111827", fill=None, al="left",
      bd=False, wrap=False, it=False, nf=None):
    """Style une cellule `c` selon `theme`. Retourne la cellule (chaînable)."""
    c.font = Font(name=theme.font, bold=b, size=sz, color=col, italic=it)
    c.alignment = Alignment(horizontal=al, vertical="center", wrap_text=wrap)
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    if bd:
        c.border = border(theme)
    if nf:
        c.number_format = nf
    return c


def add_list_validation(ws, rng, formula1, allow_blank=True):
    """Validation de liste déroulante sur la plage `rng` (ex. 'B4:B303')."""
    dv = DataValidation(type="list", formula1=formula1, allow_blank=allow_blank)
    ws.add_data_validation(dv)
    dv.add(rng)
    return dv
