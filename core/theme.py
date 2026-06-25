# ============================================================
#  Theme : palette, police, formats nombre — injecté partout,
#  plus aucune constante de couleur en dur dans les modules.
# ============================================================
from dataclasses import dataclass


@dataclass(frozen=True)
class Theme:
    ink: str = "14233A"
    indigo: str = "1F3A5F"
    teal: str = "2A9D8F"
    amber: str = "E9A23B"
    crimson: str = "C44536"
    soft: str = "EAF1F4"
    soft2: str = "F4F7FB"
    input: str = "FFF6D9"
    line: str = "D9DEE7"
    grey: str = "6B7280"
    white: str = "FFFFFF"
    red_fill: str = "F8D7DA"
    green_fill: str = "DDF1E6"
    font: str = "Arial"
    devise: str = "€"

    @property
    def eur(self) -> str:
        return f'#,##0\\ {self.devise}'

    @property
    def eur2(self) -> str:
        return f'#,##0.00\\ {self.devise}'

    @property
    def pct(self) -> str:
        return "0.0%"

    @property
    def delta_eur(self) -> str:
        return f'▲ #,##0\\ {self.devise};▼ #,##0\\ {self.devise};–'

    @property
    def delta_pct(self) -> str:
        return "▲ 0.0%;▼ 0.0%;–"


# palettes nommées, sélectionnables depuis la config (`theme: defaut`)
THEMES = {
    "defaut": Theme(),
}


def get_theme(name: str, devise: str = "€") -> Theme:
    base = THEMES.get(name)
    if base is None:
        raise ValueError(f"Thème inconnu : {name!r} (disponibles : {sorted(THEMES)})")
    return Theme(**{**base.__dict__, "devise": devise})
