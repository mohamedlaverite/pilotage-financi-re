# ============================================================
#  Porte de qualité : recalcul LibreOffice headless + scan
#  d'erreurs de formule, vérification des KPI non nuls, et
#  matrice de compatibilité (fonctions Excel 365-only interdites).
#
#  openpyxl écrit les formules comme texte, sans les évaluer :
#  sans ce module, les valeurs affichées seraient vides à
#  l'ouverture (piège connu, voir BRIEF §12).
# ============================================================
import os
import re
import shutil
import subprocess
from dataclasses import dataclass, field
from pathlib import Path

import openpyxl

# fonctions dynamiques Excel 365-only — interdites (cible Excel 2016+ /
# Microsoft 365 / Google Sheets / LibreOffice). Liste non exhaustive du
# brief, complétée par les autres fonctions de tableau dynamique connues.
FORBIDDEN_FUNCTIONS = [
    "FILTER", "UNIQUE", "LAMBDA", "LET", "SORT", "SORTBY",
    "SEQUENCE", "RANDARRAY", "XLOOKUP", "XMATCH", "ARRAYTOTEXT",
]
_FORBIDDEN_RE = re.compile(
    r"\b(" + "|".join(FORBIDDEN_FUNCTIONS) + r")\s*\(", re.IGNORECASE
)

FORMULA_ERRORS = ["#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!"]

# Certains formats TEXT()/nombre (ex. "aaaa" = année sur 4 chiffres en
# français, équivalent au "yyyy" anglais) sont résolus selon la locale du
# moteur de calcul, pas selon le contenu du classeur. Sans verrouiller cette
# locale, le recalcul produit des libellés faux/incohérents selon la machine
# qui exécute la porte QA (piège découvert pendant ce refactor : sous une
# locale système non française, "aaaa" peut être mal interprété par
# LibreOffice). On force donc la locale d'après cfg["langue"].
LOCALE_MAP = {"fr": "fr_FR.UTF-8", "en": "en_US.UTF-8"}


class QAError(RuntimeError):
    """Levée quand une porte de qualité échoue. Le message contient le détail."""


@dataclass
class QAReport:
    recalculated_path: Path
    forbidden_calls: list = field(default_factory=list)   # [(sheet, cell, fn, formula)]
    formula_errors: list = field(default_factory=list)     # [(sheet, cell, value)]
    kpi_failures: list = field(default_factory=list)        # [(sheet!cell, value)]

    @property
    def total_errors(self):
        return len(self.forbidden_calls) + len(self.formula_errors) + len(self.kpi_failures)

    def describe(self):
        lines = []
        if self.forbidden_calls:
            lines.append(f"Fonctions interdites ({len(self.forbidden_calls)}) :")
            for sheet, cell, fn, formula in self.forbidden_calls:
                lines.append(f"  - {sheet}!{cell} utilise {fn}() : {formula}")
        if self.formula_errors:
            lines.append(f"Erreurs de formule après recalcul ({len(self.formula_errors)}) :")
            for sheet, cell, value in self.formula_errors:
                lines.append(f"  - {sheet}!{cell} = {value}")
        if self.kpi_failures:
            lines.append(f"KPI non calculés / nuls ({len(self.kpi_failures)}) :")
            for addr, value in self.kpi_failures:
                lines.append(f"  - {addr} = {value!r}")
        return "\n".join(lines) if lines else "0 erreur."


def scan_forbidden_functions(wb):
    """Grep des formules en mémoire AVANT écriture sur disque (gate §8.4)."""
    hits = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                if isinstance(v, str) and v.startswith("="):
                    m = _FORBIDDEN_RE.search(v)
                    if m:
                        hits.append((ws.title, cell.coordinate, m.group(1).upper(), v))
    return hits


def find_soffice():
    env_bin = shutil.which("soffice")
    if env_bin:
        return env_bin
    candidates = [
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",  # macOS
        "/usr/bin/soffice",                                       # Linux
        "/usr/lib/libreoffice/program/soffice",                   # Linux (alt)
        r"C:\Program Files\LibreOffice\program\soffice.exe",      # Windows
    ]
    for c in candidates:
        if Path(c).exists():
            return c
    raise QAError(
        "LibreOffice (soffice) introuvable : impossible de recalculer le classeur. "
        "Installer LibreOffice ou définir le binaire dans le PATH."
    )


def recalc(xlsx_path, out_dir, profile_dir, timeout=120, retries=2, langue="fr"):
    """Réouvre le classeur dans LibreOffice headless puis le réenregistre :
    comme openpyxl n'écrit aucune valeur mise en cache, LibreOffice est
    contraint de tout recalculer pour pouvoir afficher quoi que ce soit.

    LibreOffice headless est connu pour planter de façon intermittente lors
    de l'initialisation à froid d'un profil utilisateur (UNO RuntimeException
    au premier lancement) ; on retente avec un profil neuf avant d'abandonner.

    Piège : un chemin de profil contenant un espace (ex. répertoire de projet
    ".../CLAUDE CODE/...") casse l'URI `file://` si elle n'est pas encodée
    correctement -> utiliser Path.as_uri(), jamais f"file://{path}" brut."""
    xlsx_path = Path(xlsx_path)
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    soffice = find_soffice()
    out_file = out_dir / xlsx_path.name
    locale_name = LOCALE_MAP.get(langue, LOCALE_MAP["fr"])
    env = {**os.environ, "LC_ALL": locale_name, "LANG": locale_name, "LANGUAGE": locale_name.split(".")[0]}
    last_err = None
    for attempt in range(retries + 1):
        attempt_profile = Path(f"{profile_dir}_try{attempt}").resolve()
        attempt_profile.mkdir(parents=True, exist_ok=True)
        cmd = [
            soffice, "--headless", "--norestore",
            f"-env:UserInstallation={attempt_profile.as_uri()}",
            "--convert-to", "xlsx", "--outdir", str(out_dir), str(xlsx_path),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout, env=env)
        if proc.returncode == 0 and out_file.exists():
            return out_file
        last_err = f"Recalcul LibreOffice échoué (tentative {attempt + 1}/{retries + 1}) : {proc.stdout}\n{proc.stderr}"
    raise QAError(last_err)


def scan_formula_errors(recalculated_path):
    wb = openpyxl.load_workbook(recalculated_path, data_only=True)
    errors = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value in FORMULA_ERRORS:
                    errors.append((ws.title, cell.coordinate, cell.value))
    return errors


def check_kpis_nonzero(recalculated_path, kpi_cells):
    """kpi_cells: liste d'adresses 'Feuille!Cellule'. Échoue si valeur None
    ou si TOUTES sont à zéro (un vrai 0 ponctuel — ex. dépenses du mois — est
    légitime ; un classeur qui n'a rien calculé a TOUT à 0/None)."""
    wb = openpyxl.load_workbook(recalculated_path, data_only=True)
    failures = []
    values = []
    for addr in kpi_cells:
        sheet, cell = addr.split("!")
        v = wb[sheet][cell].value
        values.append(v)
        if v is None:
            failures.append((addr, v))
    if values and all((v is None or v == 0) for v in values):
        for addr, v in zip(kpi_cells, values):
            if (addr, v) not in failures:
                failures.append((addr, v))
    return failures


def export_preview_pdf(recalculated_path, out_dir, profile_dir, timeout=120, langue="fr"):
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    profile_dir = Path(profile_dir).resolve()
    profile_dir.mkdir(parents=True, exist_ok=True)
    soffice = find_soffice()
    locale_name = LOCALE_MAP.get(langue, LOCALE_MAP["fr"])
    env = {**os.environ, "LC_ALL": locale_name, "LANG": locale_name, "LANGUAGE": locale_name.split(".")[0]}
    cmd = [
        soffice, "--headless", "--norestore",
        f"-env:UserInstallation={profile_dir.as_uri()}",
        "--convert-to", "pdf", "--outdir", str(out_dir), str(recalculated_path),
    ]
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout, env=env)
    pdf_file = out_dir / (Path(recalculated_path).stem + ".pdf")
    if proc.returncode != 0 or not pdf_file.exists():
        raise QAError(f"Export PDF échoué : {proc.stdout}\n{proc.stderr}")
    return pdf_file


def run_quality_gate(wb, xlsx_path, work_dir, kpi_cells, langue="fr"):
    """Porte de qualité complète. Lève QAError si total_errors > 0.
    Retourne le QAReport (succès) sinon."""
    work_dir = Path(work_dir)
    forbidden = scan_forbidden_functions(wb)

    recalculated = recalc(xlsx_path, out_dir=work_dir / "recalc", profile_dir=work_dir / "lo_profile", langue=langue)
    formula_errors = scan_formula_errors(recalculated)
    kpi_failures = check_kpis_nonzero(recalculated, kpi_cells)

    report = QAReport(
        recalculated_path=recalculated,
        forbidden_calls=forbidden,
        formula_errors=formula_errors,
        kpi_failures=kpi_failures,
    )
    if report.total_errors > 0:
        raise QAError(f"Porte de qualité échouée ({report.total_errors} erreur(s)) :\n{report.describe()}")
    return report
