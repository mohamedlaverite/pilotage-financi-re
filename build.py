#!/usr/bin/env python3
# ============================================================
#  CLI du générateur de gamme « Pilotage Financier ».
#
#    python build.py --variant etudiant
#    python build.py --all
#    python build.py --variant etudiant --no-demo
#    python build.py --variant etudiant --preview
# ============================================================
import argparse
import shutil
import sys
from pathlib import Path

import yaml
from openpyxl import Workbook

from core import qa
from core.theme import get_theme
from modules import parameters, budgets, dashboard, analysis_12m, readme
from core import data_model

ROOT = Path(__file__).resolve().parent
CONFIG_DIR = ROOT / "config"
DIST_DIR = ROOT / "dist"
WORK_DIR = ROOT / ".qa"

# nom de module (cfg["modules"]) -> module Python l'implémentant.
MODULE_REGISTRY = {
    "parameters": parameters,
    "data_model": data_model,
    "budgets": budgets,
    "dashboard": dashboard,
    "analysis_12m": analysis_12m,
    "readme": readme,
}

# ordre d'affichage des onglets, indépendant de l'ordre de construction.
TAB_ORDER = ["dashboard", "analysis_12m", "readme", "data_model", "budgets", "parameters"]


def load_config(variant):
    path = CONFIG_DIR / f"{variant}.yaml"
    if not path.exists():
        raise SystemExit(f"Config introuvable : {path}")
    with open(path, encoding="utf-8") as f:
        cfg = yaml.safe_load(f)
    return cfg


def build_workbook(cfg, demo=True):
    theme = get_theme(cfg["theme"], cfg["devise"])
    wb = Workbook()
    default_sheet = wb.active
    ctx = {"demo": demo}

    for mod_name in cfg["modules"]:
        mod = MODULE_REGISTRY.get(mod_name)
        if mod is None:
            raise SystemExit(f"Module inconnu dans la config : {mod_name!r}")
        mod.build(wb, theme, cfg, ctx)

    if default_sheet.title == "Sheet" and default_sheet in wb.worksheets:
        wb.remove(default_sheet)

    order = [MODULE_REGISTRY[m].TITLE for m in TAB_ORDER if m in cfg["modules"]]
    wb._sheets.sort(key=lambda s: order.index(s.title) if s.title in order else len(order))
    wb.active = 0
    return wb, ctx


def run_build(variant, demo=True, preview=False):
    cfg = load_config(variant)
    wb, ctx = build_workbook(cfg, demo=demo)

    DIST_DIR.mkdir(parents=True, exist_ok=True)
    suffix = "" if demo else "_vierge"
    out_path = DIST_DIR / f"{cfg['id']}{suffix}.xlsx"
    wb.save(out_path)

    kpi_cells = ctx.get("kpi_cells", []) if demo else []
    report = qa.run_quality_gate(wb, out_path, work_dir=WORK_DIR / variant, kpi_cells=kpi_cells, langue=cfg.get("langue", "fr"))

    # le fichier livré porte les valeurs recalculées (sinon vide à l'ouverture).
    shutil.copy(report.recalculated_path, out_path)

    if preview:
        pdf = qa.export_preview_pdf(out_path, DIST_DIR / "_preview", WORK_DIR / variant / "lo_profile", langue=cfg.get("langue", "fr"))
        print(f"  preview -> {pdf}")

    print(f"[OK] {variant} : {out_path}  (0 erreur, {len(kpi_cells)} KPI vérifiés)")
    return out_path, report


def main():
    ap = argparse.ArgumentParser(description="Générateur de gamme Pilotage Financier")
    g = ap.add_mutually_exclusive_group(required=True)
    g.add_argument("--variant", help="id de variante (ex. etudiant) — config/<variant>.yaml")
    g.add_argument("--all", action="store_true", help="construit toutes les variantes de config/")
    ap.add_argument("--no-demo", action="store_true", help="version vierge uniquement (pas de données d'exemple)")
    ap.add_argument("--preview", action="store_true", help="exporte un PDF de contrôle dans dist/_preview/")
    args = ap.parse_args()

    variants = [p.stem for p in sorted(CONFIG_DIR.glob("*.yaml"))] if args.all else [args.variant]

    failures = []
    for v in variants:
        try:
            run_build(v, demo=not args.no_demo, preview=args.preview)
        except qa.QAError as e:
            print(f"[ÉCHEC] {v} :\n{e}", file=sys.stderr)
            failures.append(v)

    if failures:
        raise SystemExit(f"Build en échec pour : {', '.join(failures)}")


if __name__ == "__main__":
    main()
