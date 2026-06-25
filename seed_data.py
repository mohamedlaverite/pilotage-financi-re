# ============================================================
#  Générateur de données d'exemple, déterministe, par variante.
#  Chaque variante a sa propre fonction (les libellés/montants
#  ont du sens vis-à-vis de SES catégories) ; le point d'entrée
#  `generate(cfg)` dispatche sur cfg["id"].
# ============================================================
from datetime import date


def _seed_etudiant(cfg):
    year = cfg["annee_demo"]
    exp = cfg["categories_depenses"]   # [Logement, Alimentation, Transport, Santé, Loisirs, Abonnements, Épargne, Divers]
    inc = cfg["categories_revenus"]    # [Salaire/Alt., Bourse/Aide, Freelance, Aide familiale, Autre]
    acc = cfg["comptes"]               # [Compte courant, Espèces, Carte, Épargne]
    courant, especes, carte, epargne_acc = acc[0], acc[1], acc[2], acc[3]
    sal_cat, bourse_cat, freelance_cat, aide_cat = inc[0], inc[1], inc[2], inc[3]
    logement, alimentation, transport, sante, loisirs, abonnements, epargne_cat, divers = exp

    def rows_for_month(m):
        out = []
        sal = 1200 + (m - 1) * 8
        out.append((date(year, m, 2), "Revenu", sal_cat, "Salaire alternance", sal, courant, "Oui"))
        out.append((date(year, m, 5), "Revenu", bourse_cat, "Bourse CROUS", 180, courant, "Oui"))
        if m % 2 == 0:
            out.append((date(year, m, 15), "Revenu", freelance_cat, "Mission ponctuelle", 120 + (m % 3) * 40, courant, "Non"))
        if m % 2 == 1:
            out.append((date(year, m, 6), "Revenu", aide_cat, "Aide parents", 150, courant, "Non"))
        out.append((date(year, m, 3), "Dépense", logement, "Loyer (part)", 450, courant, "Oui"))
        out.append((date(year, m, 3), "Dépense", abonnements, "Forfait mobile", 15, carte, "Oui"))
        out.append((date(year, m, 4), "Dépense", abonnements, "Streaming", 12, carte, "Oui"))
        out.append((date(year, m, 8), "Dépense", transport, "Pass Navigo", 86, carte, "Oui"))
        out.append((date(year, m, 25), "Dépense", epargne_cat, "Virement Livret A", 100, epargne_acc, "Oui"))
        groc = 52 + (m * 7) % 17
        out.append((date(year, m, 7), "Dépense", alimentation, "Courses sem.1", groc, carte, "Non"))
        out.append((date(year, m, 14), "Dépense", alimentation, "Courses sem.2", groc - 6, carte, "Non"))
        out.append((date(year, m, 21), "Dépense", alimentation, "Courses sem.3", groc - 2, especes, "Non"))
        out.append((date(year, m, 10), "Dépense", loisirs, "Sortie", 24 + (m * 11) % 26, carte, "Non"))
        if m % 3 == 2:
            out.append((date(year, m, 18), "Dépense", sante, "Pharmacie", 16 + (m * 5) % 14, carte, "Non"))
        if m % 4 == 0:
            out.append((date(year, m, 17), "Dépense", divers, "Imprévu", 20 + (m * 3) % 20, especes, "Non"))
        return out

    sample = []
    for m in range(1, 13):
        sample += rows_for_month(m)
    return sample


SEED_GENERATORS = {
    "etudiant": _seed_etudiant,
}


def generate(cfg):
    """Retourne la liste de lignes d'exemple (date, type, catégorie, description,
    montant, compte, récurrent) pour la variante `cfg["id"]`, ou [] si aucune
    n'est définie (version vierge)."""
    fn = SEED_GENERATORS.get(cfg["id"])
    return fn(cfg) if fn else []
