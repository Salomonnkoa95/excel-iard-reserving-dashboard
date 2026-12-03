"""
Contre-calcul indépendant du classeur Module4_Provisionnement_IARD.xlsx (Chain-Ladder sur triangles de paiements).

Lit la base brute, applique les mêmes règles de validité que le classeur (sans réparer aucune donnée),
construit les triangles incrémental et cumulé, puis calcule facteurs, CDF, ultimes et provisions
pour chaque sélection de branche et chaque méthode de sélection des facteurs.

Usage : python contre_calcul.py [chemin_donnees_brutes.xlsx] [date_arrete AAAA-MM-JJ] [facteur_queue]
"""

import sys

import numpy as np
import pandas as pd

BRANCHES = ["Auto", "MRH", "RC"]
SELECTIONS = ["Toutes"] + BRANCHES
METHODES = ["Moyenne pondérée", "Moyenne simple", "Pondérée 3 dernières années"]
N = 8  # triangle 8 x 8


def charger(path: str, date_arrete: pd.Timestamp) -> pd.DataFrame:
    p = pd.read_excel(path, sheet_name="Paiements_bruts")
    p["an_survenance"] = p["date_survenance"].dt.year
    p["an_paiement"] = p["date_paiement"].dt.year
    p["dev"] = p["an_paiement"] - p["an_survenance"] + 1
    p["c_montant"] = (p["montant"] > 0).astype(int)
    p["c_chronologie"] = (p["date_paiement"] >= p["date_survenance"]).astype(int)
    p["c_arrete"] = (p["date_paiement"] <= date_arrete).astype(int)
    p["c_branche"] = p["branche"].isin(BRANCHES).astype(int)          # " RC" et "Autos" ne passent pas
    p["c_unique"] = (~p["id_paiement"].duplicated(keep="first")).astype(int)
    p["valide"] = p[["c_montant", "c_chronologie", "c_arrete", "c_branche", "c_unique"]].prod(axis=1)
    p["nouveau_sinistre"] = (~p["id_sinistre"].duplicated(keep="first")).astype(int)
    return p


def triangle(p: pd.DataFrame, selection: str, annee_arrete: int) -> np.ndarray:
    annees = np.arange(annee_arrete - N + 1, annee_arrete + 1)
    q = p[(p["valide"] == 1) & ((selection == "Toutes") | (p["branche"] == selection))]
    inc = np.full((N, N), np.nan)
    for a, i in enumerate(annees):
        for j in range(1, N + 1):
            if i + j - 1 <= annee_arrete:                              # cellule observable
                inc[a, j - 1] = q.loc[(q["an_survenance"] == i) & (q["dev"] == j), "montant"].sum()
    return inc


def facteurs(cum: np.ndarray) -> dict:
    """Trois méthodes ; F_j porte sur les seules années où C(i, j+1) est observé (même plage en haut et en bas)."""
    res = {m: np.ones(N - 1) for m in METHODES}
    for j in range(N - 1):
        rows = np.where(~np.isnan(cum[:, j + 1]))[0]                 # années observées en j+1
        num, den = cum[rows, j + 1].sum(), cum[rows, j].sum()
        res["Moyenne pondérée"][j] = num / den if den > 0 else 1.0
        indiv = [cum[r, j + 1] / cum[r, j] for r in rows if cum[r, j] > 0]
        res["Moyenne simple"][j] = float(np.mean(indiv)) if indiv else 1.0
        last = rows[-3:]                                              # 3 dernières années observées
        num3, den3 = cum[last, j + 1].sum(), cum[last, j].sum()
        res["Pondérée 3 dernières années"][j] = num3 / den3 if den3 > 0 else 1.0
    return res


def chain_ladder(p, selection, methode, annee_arrete, q=1.0, primes=None):
    inc = triangle(p, selection, annee_arrete)
    cum = np.where(np.isnan(inc), np.nan, np.nancumsum(np.nan_to_num(inc), axis=1))
    F = facteurs(cum)[methode]
    cdf = np.array([np.prod(F[j:]) * q for j in range(N)])           # CDF(8) = q
    annees = np.arange(annee_arrete - N + 1, annee_arrete + 1)
    dev = annee_arrete - annees + 1
    paye = np.array([cum[a, dev[a] - 1] for a in range(N)])
    ultime = paye * cdf[dev - 1]
    out = pd.DataFrame({"annee": annees, "dev": dev, "paye": paye, "cdf": cdf[dev - 1],
                        "ultime": ultime, "provision": ultime - paye})
    if primes is not None:
        pr = primes if selection == "Toutes" else primes[primes["branche"] == selection]
        pr = pr.groupby("annee")["primes_acquises"].sum()
        out["primes"] = out["annee"].map(pr).fillna(0.0)
        out["sp_ultime"] = out["ultime"] / out["primes"].replace(0, np.nan)
    return out, F, inc


if __name__ == "__main__":
    path = sys.argv[1] if len(sys.argv) > 1 else "Module4_Donnees_brutes.xlsx"
    date_arrete = pd.Timestamp(sys.argv[2] if len(sys.argv) > 2 else "2024-12-31")
    q = float(sys.argv[3]) if len(sys.argv) > 3 else 1.0
    p = charger(path, date_arrete)
    primes = pd.read_excel(path, sheet_name="Primes")
    A = date_arrete.year
    print(f"Lignes importées {len(p)}, valides {p['valide'].sum()}, exclues {(p['valide'] == 0).sum()}, "
          f"montant exclu {p.loc[p['valide'] == 0, 'montant'].sum():,.2f}")
    for c in ["c_montant", "c_chronologie", "c_arrete", "c_branche", "c_unique"]:
        print(f"  anomalies {c}: {(p[c] == 0).sum()}")
    print(f"\nDate d'arrêté {date_arrete.date()}, facteur de queue {q}")
    for sel in SELECTIONS:
        line = []
        for m in METHODES:
            out, F, _ = chain_ladder(p, sel, m, A, q, primes)
            line.append(f"{m}: {out['provision'].sum():,.2f}")
        out, F, _ = chain_ladder(p, sel, METHODES[0], A, q, primes)
        print(f"{sel:7s} payé {out['paye'].sum():,.2f} | " + " | ".join(line))
