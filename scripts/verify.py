"""Tests de cohérence du classeur : 4 sélections × 3 méthodes, q = 1 et q = 1,02, arrêté 2024 et 2023,
comparés au contre-calcul Python. Chaque scénario est recalculé par LibreOffice sur une copie."""
import json
import os
import subprocess
import sys
from datetime import datetime

import numpy as np
import pandas as pd
from openpyxl import load_workbook

from contre_calcul import METHODES, SELECTIONS, chain_ladder, charger

RECALC = os.environ.get("RECALC_SCRIPT", "recalc.py")  # script de recalcul LibreOffice en mode headless
BOOK = sys.argv[1] if len(sys.argv) > 1 else "Module4_Provisionnement_IARD.xlsx"
primes = pd.read_excel("Module4_Donnees_brutes.xlsx", sheet_name="Primes")


def run(sel, meth, date, q):
    wb = load_workbook(BOOK)
    wb["Tableau_de_bord"]["B4"] = sel
    wb["Tableau_de_bord"]["B5"] = meth
    wb["Paramètres"]["B4"] = date
    wb["Paramètres"]["B6"] = q
    wb.save("/tmp/scen.xlsx")
    res = json.loads(subprocess.run(["python3", RECALC, "/tmp/scen.xlsx", "300"], capture_output=True,
                                    text=True).stdout)
    v = load_workbook("/tmp/scen.xlsx", data_only=True)
    return res, v


fails = 0
for date in (datetime(2024, 12, 31), datetime(2023, 12, 31)):
    p = charger("Module4_Donnees_brutes.xlsx", pd.Timestamp(date))
    for q in (1.0, 1.02):
        for sel in SELECTIONS:
            for meth in METHODES:
                res, v = run(sel, meth, date, q)
                cl, ctl, sen, tdb = v["Chain_Ladder"], v["Contrôles"], v["Sensibilité"], v["Tableau_de_bord"]
                out, F, _ = chain_ladder(p, sel, meth, date.year, q, primes)
                prov_x = cl["F41"].value
                prov_p = out["provision"].sum()
                pct = [cl[f"G{r}"].value for r in range(33, 41)]
                pct_num = [x for x in pct if isinstance(x, (int, float))]
                checks = {
                    "erreurs": res.get("total_errors") == 0,
                    "provision=python": abs(prov_x - prov_p) < 0.5,
                    "payé=python": abs(cl["C41"].value - out["paye"].sum()) < 0.01,
                    "statut OK": ctl["B27"].value == "OK",
                    "sensibilité=CL": sen["B19"].value == "OK",
                    "facteurs=python": all(abs(cl.cell(row=21, column=2 + j).value - F[j]) < 1e-9 for j in range(7)),
                    "%dev décroît": all(a >= b - 1e-12 for a, b in zip(pct_num, pct_num[1:])),
                    "q=1 ⇒ ultime(1re)=payé": (q != 1.0) or abs(cl["E33"].value - cl["C33"].value) < 1e-6,
                }
                ok = all(checks.values())
                fails += not ok
                print(f"{date.year} q={q:<5} {sel:7s} {meth:28s} provision {prov_x:>14,.2f} "
                      f"(python {prov_p:>14,.2f}) {'OK' if ok else 'ÉCHEC ' + str([k for k, b in checks.items() if not b])}")
print("ÉCHECS :", fails)
