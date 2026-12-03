"""
Construit Module4_Provisionnement_IARD.xlsx (sans macro) à partir d'une COPIE de Module4_Donnees_brutes.xlsx.
Toutes les grandeurs calculées sont des formules Excel ; Python ne fait que poser les données, les formules,
les noms définis, les formats, les validations, les mises en forme conditionnelles et les graphiques.

Usage : python build_workbook.py [donnees_brutes.xlsx] [sortie.xlsx]
"""

import sys
from datetime import datetime

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

SRC = sys.argv[1] if len(sys.argv) > 1 else "Module4_Donnees_brutes.xlsx"
OUT = sys.argv[2] if len(sys.argv) > 2 else "Module4_Provisionnement_IARD.xlsx"

# ----------------------------------------------------------------------------- styles
FONT = "Arial"
BLUE, BLACK, GREEN, WHITE, GREY = "0000FF", "000000", "008000", "FFFFFF", "595959"
YELLOW = PatternFill("solid", fgColor="FFFF00")
HEAD = PatternFill("solid", fgColor="1F3864")
SUB = PatternFill("solid", fgColor="D9E1F2")
TOTAL = PatternFill("solid", fgColor="F2F2F2")
RED_FILL = PatternFill("solid", fgColor="F8CBAD")
GREEN_FILL = PatternFill("solid", fgColor="C6EFCE")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

EUR = '#,##0 "€";-#,##0 "€";"-"'
EUR2 = '#,##0.00 "€";-#,##0.00 "€";"-"'
PCT = '0.0%;-0.0%;"-"'
FAC = "0.0000"
INT = '#,##0;-#,##0;"-"'


def f(color=BLACK, bold=False, size=10, italic=False):
    return Font(name=FONT, color=color, bold=bold, size=size, italic=italic)


def put(ws, ref, value, color=BLACK, bold=False, fmt=None, fill=None, size=10, italic=False, wrap=False,
        align=None, border=False):
    c = ws[ref]
    c.value = value
    c.font = f(color, bold, size, italic)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if wrap or align:
        c.alignment = Alignment(wrap_text=wrap, horizontal=align, vertical="top" if wrap else None)
    if border:
        c.border = BOX
    return c


def header(ws, row, col, labels, fill=HEAD, color=WHITE):
    for k, lab in enumerate(labels):
        c = ws.cell(row=row, column=col + k, value=lab)
        c.font = f(color, True)
        c.fill = fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BOX


def title(ws, text, subtitle=None):
    put(ws, "A1", text, bold=True, size=14, color="1F3864")
    if subtitle:
        put(ws, "A2", subtitle, italic=True, color=GREY)


def name(wb, nm, ref):
    wb.defined_names[nm] = DefinedName(nm, attr_text=ref)


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


# ----------------------------------------------------------------------------- source (copie, jamais modifiée)
src = load_workbook(SRC)
raw = [list(r) for r in src["Paiements_bruts"].iter_rows(values_only=True)]
prm = [list(r) for r in src["Primes"].iter_rows(values_only=True)]
HDR, ROWS = raw[0], raw[1:]
N = len(ROWS)
LAST = N + 1  # dernière ligne de données dans Paiements

wb = Workbook()
ws_som = wb.active
ws_som.title = "Sommaire"
ws_tdb = wb.create_sheet("Tableau_de_bord")
ws_par = wb.create_sheet("Paramètres")
ws_pai = wb.create_sheet("Paiements")
ws_pri = wb.create_sheet("Primes")
ws_ctl = wb.create_sheet("Contrôles")
ws_tri = wb.create_sheet("Triangle")
ws_cl = wb.create_sheet("Chain_Ladder")
ws_sen = wb.create_sheet("Sensibilité")

BRANCHES = ["Auto", "MRH", "RC"]
SELECTIONS = ["Toutes"] + BRANCHES
METHODES = ["Moyenne pondérée", "Moyenne simple", "Pondérée 3 dernières années"]
import unicodedata
REGIONS = sorted({r[3] for r in ROWS if r[3]}, key=lambda x: unicodedata.normalize("NFD", x).encode("ascii", "ignore").decode())

# ============================================================================= Paramètres
ws = ws_par
title(ws, "Paramètres et listes", "Fond jaune = hypothèse modifiable · texte bleu = donnée saisie · texte noir = formule")
header(ws, 3, 1, ["Paramètre", "Valeur", "Nom défini", "Commentaire"])
params = [
    ("Date d'arrêté", datetime(2024, 12, 31), "p_DateArrete", "dd/mm/yyyy", True,
     "Date de clôture : seuls les paiements jusqu'à cette date sont retenus."),
    ("Année d'arrêté", "=YEAR(B4)", "p_AnneeArrete", "0", False, "Formule : ANNEE(date d'arrêté)."),
    ("Facteur de queue", 1.0, "p_Queue", FAC, True, "Développement au-delà de 8 ans ; 1,0000 = aucun."),
    ("Seuil d'alerte S/P", 1.0, "p_SeuilSP", "0%", True, "Un S/P ultime au-dessus du seuil est signalé en rouge."),
    ("Années pour la moyenne pondérée récente", 3, "p_NbAnnees", "0", True,
     "Nombre de dernières années observées dans la 3e méthode."),
    ("Tolérance de rapprochement (€)", 0.01, "p_Tolerance", "0.00", True,
     "Écart maximal accepté entre base, triangle et diagonale."),
]
for k, (lab, val, nm, fmt, is_input, com) in enumerate(params):
    r = 4 + k
    put(ws, f"A{r}", lab, border=True)
    c = put(ws, f"B{r}", val, color=BLUE if is_input else BLACK, fmt=fmt, fill=YELLOW if is_input else None,
            border=True)
    put(ws, f"C{r}", nm, italic=True, color=GREY, border=True)
    put(ws, f"D{r}", com, color=GREY, border=True)
    name(wb, nm, f"'Paramètres'!$B${r}")

header(ws, 12, 1, ["Branches valides", "Sélection branche", "Méthodes", "Régions"], fill=SUB, color=BLACK)
lists = [("lst_Branches", BRANCHES), ("lst_Selection", SELECTIONS), ("lst_Methodes", METHODES),
         ("lst_Regions", REGIONS)]
for k, (nm, vals) in enumerate(lists):
    col = L(1 + k)
    for i, v in enumerate(vals):
        put(ws, f"{col}{13 + i}", v, color=BLUE, border=True)
    name(wb, nm, f"'Paramètres'!${col}$13:${col}${12 + len(vals)}")
put(ws, "A19", "Noms des listes : lst_Branches, lst_Selection, lst_Methodes, lst_Regions. "
    "Les sélecteurs p_Branche et p_Methode sont dans l'onglet Tableau_de_bord.", italic=True, color=GREY)
widths(ws, {"A": 38, "B": 22, "C": 26, "D": 70})

# ============================================================================= Paiements (tblPaiements)
ws = ws_pai
COLS = HDR + ["an_survenance", "an_paiement", "dev", "c_montant", "c_chronologie", "c_arrete", "c_branche",
              "c_unique", "valide", "selection", "nouveau_sinistre"]
for k, h in enumerate(COLS):
    c = ws.cell(row=1, column=k + 1, value=h)
    c.font = f(WHITE, True)
for i, row in enumerate(ROWS):
    r = i + 2
    for k, v in enumerate(row):
        c = ws.cell(row=r, column=k + 1, value=v)
        c.font = f(BLUE)
        if k in (4, 5):
            c.number_format = "dd/mm/yyyy"
        elif k == 6:
            c.number_format = "#,##0.00"
    formulas = [
        f"=YEAR(E{r})",
        f"=YEAR(F{r})",
        f"=I{r}-H{r}+1",
        f"=IF(G{r}>0,1,0)",
        f"=IF(F{r}>=E{r},1,0)",
        f"=IF(F{r}<=p_DateArrete,1,0)",
        f"=IF(ISNUMBER(MATCH(C{r},lst_Branches,0)),1,0)",
        f"=IF(COUNTIF(A$2:A{r},A{r})=1,1,0)",
        f"=K{r}*L{r}*M{r}*N{r}*O{r}",
        f'=IF(OR(p_Branche="Toutes",C{r}=p_Branche),1,0)',
        f"=IF(P{r}=0,0,IF(COUNTIFS(B$2:B{r},B{r},P$2:P{r},1)=1,1,0))",
    ]
    for k, fx in enumerate(formulas):
        c = ws.cell(row=r, column=8 + k, value=fx)
        c.font = f(BLACK)
tab = Table(displayName="tblPaiements", ref=f"A1:{L(len(COLS))}{LAST}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
ws.add_table(tab)
ws.freeze_panes = "A2"
for col, nm in {"A": "d_Id", "B": "d_Sinistre", "C": "d_Branche", "D": "d_Region", "E": "d_DateSurv",
                "F": "d_DatePaie", "G": "d_Montant", "H": "d_AnSurv", "I": "d_AnPaie", "J": "d_Dev",
                "K": "d_cMontant", "L": "d_cChronologie", "M": "d_cArrete", "N": "d_cBranche", "O": "d_cUnique",
                "P": "d_Valide", "Q": "d_Sel", "R": "d_Nouveau"}.items():
    name(wb, nm, f"'Paiements'!${col}$2:${col}${LAST}")
widths(ws, {**{L(k): 13 for k in range(1, 19)}, "D": 15, "R": 16, "M": 10})
ws["P1"].comment = Comment("valide = produit des cinq indicateurs : une ligne est exclue dès qu'un contrôle échoue. "
                           "Aucune ligne n'est supprimée, déplacée ni modifiée.", "Salomon ATANGANA")
ws["R1"].comment = Comment("1 sur la première ligne VALIDE de chaque id_sinistre (base triée par sinistre) : "
                           "un sinistre dont le premier paiement est anormal reste compté.", "Salomon ATANGANA")

# ============================================================================= Primes (tblPrimes)
ws = ws_pri
for i, row in enumerate(prm):
    for k, v in enumerate(row):
        c = ws.cell(row=i + 1, column=k + 1, value=v)
        c.font = f(WHITE, True) if i == 0 else f(BLUE)
        if i and k == 2:
            c.number_format = EUR
tab = Table(displayName="tblPrimes", ref=f"A1:C{len(prm)}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
ws.add_table(tab)
ws.freeze_panes = "A2"
name(wb, "d_PrimesBranche", f"'Primes'!$A$2:$A${len(prm)}")
name(wb, "d_PrimesAnnee", f"'Primes'!$B$2:$B${len(prm)}")
name(wb, "d_Primes", f"'Primes'!$C$2:$C${len(prm)}")
widths(ws, {"A": 12, "B": 10, "C": 18})

# ============================================================================= Triangle
ws = ws_tri
title(ws, "Triangles de paiements", "Montants valides de la sélection ; cellule vide = non observable à la date d'arrêté")
put(ws, "A3", "Sélection :", bold=True)
put(ws, "B3", "=p_Branche", color=GREEN, bold=True)
put(ws, "A4", "Triangle incrémental (€)", bold=True, color="1F3864")
header(ws, 5, 1, ["Survenance \\ Dév."] + [None] * 8 + ["Total"])
for j in range(8):
    c = ws.cell(row=5, column=2 + j, value=f"=COLUMNS($B$5:{L(2 + j)}5)")
    c.number_format = "0"
for a in range(8):
    r = 6 + a
    put(ws, f"A{r}", f"=p_AnneeArrete-8+ROWS($A$6:A{r})", fmt="0", bold=True, border=True)
    for j in range(8):
        col = L(2 + j)
        put(ws, f"{col}{r}", f'=IF($A{r}+{col}$5-1<=p_AnneeArrete,'
                             f'SUMIFS(d_Montant,d_AnSurv,$A{r},d_Dev,{col}$5,d_Valide,1,d_Sel,1),"")',
            fmt=EUR, border=True)
    put(ws, f"J{r}", f"=SUM(B{r}:I{r})", fmt=EUR, border=True, fill=TOTAL)
put(ws, "A14", "Total", bold=True, fill=TOTAL, border=True)
for j in range(9):
    col = L(2 + j)
    put(ws, f"{col}14", f"=SUM({col}6:{col}13)", fmt=EUR, bold=True, fill=TOTAL, border=True)

put(ws, "A16", "Triangle cumulé (€)", bold=True, color="1F3864")
header(ws, 17, 1, ["Survenance \\ Dév."] + [None] * 8 + [None, "Dév. atteint", "Diagonale (payé cumulé)"])
for j in range(8):
    c = ws.cell(row=17, column=2 + j, value=f"={L(2 + j)}5")
    c.number_format = "0"
for a in range(8):
    r, ri = 18 + a, 6 + a
    put(ws, f"A{r}", f"=A{ri}", fmt="0", bold=True, border=True)
    put(ws, f"B{r}", f'=IF(B{ri}="","",B{ri})', fmt=EUR, border=True)
    for j in range(1, 8):
        col, prev = L(2 + j), L(1 + j)
        put(ws, f"{col}{r}", f'=IF({col}{ri}="","",{prev}{r}+{col}{ri})', fmt=EUR, border=True)
    put(ws, f"K{r}", f"=p_AnneeArrete-A{r}+1", fmt="0", border=True)
    put(ws, f"L{r}", f"=INDEX(B{r}:I{r},K{r})", fmt=EUR, border=True, fill=TOTAL)
put(ws, "K26", "Total", bold=True, fill=TOTAL, border=True)
put(ws, "L26", "=SUM(L18:L25)", fmt=EUR, bold=True, fill=TOTAL, border=True)
name(wb, "t_TotalIncremental", "'Triangle'!$J$14")
name(wb, "t_TotalDiagonale", "'Triangle'!$L$26")
widths(ws, {"A": 18, **{L(k): 13 for k in range(2, 11)}, "K": 12, "L": 22})
ws.freeze_panes = "B6"

# ============================================================================= Chain_Ladder
ws = ws_cl
title(ws, "Méthode Chain-Ladder", "Facteurs F(j) = Σ C(i,j+1) / Σ C(i,j) sur les mêmes années (celles où C(i,j+1) est observé)")
put(ws, "A3", "Sélection :", bold=True)
put(ws, "B3", "=p_Branche", color=GREEN, bold=True)
put(ws, "C3", "Méthode :", bold=True)
put(ws, "D3", "=p_Methode", color=GREEN, bold=True)

put(ws, "A5", "Coefficients individuels f(i,j) = C(i,j+1) / C(i,j)", bold=True, color="1F3864")
header(ws, 6, 1, ["Survenance \\ j"] + [None] * 7 + ["Dév. atteint"])
for j in range(7):
    c = ws.cell(row=6, column=2 + j, value=f"=COLUMNS($B$6:{L(2 + j)}6)")
    c.number_format = '0"→"'
    ws.cell(row=6, column=2 + j).font = f(WHITE, True)
for a in range(8):
    r, rc = 7 + a, 18 + a
    put(ws, f"A{r}", f"='Triangle'!A{rc}", color=GREEN, fmt="0", bold=True, border=True)
    for j in range(7):
        cur, nxt = L(2 + j), L(3 + j)
        put(ws, f"{cur}{r}", f"=IF('Triangle'!{nxt}{rc}=\"\",\"\",IFERROR('Triangle'!{nxt}{rc}/'Triangle'!{cur}{rc},\"\"))",
            fmt=FAC, border=True)
    put(ws, f"I{r}", f"='Triangle'!K{rc}", color=GREEN, fmt="0", border=True)

put(ws, "A16", "Facteurs de développement", bold=True, color="1F3864")
header(ws, 17, 1, ["Méthode \\ j"] + [None] * 7 + ["Queue (j = 8)"])
for j in range(7):
    c = ws.cell(row=17, column=2 + j, value=f"=B6" if j == 0 else f"={L(2 + j)}6")
    c.number_format = '0"→"'
rows_f = {"Moyenne pondérée": 18, "Moyenne simple": 19, "Pondérée 3 dernières années": 20}
put(ws, "A18", "=INDEX(lst_Methodes,1)", bold=True, border=True)
put(ws, "A19", "=INDEX(lst_Methodes,2)", bold=True, border=True)
put(ws, "A20", "=INDEX(lst_Methodes,3)", bold=True, border=True)
for j in range(7):
    cur, nxt = L(2 + j), L(3 + j)
    jj = f"{cur}$6"
    # Même plage en haut et en bas : années dont le développement atteint est >= j+1.
    put(ws, f"{cur}18",
        f"=IFERROR(SUMIFS('Triangle'!{nxt}$18:{nxt}$25,'Triangle'!$K$18:$K$25,\">=\"&({jj}+1))"
        f"/SUMIFS('Triangle'!{cur}$18:{cur}$25,'Triangle'!$K$18:$K$25,\">=\"&({jj}+1)),1)", fmt=FAC, border=True)
    put(ws, f"{cur}19", f"=IFERROR(AVERAGE({cur}7:{cur}14),1)", fmt=FAC, border=True)
    lo = f"\">=\"&(p_AnneeArrete-{jj}-p_NbAnnees+1)"
    hi = f"\"<=\"&(p_AnneeArrete-{jj})"
    put(ws, f"{cur}20",
        f"=IFERROR(SUMIFS('Triangle'!{nxt}$18:{nxt}$25,'Triangle'!$A$18:$A$25,{lo},'Triangle'!$A$18:$A$25,{hi})"
        f"/SUMIFS('Triangle'!{cur}$18:{cur}$25,'Triangle'!$A$18:$A$25,{lo},'Triangle'!$A$18:$A$25,{hi}),1)",
        fmt=FAC, border=True)
    put(ws, f"{cur}21", f"=CHOOSE(MATCH(p_Methode,lst_Methodes,0),{cur}18,{cur}19,{cur}20)", fmt=FAC, bold=True,
        fill=SUB, border=True)
put(ws, "A21", "Facteur retenu", bold=True, fill=SUB, border=True)
put(ws, "I21", "=p_Queue", color=GREEN, fmt=FAC, bold=True, fill=SUB, border=True)
put(ws, "A22", "CDF(j) = F(j) × … × F(7) × q", bold=True, border=True)
put(ws, "A23", "Cadence 1 / CDF(j)", bold=True, border=True)
for j in range(8):
    col = L(2 + j)
    put(ws, f"{col}22", f"=PRODUCT({col}21:$I$21)", fmt=FAC, border=True)
    put(ws, f"{col}23", f"=1/{col}22", fmt=PCT, border=True)
header(ws, 22, 10, ["← CDF(8) = q"], fill=TOTAL, color=GREY)
for j in range(8):
    ws.cell(row=17, column=2 + j).font = f(WHITE, True)
# CDF hors queue de chaque méthode (pour la sensibilité)
put(ws, "A25", "CDF hors queue par méthode (pour l'onglet Sensibilité)", bold=True, color="1F3864")
header(ws, 26, 1, ["Méthode \\ dév. atteint"] + [None] * 8)
for j in range(8):
    c = ws.cell(row=26, column=2 + j, value=f"=COLUMNS($B$26:{L(2 + j)}26)")
    c.number_format = "0"
for k in range(3):
    r, rf = 27 + k, 18 + k
    put(ws, f"A{r}", f"=A{rf}", border=True)
    for j in range(7):
        col = L(2 + j)
        put(ws, f"{col}{r}", f"=PRODUCT({col}{rf}:$H{rf})", fmt=FAC, border=True)
    put(ws, f"I{r}", 1, color=BLUE, fmt=FAC, border=True)
ws["I27"].comment = Comment("Dév. 8 : plus aucun facteur hors queue à appliquer (produit vide = 1). "
                            "La queue q est appliquée à part dans la sensibilité.", "Salomon ATANGANA")

put(ws, "A31", "Résultats par année de survenance", bold=True, color="1F3864")
RES_H = ["Survenance", "Dév. atteint", "Payé (€)", "CDF", "Ultime (€)", "Provision (€)", "% développé",
         "Primes acquises (€)", "S/P payé", "S/P ultime"]
header(ws, 32, 1, RES_H)
for a in range(8):
    r, rc = 33 + a, 18 + a
    put(ws, f"A{r}", f"='Triangle'!A{rc}", color=GREEN, fmt="0", bold=True, border=True)
    put(ws, f"B{r}", f"='Triangle'!K{rc}", color=GREEN, fmt="0", border=True)
    put(ws, f"C{r}", f"='Triangle'!L{rc}", color=GREEN, fmt=EUR, border=True)
    put(ws, f"D{r}", f"=INDEX($B$22:$I$22,B{r})", fmt=FAC, border=True)
    put(ws, f"E{r}", f"=C{r}*D{r}", fmt=EUR, border=True)
    put(ws, f"F{r}", f"=E{r}-C{r}", fmt=EUR, border=True)
    put(ws, f"G{r}", f'=IFERROR(C{r}/E{r},"")', fmt=PCT, border=True)
    put(ws, f"H{r}", f'=SUMIFS(d_Primes,d_PrimesAnnee,A{r},d_PrimesBranche,IF(p_Branche="Toutes","*",p_Branche))',
        fmt=EUR, border=True)
    put(ws, f"I{r}", f'=IFERROR(C{r}/H{r},"")', fmt=PCT, border=True)
    put(ws, f"J{r}", f'=IFERROR(E{r}/H{r},"")', fmt=PCT, border=True)
put(ws, "A41", "Total", bold=True, fill=TOTAL, border=True)
put(ws, "B41", None, fill=TOTAL, border=True)
for col in "CEFH":
    put(ws, f"{col}41", f"=SUM({col}33:{col}40)", fmt=EUR, bold=True, fill=TOTAL, border=True)
put(ws, "D41", None, fill=TOTAL, border=True)
put(ws, "G41", '=IFERROR(C41/E41,"")', fmt=PCT, bold=True, fill=TOTAL, border=True)
put(ws, "I41", '=IFERROR(C41/H41,"")', fmt=PCT, bold=True, fill=TOTAL, border=True)
put(ws, "J41", '=IFERROR(E41/H41,"")', fmt=PCT, bold=True, fill=TOTAL, border=True)
for nm, ref in {"r_Paye": "$C$41", "r_Ultime": "$E$41", "r_Provision": "$F$41", "r_Primes": "$H$41",
                "r_SPUltime": "$J$41"}.items():
    name(wb, nm, f"'Chain_Ladder'!{ref}")
ws.conditional_formatting.add("J33:J41", CellIsRule(operator="greaterThan", formula=["p_SeuilSP"],
                                                    fill=RED_FILL, font=Font(name=FONT, color="9C0006", bold=True)))
ws.conditional_formatting.add("F33:F40", DataBarRule(start_type="num", start_value=0, end_type="max",
                                                     color="5B9BD5"))
widths(ws, {"A": 30, **{L(k): 14 for k in range(2, 11)}, "H": 18})
ws.freeze_panes = "B5"

# ============================================================================= Contrôles
ws = ws_ctl
title(ws, "Contrôles qualité et rapprochements", "Un contrôle signale, il ne corrige pas : aucune ligne de la base n'est modifiée")
header(ws, 4, 1, ["Contrôle", "Valeur", "Règle"])
ctl = [
    ("Lignes importées", "=COUNTA(d_Id)", INT, "Nombre de paiements de la base"),
    ("Anomalies : montant ≤ 0", "=COUNTIF(d_cMontant,0)", INT, "c_montant = 0"),
    ("Anomalies : paiement avant survenance", "=COUNTIF(d_cChronologie,0)", INT, "c_chronologie = 0"),
    ("Anomalies : paiement après l'arrêté", "=COUNTIF(d_cArrete,0)", INT, "c_arrete = 0"),
    ("Anomalies : branche invalide (faute, espace, vide)", "=COUNTIF(d_cBranche,0)", INT, "c_branche = 0"),
    ("Anomalies : id_paiement en double", "=COUNTIF(d_cUnique,0)", INT, "c_unique = 0"),
    ("Total des anomalies (une ligne peut en cumuler)", "=SUM(B6:B10)", INT, "Somme des compteurs"),
    ("Lignes exclues (valide = 0)", "=COUNTIF(d_Valide,0)", INT, "Exclues par l'indicateur, jamais supprimées"),
    ("Lignes valides", "=SUM(d_Valide)", INT, "valide = 1"),
    ("Montant exclu (€)", "=SUMIFS(d_Montant,d_Valide,0)", EUR2, "Somme des montants des lignes exclues"),
    ("Cohérence : importées = valides + exclues", '=IF(B5=B12+B13,"OK","ÉCART")', None, "Aucune ligne perdue"),
]
for k, (lab, fx, fmt, rule) in enumerate(ctl):
    r = 5 + k
    put(ws, f"A{r}", lab, border=True)
    put(ws, f"B{r}", fx, fmt=fmt, border=True, align="right")
    put(ws, f"C{r}", rule, color=GREY, border=True)
put(ws, "A18", "Rapprochement « payé valide de la base » (sélection courante)", bold=True, color="1F3864")
header(ws, 19, 1, ["Rapprochement", "Montant (€)", "Statut"])
put(ws, "A20", "Sélection", border=True)
put(ws, "B20", "=p_Branche", color=GREEN, border=True, align="right")
put(ws, "A21", "Payé valide de la base", border=True)
put(ws, "B21", "=SUMIFS(d_Montant,d_Valide,1,d_Sel,1)", fmt=EUR2, border=True)
put(ws, "A22", "Total du triangle incrémental", border=True)
put(ws, "B22", "=t_TotalIncremental", color=GREEN, fmt=EUR2, border=True)
put(ws, "A23", "Somme de la diagonale du triangle cumulé", border=True)
put(ws, "B23", "=t_TotalDiagonale", color=GREEN, fmt=EUR2, border=True)
put(ws, "A24", "Écart base − triangle incrémental", border=True)
put(ws, "B24", "=B21-B22", fmt=EUR2, border=True)
put(ws, "C24", '=IF(ABS(B24)<=p_Tolerance,"OK","ÉCART")', border=True, align="center")
put(ws, "A25", "Écart triangle incrémental − diagonale", border=True)
put(ws, "B25", "=B22-B23", fmt=EUR2, border=True)
put(ws, "C25", '=IF(ABS(B25)<=p_Tolerance,"OK","ÉCART")', border=True, align="center")
put(ws, "A27", "STATUT GLOBAL", bold=True, size=12, border=True)
put(ws, "B27", '=IF(AND(B15="OK",C24="OK",C25="OK"),"OK","ÉCART")', bold=True, size=12, border=True, align="center")
name(wb, "c_Statut", "'Contrôles'!$B$27")
for rng in ("B15", "C24:C25", "B27"):
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'{rng.split(":")[0]}="OK"'], fill=GREEN_FILL,
                                                   font=Font(name=FONT, color="006100", bold=True)))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'{rng.split(":")[0]}<>"OK"'], fill=RED_FILL,
                                                   font=Font(name=FONT, color="9C0006", bold=True)))
widths(ws, {"A": 52, "B": 20, "C": 46})

# ============================================================================= Sensibilité
ws = ws_sen
title(ws, "Sensibilité de la provision totale", "R(q) = q × Σ C(i,d(i)) × CDFhq(d(i)) − Σ C(i,d(i)) · sélection courante")
put(ws, "A3", "Sélection :", bold=True)
put(ws, "B3", "=p_Branche", color=GREEN, bold=True)
put(ws, "A5", "Provision (€) selon méthode × facteur de queue", bold=True, color="1F3864")
header(ws, 6, 1, ["Méthode \\ queue q"] + [None] * 5)
for k, q in enumerate([1.0, 1.005, 1.01, 1.02, 1.03]):
    c = put(ws, f"{L(2 + k)}6", q, color=BLUE, fmt=FAC, fill=YELLOW, bold=True, border=True, align="center")
for k in range(3):
    r = 7 + k
    put(ws, f"A{r}", f"=INDEX(lst_Methodes,ROWS($A$7:A{r}))", bold=True, border=True)
    for q in range(5):
        col = L(2 + q)
        put(ws, f"{col}{r}", f"={col}$6*SUMPRODUCT($C$24:$C$31,INDEX($D$24:$F$31,0,ROWS($A$7:$A{r})))"
                             f"-SUM($C$24:$C$31)", fmt=EUR, border=True)
ws.conditional_formatting.add("B7:F9", ColorScaleRule(start_type="min", start_color="63BE7B", mid_type="percentile",
                                                      mid_value=50, mid_color="FFEB84", end_type="max",
                                                      end_color="F8696B"))
put(ws, "A11", "Écart relatif à la provision retenue (onglet Chain_Ladder)", bold=True, color="1F3864")
header(ws, 12, 1, ["Méthode \\ queue q"] + [None] * 5)
for q in range(5):
    col = L(2 + q)
    put(ws, f"{col}12", f"={col}6", fmt=FAC, color=WHITE, bold=True, fill=HEAD, border=True, align="center")
for k in range(3):
    r, rs = 13 + k, 7 + k
    put(ws, f"A{r}", f"=A{rs}", bold=True, border=True)
    for q in range(5):
        col = L(2 + q)
        put(ws, f"{col}{r}", f'=IFERROR({col}{rs}/r_Provision-1,"")', fmt='+0.0%;-0.0%;0.0%', border=True)
ws.conditional_formatting.add("B13:F15", ColorScaleRule(start_type="min", start_color="5A8AC6", mid_type="num",
                                                        mid_value=0, mid_color="FFFFFF", end_type="max",
                                                        end_color="F8696B"))
put(ws, "A17", "Contrôle : case (méthode retenue, queue retenue)", bold=True, border=True)
put(ws, "B17", '=IFERROR(INDEX(B7:F9,MATCH(p_Methode,A7:A9,0),MATCH(p_Queue,B6:F6,0)),"queue hors grille")',
    fmt=EUR, border=True)
put(ws, "A18", "Provision de l'onglet Chain_Ladder", bold=True, border=True)
put(ws, "B18", "=r_Provision", color=GREEN, fmt=EUR, border=True)
put(ws, "A19", "Statut", bold=True, border=True)
put(ws, "B19", '=IF(ISNUMBER(B17),IF(ABS(B17-B18)<=p_Tolerance,"OK","ÉCART"),"queue hors grille")', bold=True,
    border=True, align="center")
ws.conditional_formatting.add("B19", FormulaRule(formula=['B19="OK"'], fill=GREEN_FILL))
ws.conditional_formatting.add("B19", FormulaRule(formula=['B19="ÉCART"'], fill=RED_FILL))

put(ws, "A22", "Base de calcul : payé et CDF hors queue de chaque méthode", bold=True, color="1F3864")
header(ws, 23, 1, ["Survenance", "Dév. atteint", "Payé (€)", "CDF hq pondérée", "CDF hq simple",
                   "CDF hq 3 dernières"])
for a in range(8):
    r, rc = 24 + a, 33 + a
    put(ws, f"A{r}", f"='Chain_Ladder'!A{rc}", color=GREEN, fmt="0", border=True)
    put(ws, f"B{r}", f"='Chain_Ladder'!B{rc}", color=GREEN, fmt="0", border=True)
    put(ws, f"C{r}", f"='Chain_Ladder'!C{rc}", color=GREEN, fmt=EUR, border=True)
    for k in range(3):
        put(ws, f"{L(4 + k)}{r}", f"=INDEX('Chain_Ladder'!$B${27 + k}:$I${27 + k},$B{r})", fmt=FAC, border=True)
widths(ws, {"A": 46, **{L(k): 17 for k in range(2, 7)}})

# ============================================================================= Tableau_de_bord
ws = ws_tdb
title(ws, "Tableau de bord — Provisionnement IARD (Chain-Ladder)",
      "Choisir la branche et la méthode dans les cases jaunes : tout le classeur se recalcule")
put(ws, "A4", "Branche", bold=True, border=True)
put(ws, "B4", "Toutes", color=BLUE, fill=YELLOW, bold=True, border=True, align="center")
put(ws, "A5", "Méthode", bold=True, border=True)
put(ws, "B5", METHODES[0], color=BLUE, fill=YELLOW, bold=True, border=True, align="center")
name(wb, "p_Branche", "'Tableau_de_bord'!$B$4")
name(wb, "p_Methode", "'Tableau_de_bord'!$B$5")
dv1 = DataValidation(type="list", formula1="lst_Selection", allow_blank=False, showErrorMessage=True,
                     errorTitle="Branche", error="Choisir une valeur de la liste.")
dv2 = DataValidation(type="list", formula1="lst_Methodes", allow_blank=False, showErrorMessage=True,
                     errorTitle="Méthode", error="Choisir une valeur de la liste.")
ws.add_data_validation(dv1)
ws.add_data_validation(dv2)
dv1.add("B4")
dv2.add("B5")
put(ws, "D4", "Statut des contrôles", bold=True, border=True)
put(ws, "E4", "=c_Statut", color=GREEN, bold=True, border=True, align="center")
put(ws, "D5", "Date d'arrêté", bold=True, border=True)
put(ws, "E5", "=p_DateArrete", color=GREEN, fmt="dd/mm/yyyy", border=True, align="center")
ws.conditional_formatting.add("E4", FormulaRule(formula=['$E$4="OK"'], fill=GREEN_FILL,
                                                font=Font(name=FONT, color="006100", bold=True)))
ws.conditional_formatting.add("E4", FormulaRule(formula=['$E$4<>"OK"'], fill=RED_FILL,
                                                font=Font(name=FONT, color="9C0006", bold=True)))

KPI = [("Payé (€)", "=r_Paye", EUR, GREEN), ("Provision (€)", "=r_Provision", EUR, GREEN),
       ("Ultime (€)", "=r_Ultime", EUR, GREEN), ("S/P ultime", "=r_SPUltime", PCT, GREEN),
       ("Sinistres réglés", "=SUMIFS(d_Nouveau,d_Valide,1,d_Sel,1)", INT, BLACK),
       ("Paiement moyen (€)", '=IFERROR(r_Paye/COUNTIFS(d_Valide,1,d_Sel,1),"")', EUR, BLACK)]
for k, (lab, fx, fmt, color) in enumerate(KPI):
    col = L(1 + k)
    put(ws, f"{col}7", lab, color=WHITE, bold=True, fill=HEAD, border=True, align="center")
    c = put(ws, f"{col}8", fx, color=color, bold=True, size=13, fmt=fmt, border=True, align="center")
ws.row_dimensions[8].height = 26
ws.conditional_formatting.add("D8", CellIsRule(operator="greaterThan", formula=["p_SeuilSP"], fill=RED_FILL,
                                               font=Font(name=FONT, color="9C0006", bold=True, size=13)))

put(ws, "A10", "Par année de survenance", bold=True, color="1F3864")
header(ws, 11, 1, ["Survenance", "Payé (€)", "Provision (€)", "Ultime (€)", "% développé", "S/P ultime"])
for a in range(8):
    r, rc = 12 + a, 33 + a
    for col, src_col, fmt in [("A", "A", "0"), ("B", "C", EUR), ("C", "F", EUR), ("D", "E", EUR),
                              ("E", "G", PCT), ("F", "J", PCT)]:
        put(ws, f"{col}{r}", f"='Chain_Ladder'!{src_col}{rc}", color=GREEN, fmt=fmt, border=True,
            bold=(col == "A"))
put(ws, "A20", "Total", bold=True, fill=TOTAL, border=True)
for col, src_col, fmt in [("B", "C", EUR), ("C", "F", EUR), ("D", "E", EUR), ("E", "G", PCT), ("F", "J", PCT)]:
    put(ws, f"{col}20", f"='Chain_Ladder'!{src_col}41", color=GREEN, fmt=fmt, bold=True, fill=TOTAL, border=True)
ws.conditional_formatting.add("F12:F20", CellIsRule(operator="greaterThan", formula=["p_SeuilSP"], fill=RED_FILL,
                                                    font=Font(name=FONT, color="9C0006", bold=True)))
ws.conditional_formatting.add("C12:C19", DataBarRule(start_type="num", start_value=0, end_type="max",
                                                     color="5B9BD5"))

put(ws, "A22", "Par région", bold=True, color="1F3864")
header(ws, 23, 1, ["Région", "Payé (€)", "Paiements", "Sinistres", "Part du payé"])
nreg = len(REGIONS)
for k in range(nreg):
    r = 24 + k
    put(ws, f"A{r}", f"=INDEX(lst_Regions,ROWS($A$24:A{r}))", bold=True, border=True)
    put(ws, f"B{r}", f"=SUMIFS(d_Montant,d_Region,A{r},d_Valide,1,d_Sel,1)", fmt=EUR, border=True)
    put(ws, f"C{r}", f"=COUNTIFS(d_Region,A{r},d_Valide,1,d_Sel,1)", fmt=INT, border=True)
    put(ws, f"D{r}", f"=SUMIFS(d_Nouveau,d_Region,A{r},d_Valide,1,d_Sel,1)", fmt=INT, border=True)
    put(ws, f"E{r}", f'=IFERROR(B{r}/B${24 + nreg},"")', fmt=PCT, border=True)
rt = 24 + nreg
put(ws, f"A{rt}", "Total", bold=True, fill=TOTAL, border=True)
for col, fmt in [("B", EUR), ("C", INT), ("D", INT)]:
    put(ws, f"{col}{rt}", f"=SUM({col}24:{col}{rt - 1})", fmt=fmt, bold=True, fill=TOTAL, border=True)
put(ws, f"E{rt}", f'=IFERROR(B{rt}/B{rt},"")', fmt=PCT, bold=True, fill=TOTAL, border=True)
put(ws, f"A{rt + 2}", "Lecture : la provision est ce qu'il reste à payer sur les sinistres déjà survenus ; "
    "le S/P ultime compare la charge finale estimée aux primes acquises (rouge au-dessus du seuil).",
    italic=True, color=GREY, wrap=True)
ws.merge_cells(f"A{rt + 2}:F{rt + 2}")
ws.row_dimensions[rt + 2].height = 28
widths(ws, {"A": 20, "B": 26, "C": 18, "D": 20, "E": 16, "F": 20})


def style_chart(ch, ttl, ytitle=None, xtitle=None):
    ch.title = ttl
    ch.roundedCorners = False
    ch.legend.overlay = False if ch.legend is not None else None
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    if ytitle:
        ch.y_axis.title = ytitle
    if xtitle:
        ch.x_axis.title = xtitle
    ch.height, ch.width = 7.5, 15


# Histogramme empilé payé + provision
ch1 = BarChart()
ch1.type, ch1.grouping, ch1.overlap = "col", "stacked", 100
ch1.add_data(Reference(ws, min_col=2, max_col=3, min_row=11, max_row=19), titles_from_data=True)
ch1.set_categories(Reference(ws, min_col=1, min_row=12, max_row=19))
style_chart(ch1, "Payé et provision par année de survenance", "€")
ch1.y_axis.numFmt = "#,##0"
ch1.legend.position = "b"
ws.add_chart(ch1, "H3")
# Courbe du S/P ultime
ch2 = LineChart()
ch2.add_data(Reference(ws, min_col=6, min_row=11, max_row=19), titles_from_data=True)
ch2.set_categories(Reference(ws, min_col=1, min_row=12, max_row=19))
style_chart(ch2, "S/P ultime par année de survenance")
ch2.y_axis.numFmt = "0%"
for sr in ch2.series:
    sr.smooth = False
    sr.marker.symbol = "circle"
ch2.legend.position = "b"
ws.add_chart(ch2, "H19")
# Barres du payé par région
ch3 = BarChart()
ch3.type = "bar"
ch3.add_data(Reference(ws, min_col=2, min_row=23, max_row=23 + nreg), titles_from_data=True)
ch3.set_categories(Reference(ws, min_col=1, min_row=24, max_row=23 + nreg))
style_chart(ch3, "Payé par région", "€")
ch3.y_axis.numFmt = "#,##0"
ch3.legend = None
ws.add_chart(ch3, "H35")

# ============================================================================= Sommaire
ws = ws_som
title(ws, "Provisionnement non-vie IARD — méthode Chain-Ladder et tableau de bord",
      "Classeur sans macro · Salomon ATANGANA · L3 MIASHS, Université Paris Nanterre")
put(ws, "A4", "Objectif", bold=True, color="1F3864")
put(ws, "A5", "Partir d'une base brute de paiements de sinistres (Auto, MRH, RC), en contrôler la qualité sans jamais "
    "modifier une ligne, construire les triangles de paiements, estimer la charge ultime et la provision par la méthode "
    "Chain-Ladder, mesurer la sensibilité aux hypothèses et restituer le tout dans un tableau de bord interactif.",
    wrap=True)
ws.merge_cells("A5:D5")
ws.row_dimensions[5].height = 45

put(ws, "A7", "Navigation", bold=True, color="1F3864")
header(ws, 8, 1, ["Onglet", "Rôle"])
nav = [("Tableau_de_bord", "Sélecteurs branche / méthode, 6 indicateurs, tableaux par année et par région, 3 graphiques"),
       ("Paramètres", "Date d'arrêté, facteur de queue, seuil S/P, tolérance, listes nommées"),
       ("Paiements", "Tableau tblPaiements : base brute + colonnes calculées de contrôle"),
       ("Primes", "Tableau tblPrimes : primes acquises par branche et année"),
       ("Contrôles", "Compteurs d'anomalies, lignes exclues, rapprochements, statut global"),
       ("Triangle", "Triangles incrémental et cumulé (SOMME.SI.ENS), diagonale"),
       ("Chain_Ladder", "Coefficients, 3 méthodes, CDF, ultime, provision, S/P"),
       ("Sensibilité", "Provision selon méthode × facteur de queue")]
for k, (sh, role) in enumerate(nav):
    r = 9 + k
    c = put(ws, f"A{r}", f'=HYPERLINK("#\'{sh}\'!A1","{sh}")', color=GREEN, bold=True, border=True)
    c.font = Font(name=FONT, color=GREEN, bold=True, underline="single")
    put(ws, f"B{r}", role, border=True)

put(ws, "A18", "Code couleurs", bold=True, color="1F3864")
legend = [("Texte bleu", "Donnée saisie (base brute, primes, paramètres)", BLUE, None),
          ("Fond jaune", "Hypothèse ou sélecteur modifiable", BLUE, YELLOW),
          ("Texte noir", "Formule", BLACK, None),
          ("Texte vert", "Lien direct vers un autre onglet", GREEN, None)]
for k, (lab, desc, color, fill) in enumerate(legend):
    r = 19 + k
    put(ws, f"A{r}", lab, color=color, fill=fill, bold=True, border=True)
    put(ws, f"B{r}", desc, border=True)

put(ws, "A24", "Hypothèses de travail", bold=True, color="1F3864")
hyp = ["1. Une ligne = un paiement ; année de développement j = année de paiement − année de survenance + 1.",
       "2. Une ligne est exclue (valide = 0) si : montant ≤ 0, paiement avant survenance, paiement après l'arrêté, "
       "branche absente de la liste (faute, espace parasite, vide) ou id_paiement déjà vu. Rien n'est corrigé.",
       "3. Chain-Ladder sur triangles de paiements cumulés 8 × 8 : les cadences passées se reproduisent pour toutes "
       "les années de survenance (stabilité du développement).",
       "4. Facteur de queue q (Paramètres) appliqué après le 8e développement ; q = 1 : aucun paiement après 8 ans. "
       "Hypothèse forte pour la RC, à challenger dans l'onglet Sensibilité. Sans observation pour un facteur, le "
       "facteur neutre 1 est retenu.",
       "5. Primes acquises fournies par branche et année ; aucun chargement, inflation ni actualisation."]
for k, h in enumerate(hyp):
    r = 25 + k
    put(ws, f"A{r}", h, wrap=True)
    ws.merge_cells(f"A{r}:D{r}")
    ws.row_dimensions[r].height = 30

put(ws, "A31", "Interprétation des résultats (arrêté 31/12/2024, q = 1, moyenne pondérée)", bold=True, color="1F3864")
INTERP = [
    "Provisions par sélection : Toutes 4 161 577 € · Auto 798 594 € · MRH 495 094 € · RC 3 107 444 €. "
    "La RC représente 34 % du payé mais 71 % de la somme des provisions par branche : c'est la branche à "
    "développement long (49 % seulement de son ultime est payé, contre 83 % en Auto).",
    "Non-additivité : la somme des trois branches vaut 4 401 131 € ; la provision « Toutes » lui est inférieure de 239 554 € (−5,4 %). "
    "Le triangle global mélange des cadences différentes et pondère chaque facteur par les volumes : la RC, lente "
    "mais minoritaire dans les premières colonnes, voit sa traîne diluée par l'Auto et la MRH, qui se développent vite. "
    "Quand les cadences diffèrent, on provisionne branche par branche puis on additionne.",
    "Sensibilité à la queue : dR/dq = ultime hors queue. Avec q = 1,02, la provision RC augmente de 122 499 €, le plus "
    "fort montant des trois branches (Auto +92 061 €, MRH +51 700 €). L'hypothèse q = 1 (plus aucun paiement après "
    "8 ans) est forte pour la RC, dont le CDF depuis le 1er développement vaut 10,5 : c'est la première hypothèse à challenger.",
    "S/P des années récentes : en 2024, toutes branches, le S/P payé n'est que de 26 % alors que le S/P ultime atteint "
    "97 % (seuil 100 %) : le S/P payé est trompeur tant que l'année n'est pas développée. Un S/P ultime de 97 % signifie "
    "que la sinistralité attendue consomme presque toute la prime, sans marge pour les frais.",
    "La RC est déficitaire : S/P ultime supérieur à 100 % depuis 2019 (139 % en 2023), signalé en rouge. Le chiffre 2024 "
    "(118 %) repose sur un seul développement multiplié par 10,5 : il est très incertain. L'Auto et la MRH restent "
    "autour de 70 %.",
    "Choix de la méthode : en RC, la moyenne simple donne 3 437 699 € (+10,6 % par rapport à la moyenne pondérée), "
    "car elle donne autant de poids à une petite année atypique qu'à une grosse année. La moyenne pondérée est retenue.",
]
for k, txt in enumerate(INTERP):
    r = 32 + k
    put(ws, f"A{r}", txt, wrap=True)
    ws.merge_cells(f"A{r}:D{r}")
    ws.row_dimensions[r].height = 48
put(ws, "A42", "Démonstrations (Partie A)", bold=True, color="1F3864")
put(ws, "A43", "Les démonstrations complètes des trois épreuves figurent dans le README du dépôt GitHub "
    "excel-iard-reserving-dashboard ; l'essentiel est rappelé ci-dessous.", italic=True, color=GREY, wrap=True)
ws.merge_cells("A43:D43")
demo = [
    "Observabilité : j = t − i + 1, donc t = i + j − 1 ; la cellule (i, j) est observable si t ≤ A, soit i + j − 1 ≤ A. "
    "Un triangle 8 × 8 compte 8 + 7 + … + 1 = 36 cellules observées.",
    "NB.SI($A$2:A2;A2) = 1 n'est vrai qu'à la première occurrence (plage qui s'agrandit). Coût : 1 + 2 + … + n = "
    "n(n+1)/2 comparaisons. Sur une base triée : =SI(A2<>A1;1;0), soit n comparaisons.",
    "F(j) = Σ C(i,j+1) / Σ C(i,j) = Σ w(i) f(i,j) avec w(i) = C(i,j) / Σ C(k,j) : moyenne pondérée par les volumes. "
    "La moyenne simple donne le même poids 1/n à une petite année atypique.",
    "U(i) = C(i,d(i)) × F(d(i)) × … × F(7) × q = C(i,d(i)) × CDF(d(i)) ; R(i) = U(i) − C(i,d(i)) ; "
    "1/CDF(j) = part de l'ultime déjà payée au développement j.",
    "R(q) = q × Σ C(i,d(i)) × CDFhq(d(i)) − Σ C(i,d(i)), donc dR/dq = Σ C(i,d(i)) × CDFhq(d(i)) = ultime hors queue : "
    "la queue pèse le plus sur la branche à développement long (RC).",
]
for k, d in enumerate(demo):
    r = 44 + k
    put(ws, f"A{r}", d, wrap=True)
    ws.merge_cells(f"A{r}:D{r}")
    ws.row_dimensions[r].height = 42
widths(ws, {"A": 34, "B": 70, "C": 20, "D": 20})

for sh in wb.worksheets:
    sh.sheet_view.showGridLines = sh.title in ("Paiements", "Primes")
    sh.page_setup.orientation = "landscape"
    sh.page_setup.paperSize = sh.PAPERSIZE_A4
    sh.sheet_properties.pageSetUpPr.fitToPage = True
    sh.page_setup.fitToWidth = 1
    sh.page_setup.fitToHeight = 1 if sh.title == "Tableau_de_bord" else 0
wb.active = 0
wb.save(OUT)
print("écrit", OUT, "lignes", N)
