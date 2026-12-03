# excel-iard-reserving-dashboard

Classeur Excel **sans macro** de **provisionnement non-vie IARD** (Auto, MRH, RC) :

- **contrôle qualité** d'une base brute de 4 310 paiements, sans jamais supprimer ni corriger une ligne ;
- **triangles de paiements** incrémental et cumulé 8 × 8 construits par `SOMME.SI.ENS` ;
- **méthode Chain-Ladder** avec trois méthodes de sélection des facteurs, CDF, ultime, provision et S/P ;
- **sensibilité** de la provision à la méthode et au facteur de queue ;
- **tableau de bord interactif** : choisir la branche ou la méthode recalcule tout le classeur.

Le classeur est le livrable : [`Module4_Provisionnement_IARD.xlsx`](Module4_Provisionnement_IARD.xlsx). Ses résultats sont recalculés indépendamment par un script Python ([`scripts/contre_calcul.py`](scripts/contre_calcul.py)) et concordent à l'euro près sur 48 scénarios.

![Tableau de bord](tableau_de_bord.png)

> **Données.** Base d'examen synthétique (`Module4_Donnees_brutes.xlsx`) : paiements de sinistres 2017-2024 et primes acquises par branche. Elle contient volontairement des anomalies, en nombre non communiqué ; le classeur en détecte 13.

---

## Résultats

Date d'arrêté 31/12/2024, facteur de queue q = 1, montants en euros.

| Sélection | Payé | Provision (moyenne pondérée) | Provision (moyenne simple) | Provision (pondérée 3 dernières années) | S/P ultime |
|---|---:|---:|---:|---:|---:|
| **Toutes** | 8 911 825 | **4 161 577** | 4 216 410 | 4 249 301 | 84,8 % |
| Auto | 3 804 440 | 798 594 | 811 776 | 778 466 | 71,6 % |
| MRH | 2 089 886 | 495 094 | 501 669 | 493 242 | 70,1 % |
| RC | 3 017 499 | 3 107 444 | 3 437 699 | 3 136 794 | **115,5 %** |

**Contrôle qualité** : 4 310 lignes importées, 13 exclues par l'indicateur `valide` (3 montants nuls ou négatifs, 3 paiements antérieurs à la survenance, 2 paiements postérieurs à l'arrêté, 3 branches invalides dont `" RC"` avec un espace parasite, `"Autos"` et une branche vide, 2 doublons d'`id_paiement`), soit 18 493,75 € exclus. Les rapprochements base = triangle incrémental = diagonale du cumulé sont nuls pour les quatre sélections.

**Facteurs retenus** (toutes branches, moyenne pondérée) :

| j → j+1 | 1→2 | 2→3 | 3→4 | 4→5 | 5→6 | 6→7 | 7→8 |
|---|---:|---:|---:|---:|---:|---:|---:|
| F(j) | 1,8616 | 1,2984 | 1,1498 | 1,0969 | 1,0698 | 1,1267 | 1,0281 |

**Sensibilité** (toutes branches, moyenne pondérée) : 4 161 577 € pour q = 1,000 ; 4 226 944 € pour q = 1,005 ; 4 292 311 € pour q = 1,010 ; 4 423 045 € pour q = 1,020 ; 4 553 779 € pour q = 1,030.

### Interprétation

- **La RC porte l'essentiel du risque.** Elle représente 34 % du payé mais 71 % de la somme des provisions par branche : seulement 49 % de son ultime est payé, contre 83 % en Auto. C'est une branche à développement long (CDF depuis le 1er développement : 10,5, contre 2,6 en Auto).
- **Non-additivité.** La somme des trois branches vaut 4 401 131 € ; la provision « Toutes » lui est inférieure de 239 554 € (−5,4 %). Le triangle global mélange des cadences différentes et pondère chaque facteur par les volumes : la traîne de la RC est diluée par l'Auto et la MRH, qui se développent vite. Quand les cadences diffèrent, on provisionne branche par branche puis on additionne.
- **Queue.** Avec q = 1,02, la provision RC augmente de 122 499 €, le plus fort montant des trois branches (Auto +92 061 €, MRH +51 700 €). L'hypothèse q = 1 (plus aucun paiement après 8 ans) est la première à challenger pour la RC.
- **S/P récents.** En 2024, toutes branches, le S/P payé n'est que de 26 % alors que le S/P ultime atteint 97 %. La RC est déficitaire depuis 2019 (S/P ultime 139 % en 2023). Son chiffre 2024 (118 %) repose sur un seul développement multiplié par 10,5 : il est très incertain.
- **Méthode.** En RC, la moyenne simple donne +10,6 % de provision par rapport à la moyenne pondérée : elle donne autant de poids à une petite année atypique qu'à une grosse. La moyenne pondérée est retenue.

---

## Architecture du classeur

| Onglet | Rôle |
|---|---|
| `Sommaire` | Objectif, liens `LIEN_HYPERTEXTE` vers chaque onglet, code couleurs, 5 hypothèses, interprétation, démonstrations |
| `Tableau_de_bord` | Sélecteurs `p_Branche` et `p_Methode` (listes déroulantes), 6 indicateurs, statut des contrôles, tableaux par année et par région, 3 graphiques |
| `Paramètres` | Date d'arrêté, facteur de queue, seuil S/P, nombre d'années récentes, tolérance de rapprochement, listes nommées |
| `Paiements` | Tableau `tblPaiements` : base brute + `an_survenance`, `an_paiement`, `dev`, 5 indicateurs de contrôle, `valide`, `selection`, `nouveau_sinistre` |
| `Primes` | Tableau `tblPrimes` |
| `Contrôles` | Compteur par type d'anomalie, lignes exclues, montant exclu, rapprochements, statut global |
| `Triangle` | Triangles incrémental et cumulé, dév. atteint, diagonale (`INDEX`) |
| `Chain_Ladder` | Coefficients individuels, 3 lignes de facteurs, facteur retenu (`CHOISIR`/`EQUIV`), CDF, cadence, résultats par année |
| `Sensibilité` | Grille 3 méthodes × 5 queues par `SOMMEPROD`, écarts relatifs, contrôle de la case retenue |

Code couleurs : texte **bleu** = donnée saisie ; **fond jaune** = hypothèse ou sélecteur ; texte **noir** = formule ; texte **vert** = lien vers un autre onglet. Aucune valeur saisie en dur dans `Triangle`, `Chain_Ladder` ni le tableau de bord ; toutes les constantes (seuil, tolérance, nombre d'années) sont des noms définis de `Paramètres`.

### Formules clés

```text
c_branche          =SI(ESTNUM(EQUIV(C2;lst_Branches;0));1;0)          ← " RC" et "Autos" ne passent pas
c_unique           =SI(NB.SI(A$2:A2;A2)=1;1;0)
valide             =K2*L2*M2*N2*O2
Triangle (i, j)    =SI($A6+B$5-1<=p_AnneeArrete;
                       SOMME.SI.ENS(d_Montant;d_AnSurv;$A6;d_Dev;B$5;d_Valide;1;d_Sel;1);"")
F(j) pondéré       =SIERREUR(SOMME.SI.ENS(C(j+1);DevAtteint;">="&(j+1)) / SOMME.SI.ENS(C(j);DevAtteint;">="&(j+1));1)
Facteur retenu     =CHOISIR(EQUIV(p_Methode;lst_Methodes;0);pondéré;simple;3 dernières)
CDF(j)             =PRODUIT(F(j):queue)
Sensibilité        =q*SOMMEPROD(Payé;CDFhq_méthode)-SOMME(Payé)
```

Le facteur pondéré porte, au numérateur **et** au dénominateur, sur les seules années dont le développement atteint est au moins j + 1 : c'est le piège éliminatoire de l'épreuve 4.2.

---

## Démonstrations (Partie A)

### Épreuve 4.1 — Import et contrôle qualité

**Observabilité.** On note $`i`$ l'année de survenance, $`t`$ l'année de paiement et $`A`$ l'année d'arrêté. L'année de développement est $`j = t - i + 1`$ (j = 1 pour un paiement dans l'année de survenance). La cellule $`(i, j)`$ correspond aux paiements de l'année $`t = i + j - 1`$ ; elle n'est connue que si ces paiements ont déjà eu lieu :

```math
t \le A \iff i + j - 1 \le A .
```

Pour un triangle 8 × 8 ($`i = A-7, \dots, A`$), l'année $`A-7+k`$ ($`k = 0, \dots, 7`$) est observée sur $`8 - k`$ développements, soit $`8 + 7 + \dots + 1 = \tfrac{8 \times 9}{2} = 36`$ cellules.

**Détection des doublons.** Dans `=SI(NB.SI($A$2:A2;A2)=1;1;0)`, le début de la plage est figé et la fin descend avec la formule : à la ligne $`k`$, `NB.SI` compte les occurrences de l'identifiant dans les lignes 2 à $`k`$. Il vaut 1 à la première apparition, puis 2, 3… pour les suivantes : la formule garde la première occurrence et signale les autres. Coût : la ligne $`k`$ fait $`k - 1`$ comparaisons, soit

```math
\sum_{k=1}^{n} k = \frac{n(n+1)}{2} = O(n^2)
```

(environ 9,3 millions pour 4 310 lignes). Sur une base **triée** par identifiant, les doublons sont adjacents : `=SI(A2<>A1;1;0)` fait une seule comparaison par ligne, soit $`n`$ au total.

**Exclure plutôt que supprimer.** (1) **Traçabilité** : la base reste identique à la source, un auditeur peut rapprocher le nombre de lignes et les montants et voir pourquoi chaque ligne est exclue. (2) **Reproductibilité et réversibilité** : la règle est une formule, appliquée de la même façon à chaque nouvel import ; changer la date d'arrêté réintègre ou exclut automatiquement les bonnes lignes, alors qu'une suppression ou une correction à la main est invisible et impossible à rejouer.

### Épreuve 4.2 — Triangles et Chain-Ladder

**Le facteur Chain-Ladder est une moyenne pondérée.** Soit $`I_j`$ l'ensemble des années où $`C(i, j+1)`$ est observé, et $`f(i,j) = C(i,j+1)/C(i,j)`$. Alors

```math
F_j = \frac{\sum_{i \in I_j} C(i,j+1)}{\sum_{i \in I_j} C(i,j)} = \sum_{i \in I_j} \underbrace{\frac{C(i,j)}{\sum_{k \in I_j} C(k,j)}}_{w_i}\, f(i,j), \qquad w_i \ge 0, \quad \sum_{i \in I_j} w_i = 1 .
```

Les poids sont les volumes cumulés au développement $`j`$. La moyenne simple donne le même poids $`1/|I_j|`$ à chaque année : une petite année atypique (un gros sinistre sur une base faible) y pèse autant qu'une grosse année, alors que la pondération la neutralise. C'est ce qu'on observe en RC (+10,6 % de provision avec la moyenne simple).

**Ultime et provision.** L'année $`i`$ est observée jusqu'à $`d(i) = A - i + 1`$. Chain-Ladder projette $`\hat{C}(i, j+1) = \hat{C}(i,j)\,F_j`$, d'où par récurrence, puis par la queue $`q`$ au-delà du 8e développement :

```math
U(i) = C(i, d(i)) \times F_{d(i)} \times F_{d(i)+1} \times \dots \times F_7 \times q = C(i, d(i)) \times \mathrm{CDF}(d(i)) .
```

La provision est ce qu'il reste à payer : $`R(i) = U(i) - C(i, d(i)) = C(i, d(i))\,\big(\mathrm{CDF}(d(i)) - 1\big)`$. La cadence $`1/\mathrm{CDF}(j)`$ est la part de l'ultime déjà payée au développement $`j`$ (ici 26,5 % au 1er développement, 97,3 % au 7e, toutes branches).

**Non-additivité : exemple à deux branches.** Deux années de survenance, A = année 2.

| | C(1,1) | C(1,2) | C(2,1) | F | Provision année 2 |
|---|---:|---:|---:|---:|---:|
| Branche rapide | 100 | 110 | 100 | 1,10 | 100 × 0,10 = **10** |
| Branche lente | 10 | 30 | 50 | 3,00 | 50 × 2,00 = **100** |
| Total des branches | | | | | **110** |
| Triangle « toutes branches » | 110 | 140 | 150 | 1,27 | 150 × 0,27 = **40,9** |

Le facteur global est dominé par la branche rapide, qui pesait 91 % de l'année 1 ; mais la branche lente pèse 33 % de l'année 2. Le triangle agrégé applique une cadence moyenne calculée sur l'**ancien** mélange de branches à un **nouveau** mélange : la provision globale (40,9) n'est pas la somme des provisions (110). Il n'y a égalité que si les branches ont les mêmes cadences ou un mélange stable dans le temps.

### Épreuve 4.3 — Sensibilité et S/P

**Effet de la queue.** Avec $`\mathrm{CDF}(j) = q\,\mathrm{CDF}^{hq}(j)`$, où $`\mathrm{CDF}^{hq}(j) = F_j \cdots F_7`$ ne dépend pas de $`q`$ :

```math
R(q) = \sum_i \big(U(i) - C(i,d(i))\big) = q \sum_i C(i,d(i))\,\mathrm{CDF}^{hq}(d(i)) - \sum_i C(i,d(i)), \qquad \frac{dR}{dq} = \sum_i C(i,d(i))\,\mathrm{CDF}^{hq}(d(i)) .
```

$`R`$ est affine en $`q`$ et sa pente est l'**ultime hors queue**. Une branche longue comme la RC a des CDF élevés (10,5 au 1er développement) : son ultime, donc sa sensibilité à la queue, est la plus forte, et c'est aussi la branche pour laquelle des paiements après 8 ans sont les plus probables.

**S/P.** S/P payé = payé / primes acquises ; S/P ultime = ultime estimé / primes acquises. Pour une année récente, le payé ne représente qu'une petite partie de la charge (26,5 % au 1er développement) : le S/P payé est mécaniquement faible et donne une image faussement favorable. Un S/P ultime de 97 % sur l'année la plus récente signifie que les sinistres attendus consommeront 97 % des primes : il ne reste que 3 % pour les frais de gestion et d'acquisition, l'année est probablement déficitaire en ratio combiné. Ce chiffre repose en outre sur le plus grand CDF : c'est le moins fiable.

**Pourquoi la provision totale ne suffit pas.** Deux méthodes peuvent donner le même total en se compensant entre années. Contrôles complémentaires : (1) **backtest** : appliquer la méthode à une date d'arrêté antérieure (le classeur accepte le 31/12/2023 sans erreur) et comparer les paiements qu'elle prévoyait pour 2024 aux paiements réellement observés ; (2) **cohérence par année** : % développé décroissant avec l'année de survenance, S/P ultime cohérent avec les années voisines et les primes, analyse des résidus des coefficients individuels $`f(i,j)`$ autour de $`F_j`$.

---

## Vérification

- **Contre-calcul Python** ([`scripts/contre_calcul.py`](scripts/contre_calcul.py)) : mêmes règles de validité, triangles et Chain-Ladder recalculés sans Excel. Sortie : [`results/contre_calcul.txt`](results/contre_calcul.txt).
- **48 scénarios** ([`scripts/verify.py`](scripts/verify.py), sortie [`results/tests_coherence.txt`](results/tests_coherence.txt)) : 4 sélections × 3 méthodes × q ∈ {1 ; 1,02} × arrêté au 31/12/2024 et au 31/12/2023. Pour chacun, le classeur est recalculé par LibreOffice et on vérifie : aucune erreur `#REF!`, `#N/A`, `#DIV/0!` ; provision, payé et facteurs identiques au Python ; statut des contrôles OK ; case de sensibilité retenue = provision de `Chain_Ladder` ; % développé décroissant ; avec q = 1, ultime de l'année la plus ancienne = payé.
- **Comparaison au corrigé de l'examen** : provisions, facteurs et grille de sensibilité identiques. Une différence assumée : le nombre de **sinistres réglés** (2 374 contre 2 376). Ici `nouveau_sinistre` marque la première ligne **valide** de chaque sinistre ; le corrigé marque la première ligne brute et compte donc aussi des sinistres dont aucun paiement n'est valide.

## Reproduire

```bash
pip install -r requirements.txt
python scripts/contre_calcul.py                    # contre-calcul (arrêté 31/12/2024, q = 1)
python scripts/contre_calcul.py Module4_Donnees_brutes.xlsx 2023-12-31 1.02
python scripts/build_workbook.py                   # régénère le classeur à partir de la base brute
RECALC_SCRIPT=chemin/recalc.py python scripts/verify.py   # 48 scénarios (LibreOffice requis)
```

`build_workbook.py` écrit les formules, noms définis, tableaux, validations, mises en forme conditionnelles et graphiques avec `openpyxl` : aucune valeur n'est calculée par Python dans le classeur.

## Limites

- Triangle de **paiements** seulement : pas de provisions dossier par dossier (triangle de charges), donc pas de méthode de Bornhuetter-Ferguson ni de comparaison paiements/charges.
- Chain-Ladder suppose des cadences stables ; aucune mesure d'incertitude (Mack, bootstrap).
- Facteur de queue fixé à dire d'expert ; pas d'inflation ni d'actualisation.
- Données synthétiques d'examen.

---

## Auteur

**Salomon ATANGANA** — L3 MIASHS, parcours Mathématiques appliquées, Université Paris Nanterre
[LinkedIn](https://www.linkedin.com/in/salomonnkoa)

Licence MIT.
