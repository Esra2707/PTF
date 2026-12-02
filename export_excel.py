"""Export Excel complet : données, calculs en formules, Solveur pré-réglé, graphiques et justification."""
import io

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference, ScatterChart, Series
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula

TEAL, CORAL, SUN, INDIGO = "7A2E5E", "E07A9F", "C99A3B", "5B4B8A"  # couleurs Aurore Invest (prune, rose, or, violet)
F = "Arial"
f_txt = Font(name=F, size=10)
f_bold = Font(name=F, size=10, bold=True)
f_head = Font(name=F, size=10, bold=True, color="FFFFFF")
f_title = Font(name=F, size=16, bold=True, color=TEAL)
f_sub = Font(name=F, size=10, italic=True, color="8C6A7E")
f_in = Font(name=F, size=10, color="0000FF")
f_link = Font(name=F, size=10, color="008000")
fill_head = PatternFill("solid", fgColor=TEAL)
fill_in = PatternFill("solid", fgColor="FFF2CC")
fill_key = PatternFill("solid", fgColor="FBE9F0")
fill_soft = PatternFill("solid", fgColor="FFF5F8")
thin = Side(style="thin", color="EBCFDC")
grid = Border(left=thin, right=thin, top=thin, bottom=thin)
box = Border(left=Side(style="medium", color=TEAL), right=Side(style="medium", color=TEAL),
             top=Side(style="medium", color=TEAL), bottom=Side(style="medium", color=TEAL))
PCT, PCT2, NUM2, NUM3, NUM4, EURF = "0.0%", "0.00%", "0.00", "0.000", "0.0000", '#,##0.00 "€"'


def _c(ws, ref, v, font=f_txt, fmt=None, fill=None, border=None, align=None):
    c = ws[ref]
    c.value = v
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if border:
        c.border = border
    if align:
        c.alignment = align
    return c


def _h(ws, ref, v):
    return _c(ws, ref, v, f_head, fill=fill_head, border=grid,
              align=Alignment(horizontal="center", vertical="center", wrap_text=True))


def _title(ws, titre, sous_titre):
    ws.sheet_view.showGridLines = False
    _c(ws, "A1", f"Aurore Invest  ·  {titre}", f_title)
    _c(ws, "A2", sous_titre, f_sub)


def _chart_style(ch, titre, x=None, y=None):
    ch.title = titre
    ch.roundedCorners = False
    ch.legend.position = "b"
    ch.legend.overlay = False
    if ch.title is not None:
        ch.title.overlay = False
    if hasattr(ch, "x_axis"):
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        if x:
            ch.x_axis.title = x
        if y:
            ch.y_axis.title = y


def logo_png(taille=256) -> bytes:
    """Logo Aurore Invest (soleil levant doré sur fond prune) en PNG."""
    from PIL import Image, ImageDraw
    k = taille / 48
    im = Image.new("RGBA", (taille, taille), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.ellipse([0, 0, taille - 1, taille - 1], fill="#7A2E5E")
    rose, blanc, w = "#F4B6C2", "#FFFFFF", max(2, int(2.2 * k))
    for x1, y1, x2, y2 in [(24, 9, 24, 14), (13.5, 13.5, 17, 17), (34.5, 13.5, 31, 17), (9, 24, 13.5, 24), (39, 24, 34.5, 24)]:
        d.line([x1 * k, y1 * k, x2 * k, y2 * k], fill=rose, width=w)
    d.pieslice([15 * k, 22 * k, 33 * k, 40 * k], 180, 360, fill="#C99A3B")
    d.line([10 * k, 31.5 * k, 38 * k, 31.5 * k], fill=blanc, width=max(2, int(2.4 * k)))
    d.line([15 * k, 36 * k, 33 * k, 36 * k], fill=rose, width=max(1, int(1.6 * k)))
    out = io.BytesIO()
    im.save(out, "PNG")
    return out.getvalue()


def construire_excel(prix: pd.DataFrame, indice: pd.Series, court: dict, infos: pd.DataFrame, P: dict,
                     strategies: dict, choix: str, frontiere: pd.DataFrame, dernier_cours: pd.Series,
                     symbole_indice: str = "", taux=()) -> bytes:
    """prix : cours mensuels en euros (colonnes = ISIN) ; indice : cours mensuels de l'indice ;
    strategies : {nom: poids} ; choix : stratégie retenue pour le client."""
    isins = list(prix.columns)
    n = len(isins)
    noms = [court[i] for i in isins]
    N = len(prix)                     # nombre de fins de mois
    last = N + 1                      # dernière ligne de données (ligne 2 = premier mois)
    rng_r = lambda col: f"Rendements!${col}$3:${col}${last}"
    cI = L(2 + n)                     # colonne de l'indice dans Cours et Rendements
    wb = Workbook()
    wb.calculation.fullCalcOnLoad = True

    # ------------------------------------------------------------------ Paramètres
    ws = wb.active
    ws.title = "Paramètres"
    _title(ws, "Paramètres du client", "Cellules bleues sur fond jaune : modifiables. Tout le classeur se recalcule.")
    params = [("Montant à investir (€)", P["montant"], EURF, "Montant"),
              ("Durée du placement (années)", P["duree"], "0", "Duree"),
              ("Taux sans risque", P["rf"], "0.00%", "TauxSansRisque"),
              ("Périodes par an (rendements mensuels)", 12, "0", "Periodes"),
              ("Poids maximum par action", P["plafond"], "0%", "PoidsMax"),
              ("Indice de référence", P["indice"], None, None),
              ("Stratégie retenue", choix, None, None)]
    for k, (lab, v, fmt, nom) in enumerate(params, start=4):
        _c(ws, f"A{k}", lab, f_bold)
        _c(ws, f"B{k}", v, f_in, fmt, fill_in, grid)
        if nom:
            wb.defined_names[nom] = DefinedName(nom, attr_text=f"'Paramètres'!$B${k}")
    _c(ws, "C6", "Livret A : 1,70 % depuis le 1er août 2026 (le cours cite le Livret A ou une obligation d’État).", f_sub)
    _c(ws, "C7", "Le cours : « on travaille généralement avec les rendements mensuels sur une période de 5 ans ».", f_sub)
    r0 = 13
    _c(ws, f"A{r0 - 1}", "Actions choisies par le client", f_bold)
    for j, h in enumerate(["Action", "ISIN", "Nom complet", "Symbole Yahoo", "Devise de cotation"]):
        _h(ws, f"{L(j + 1)}{r0}", h)
    inf = infos.set_index("ISIN")
    for k, i in enumerate(isins, start=r0 + 1):
        row = [court[i], i, inf.loc[i, "Nom"], inf.loc[i, "Symbole Yahoo"], inf.loc[i, "Devise"]]
        for j, v in enumerate(row):
            _c(ws, f"{L(j + 1)}{k}", v, border=grid)
    k = r0 + n + 2
    _c(ws, f"A{k}", f"Source des cours : Yahoo Finance (indice : {symbole_indice}). Cours de clôture de fin de mois, hors dividendes"
                    + (f", convertis en euros avec {', '.join('EUR/' + t for t in taux)}." if taux else "."), f_sub)
    for col, w in zip("ABCDE", [40, 16, 40, 16, 18]):
        ws.column_dimensions[col].width = w

    # ------------------------------------------------------------------ Cours
    ws = wb.create_sheet("Cours (€)")
    _h(ws, "A1", "Fin de mois")
    for j, nm in enumerate(noms + [P["indice"]]):
        _h(ws, f"{L(2 + j)}1", nm)
    for r, (d, row) in enumerate(prix.iterrows(), start=2):
        ws.cell(r, 1, d.to_pydatetime()).number_format = "mm/yyyy"
        for j, v in enumerate(list(row.values) + [indice.loc[d]]):
            c = ws.cell(r, 2 + j, float(v))
            c.number_format = "#,##0.00"
            c.font = f_in
    ws.freeze_panes = "B2"
    ws.column_dimensions["A"].width = 12
    for j in range(n + 1):
        ws.column_dimensions[L(2 + j)].width = 16

    # ------------------------------------------------------------------ Rendements
    ws = wb.create_sheet("Rendements")
    _h(ws, "A1", "Fin de mois")
    for j, nm in enumerate(noms + [P["indice"]]):
        _h(ws, f"{L(2 + j)}1", nm)
    _c(ws, "A2", "Rendement du mois = cours du mois / cours du mois précédent − 1 (le premier mois n’a pas de mois précédent).", f_sub)
    for r in range(3, last + 1):
        c = ws.cell(r, 1, f"='Cours (€)'!A{r}")
        c.number_format = "mm/yyyy"
        c.font = f_link
        for j in range(n + 1):
            col = L(2 + j)
            ws.cell(r, 2 + j, f"='Cours (€)'!{col}{r}/'Cours (€)'!{col}{r - 1}-1").number_format = PCT2
    ws.freeze_panes = "B3"
    ws.column_dimensions["A"].width = 12
    for j in range(n + 1):
        ws.column_dimensions[L(2 + j)].width = 16

    # ------------------------------------------------------------------ Statistiques
    ws = wb.create_sheet("Statistiques")
    _title(ws, "Statistiques de chaque action", "Annualisées à partir des rendements mensuels : moyenne × 12, écart-type × √12.")
    lignes = [("Rendement annuel", PCT), ("Volatilité annuelle", PCT), ("Ratio de Sharpe", NUM2), ("Bêta", NUM2),
              ("Rentabilité MEDAF", PCT), ("Alpha de Jensen", PCT), ("Ratio de Treynor", NUM3),
              ("Écart à la baisse annuel (Dd)", PCT), ("Ratio de Sortino", NUM2), ("Covariance avec l’indice (annuelle)", NUM4)]
    _h(ws, "B4", "Indicateur")
    for k, (lab, _) in enumerate(lignes, start=5):
        _c(ws, f"B{k}", lab, f_bold, border=grid)
    T = "TauxSansRisque/Periodes"
    for j in range(n + 1):
        col, src = L(3 + j), L(2 + j)
        r = rng_r(src)
        ri = rng_r(cI)
        _h(ws, f"{col}4", (noms + [P["indice"]])[j])
        fs = [f"=AVERAGE({r})*Periodes", f"=_xlfn.STDEV.S({r})*SQRT(Periodes)", f"=({col}5-TauxSansRisque)/{col}6",
              f"=SLOPE({r},{ri})", f"=TauxSansRisque+{col}8*(${L(3 + n)}$5-TauxSansRisque)", f"={col}5-{col}9",
              f"=({col}5-TauxSansRisque)/{col}8",
              f"=SQRT(SUMPRODUCT(({r}<{T})*({r}-{T})^2)/COUNT({r})*COUNT({r})/(COUNT({r})-1))*SQRT(Periodes)",
              f"=({col}5-TauxSansRisque)/{col}12", f"=_xlfn.COVARIANCE.S({r},{ri})*Periodes"]
        for k, (fx, (_, fmt)) in enumerate(zip(fs, lignes), start=5):
            _c(ws, f"{col}{k}", fx, fmt=fmt, border=grid, fill=fill_soft if j == n else None)
    k = 17
    notes = ["Formules du cours :",
             "• Ratio de Sharpe = (rendement − taux sans risque) ÷ volatilité : le rendement obtenu pour chaque point de risque.",
             "• Bêta = Cov(action, indice) ÷ Var(indice) ; MEDAF : E(R) = Rf + β × (E(RM) − Rf).",
             "• Alpha de Jensen = rendement obtenu − rentabilité prévue par le MEDAF (positif = surperformance).",
             "• Ratio de Treynor = (rendement − Rf) ÷ bêta : rendement par unité de risque de marché.",
             "• Ratio de Sortino = (rendement − T) ÷ Dd, avec Dd = √( Σ(Ri − T)² / N × N/(N−1) ) sur les mois où Ri < T, T = taux sans risque.",
             "• Lecture du Sharpe (cours) : < 0 risque non rémunéré ; 0 à 1 rémunération insuffisante ; > 1 satisfaisant."]
    for t in notes:
        _c(ws, f"B{k}", t, f_bold if t.endswith(":") else f_txt)
        k += 1
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 36
    for j in range(n + 1):
        ws.column_dimensions[L(3 + j)].width = 15

    # ------------------------------------------------------------------ Matrices
    ws = wb.create_sheet("Matrices")
    _title(ws, "Matrices de covariance et de corrélation", "La covariance alimente le calcul du risque du portefeuille ; la corrélation (−1 à +1) se lit plus facilement.")
    rc, rr = 5, 5 + n + 4
    _c(ws, f"A{rc - 1}", "Matrice de covariance annualisée (Σ)", f_bold)
    _c(ws, f"A{rr - 1}", "Matrice de corrélation", f_bold)
    for a in range(n):
        _h(ws, f"{L(2 + a)}{rc}", noms[a])
        _h(ws, f"A{rc + 1 + a}", noms[a])
        _h(ws, f"{L(2 + a)}{rr}", noms[a])
        _h(ws, f"A{rr + 1 + a}", noms[a])
        for b in range(n):
            ra, rb = rng_r(L(2 + a)), rng_r(L(2 + b))
            _c(ws, f"{L(2 + b)}{rc + 1 + a}", f"=_xlfn.COVARIANCE.S({ra},{rb})*Periodes", fmt=NUM4, border=grid)
            _c(ws, f"{L(2 + b)}{rr + 1 + a}", f"=CORREL({ra},{rb})", fmt=NUM2, border=grid)
    zone_corr = f"B{rr + 1}:{L(1 + n)}{rr + n}"
    ws.conditional_formatting.add(zone_corr, ColorScaleRule(start_type="num", start_value=-1, start_color="E8C07D",
                                                            mid_type="num", mid_value=0, mid_color="FFFFFF",
                                                            end_type="num", end_value=1, end_color="C97FA8"))
    COV = f"Matrices!$B${rc + 1}:${L(1 + n)}${rc + n}"
    _c(ws, f"A{rr + n + 2}", "Contrôles : la diagonale de la covariance est égale au carré des volatilités ; la diagonale des corrélations vaut 1 ; les deux matrices sont symétriques.", f_sub)
    ws.column_dimensions["A"].width = 26
    for a in range(n):
        ws.column_dimensions[L(2 + a)].width = 14

    # ------------------------------------------------------------------ Solveur
    ws = wb.create_sheet("Solveur")
    _title(ws, f"Optimisation : {choix}", "Le Solveur modifie les poids (ligne 4) pour maximiser le ratio de Sharpe (B12). Réglages déjà enregistrés.")
    _c(ws, "A3", "Action", f_bold)
    _c(ws, "A4", "Poids", f_bold)
    _c(ws, "A5", "Rendement annuel", f_bold)
    _c(ws, "A6", "Volatilité annuelle", f_bold)
    _c(ws, "A7", "Covariance avec l’indice", f_bold)
    w = np.asarray(strategies[choix])
    for a in range(n):
        col, sc = L(2 + a), L(3 + a)
        _h(ws, f"{col}3", noms[a])
        _c(ws, f"{col}4", round(float(w[a]), 6), f_in, PCT, fill_in, grid)
        _c(ws, f"{col}5", f"=Statistiques!{sc}5", f_link, PCT, border=grid)
        _c(ws, f"{col}6", f"=Statistiques!{sc}6", f_link, PCT, border=grid)
        _c(ws, f"{col}7", f"=Statistiques!{sc}14", f_link, NUM4, border=grid)
    W = f"$B$4:${L(1 + n)}$4"
    cs = L(2 + n)
    _h(ws, f"{cs}3", "Somme")
    _c(ws, f"{cs}4", f"=SUM({W})", f_bold, PCT, border=grid)
    rows = [(10, "Rendement du portefeuille", f"=SUMPRODUCT({W},$B$5:${L(1 + n)}$5)", PCT2),
            (11, "Volatilité du portefeuille √(w Σ wᵀ)", ArrayFormula("B11", f"=SQRT(SUMPRODUCT(MMULT({W},{COV}),{W}))"), PCT2),
            (12, "Ratio de Sharpe (objectif du Solveur)", "=(B10-TauxSansRisque)/B11", NUM3),
            (13, "Poids maximum autorisé", "=PoidsMax", "0%"),
            (14, "Rendement de l’indice", f"=Statistiques!{L(3 + n)}5", PCT2),
            (15, "Tracking error (calcul matriciel)", ArrayFormula("B15", f"=SQRT(MAX(0,SUMPRODUCT(MMULT({W},{COV}),{W})-2*SUMPRODUCT({W},$B$7:${L(1 + n)}$7)+Statistiques!{L(3 + n)}6^2))"), PCT2),
            (16, "Bêta du portefeuille", f"=SUMPRODUCT({W},$B$7:${L(1 + n)}$7)/Statistiques!{L(3 + n)}6^2", NUM2),
            (17, "Alpha de Jensen", "=B10-(TauxSansRisque+B16*(B14-TauxSansRisque))", PCT2),
            (18, "Ratio de Treynor", "=(B10-TauxSansRisque)/B16", NUM3)]
    for r, lab, fx, fmt in rows:
        _c(ws, f"A{r}", lab, f_bold)
        _c(ws, f"B{r}", fx, fmt=fmt, border=box if r in (10, 11, 12) else grid, fill=fill_key if r == 12 else None)
    _c(ws, "A20", "Contrôles", f_bold)
    _c(ws, "A21", "Somme des poids = 100 %")
    _c(ws, "B21", f'=IF(ABS({cs}4-1)<0.0001,"OK","À corriger")', f_bold)
    _c(ws, "A22", "Aucun poids négatif ni au-dessus du plafond")
    _c(ws, "B22", f'=IF(AND(MIN({W})>=-0.000001,MAX({W})<=B13+0.000001),"OK","À corriger")', f_bold)
    _c(ws, "A23", "Volatilité ≤ moyenne pondérée des volatilités (diversification)")
    _c(ws, "B23", f'=IF(B11<=SUMPRODUCT({W},$B$6:${L(1 + n)}$6)+0.0000001,"OK","À vérifier")', f_bold)
    reglages = ["Réglage du Solveur (Données > Solveur) — déjà enregistré dans ce fichier :",
                "• Objectif : $B$12 (ratio de Sharpe), Max.",
                f"• Cellules variables : {W}.",
                f"• Contraintes : ${cs}$4 = 1 (tout est investi) ; {W} <= $B$13 (plafond par action).",
                "• Cocher « Rendre les variables sans contrainte non négatives » : pas de vente à découvert.",
                "• Méthode : GRG non linéaire ; Options > cocher Multidémarrage.",
                "• Profil prudent : objectif $B$11 en Min, et ajouter la contrainte $B$10 >= $B$14 (battre l’indice).",
                "• Relancer depuis d’autres poids de départ : on doit retrouver les mêmes poids."]
    for k, t in enumerate(reglages, start=26):
        _c(ws, f"A{k}", t, f_bold if k == 26 else f_txt)
    ws.column_dimensions["A"].width = 44
    for a in range(n + 1):
        ws.column_dimensions[L(2 + a)].width = 14
    for nm, v in {"solver_ver": "3", "solver_opt": "Solveur!$B$12", "solver_typ": "1", "solver_val": "0",
                  "solver_adj": f"Solveur!{W}", "solver_num": "2", "solver_lhs1": f"Solveur!${cs}$4", "solver_rel1": "2",
                  "solver_rhs1": "1", "solver_lhs2": f"Solveur!{W}", "solver_rel2": "1", "solver_rhs2": "Solveur!$B$13",
                  "solver_neg": "1", "solver_eng": "1"}.items():
        ws.defined_names[nm] = DefinedName(nm, attr_text=v, hidden=True)

    # ------------------------------------------------------------------ Stratégies
    ws = wb.create_sheet("Stratégies")
    _title(ws, "Comparaison des stratégies", "Mêmes actions, poids différents. Chaque ligne est recalculée par formules à partir des poids.")
    entetes = ["Stratégie"] + noms + ["Somme", "Rendement", "Volatilité", "Sharpe", "Tracking error", "Surperformance", "Bêta", "Alpha de Jensen"]
    for j, h in enumerate(entetes):
        _h(ws, f"{L(1 + j)}4", h)
    S0 = 5
    stats_r = f"Statistiques!$C$5:${L(2 + n)}$5"
    cov_i = f"Statistiques!$C$14:${L(2 + n)}$14"
    var_i = f"Statistiques!${L(3 + n)}$6^2"
    r_i = f"Statistiques!${L(3 + n)}$5"
    for k, (nom, ww) in enumerate(strategies.items(), start=S0):
        _c(ws, f"A{k}", nom, f_bold, border=grid, fill=fill_key if nom == choix else None)
        for a in range(n):
            _c(ws, f"{L(2 + a)}{k}", round(float(ww[a]), 6), f_in, PCT, border=grid)
        Wk = f"$B{k}:${L(1 + n)}{k}"
        base = 2 + n
        fx = [f"=SUM({Wk})", f"=SUMPRODUCT({Wk},{stats_r})",
              ArrayFormula(f"{L(base + 2)}{k}", f"=SQRT(SUMPRODUCT(MMULT({Wk},{COV}),{Wk}))"),
              f"=({L(base + 1)}{k}-TauxSansRisque)/{L(base + 2)}{k}",
              ArrayFormula(f"{L(base + 4)}{k}", f"=SQRT(MAX(0,SUMPRODUCT(MMULT({Wk},{COV}),{Wk})-2*SUMPRODUCT({Wk},{cov_i})+{var_i}))"),
              f"={L(base + 1)}{k}-{r_i}", f"=SUMPRODUCT({Wk},{cov_i})/{var_i}",
              f"={L(base + 1)}{k}-(TauxSansRisque+{L(base + 6)}{k}*({r_i}-TauxSansRisque))"]
        fmts = [PCT, PCT2, PCT2, NUM3, PCT2, PCT2, NUM2, PCT2]
        for j, (f_, fm) in enumerate(zip(fx, fmts)):
            _c(ws, f"{L(base + j)}{k}", f_, fmt=fm, border=grid)
    S1 = S0 + len(strategies) - 1
    ki = S1 + 1
    _c(ws, f"A{ki}", P["indice"], f_bold, border=grid, fill=fill_soft)
    _c(ws, f"{L(3 + n)}{ki}", f"={r_i}", f_link, PCT2, border=grid)
    _c(ws, f"{L(4 + n)}{ki}", f"=Statistiques!${L(3 + n)}$6", f_link, PCT2, border=grid)
    _c(ws, f"{L(5 + n)}{ki}", f"=Statistiques!${L(3 + n)}$7", f_link, NUM3, border=grid)
    expl = ["Lecture :",
            "• Recommandé : le meilleur ratio de Sharpe avec un poids maximum par action (le plafond limite l’effet des erreurs d’estimation sur 5 ans de données).",
            "• Prudent : la volatilité la plus faible possible tout en gardant un rendement supérieur à celui de l’indice.",
            "• Variance minimale : le risque le plus bas possible, sans condition de rendement.",
            "• Sharpe maximal sans plafond : montre ce que ferait l’optimisation sans garde-fou (souvent très concentré).",
            "• Poids égaux : point de comparaison, sans optimisation.",
            "• Un poids à 0 % n’est pas une erreur : l’action n’améliore pas le couple rendement-risque une fois les autres présentes (souvent trop corrélée à une action déjà retenue)."]
    for k, t in enumerate(expl, start=ki + 2):
        _c(ws, f"A{k}", t, f_bold if t.endswith(":") else f_txt)
    ws.column_dimensions["A"].width = 46
    for j in range(1, len(entetes)):
        ws.column_dimensions[L(1 + j)].width = 13
    bc = BarChart()
    bc.type = "bar"
    bc.add_data(Reference(ws, min_col=5 + n, min_row=4, max_row=S1), titles_from_data=True)
    bc.set_categories(Reference(ws, min_col=1, min_row=S0, max_row=S1))
    _chart_style(bc, "Ratio de Sharpe par stratégie")
    bc.legend = None
    bc.height, bc.width = 8, 16
    ws.add_chart(bc, f"A{ki + 10}")
    sc = ScatterChart()
    sc.style = 13
    _chart_style(sc, "Rendement et risque des stratégies", "Volatilité annuelle", "Rendement annuel")
    for k in range(S0, S1 + 1):
        s = Series(Reference(ws, min_col=3 + n, min_row=k), Reference(ws, min_col=4 + n, min_row=k), title_from_data=False, title=list(strategies)[k - S0])
        s.marker.symbol = "circle"
        s.marker.size = 10
        _coul = [TEAL, CORAL, SUN, INDIGO, "A26DA8"][(k - S0) % 5]
        s.marker.graphicalProperties.solidFill = _coul
        s.marker.graphicalProperties.line.solidFill = _coul
        s.graphicalProperties.line.noFill = True
        sc.series.append(s)
    sc.x_axis.number_format = "0%"
    sc.y_axis.number_format = "0%"
    sc.height, sc.width = 8, 16
    ws.add_chart(sc, f"J{ki + 10}")

    # ------------------------------------------------------------------ Frontière
    ws = wb.create_sheet("Frontière efficiente")
    _title(ws, "Frontière efficiente de Markowitz", "Pour chaque rendement visé, la volatilité la plus faible possible (calculée par l’application, sans plafond).")
    _h(ws, "A4", "Volatilité")
    _h(ws, "B4", "Rendement")
    for k, (_, row) in enumerate(frontiere.iterrows(), start=5):
        _c(ws, f"A{k}", float(row["Volatilité"]), fmt=PCT2, border=grid)
        _c(ws, f"B{k}", float(row["Rendement"]), fmt=PCT2, border=grid)
    fe = 4 + len(frontiere)
    _h(ws, "D4", "Action")
    _h(ws, "E4", "Volatilité")
    _h(ws, "F4", "Rendement")
    for a in range(n):
        k = 5 + a
        _c(ws, f"D{k}", noms[a], border=grid)
        _c(ws, f"E{k}", f"=Statistiques!{L(3 + a)}6", f_link, PCT2, border=grid)
        _c(ws, f"F{k}", f"=Statistiques!{L(3 + a)}5", f_link, PCT2, border=grid)
    k0 = 5 + n + 1
    _h(ws, f"D{k0}", "Stratégie")
    _h(ws, f"E{k0}", "Volatilité")
    _h(ws, f"F{k0}", "Rendement")
    for j, nom in enumerate(strategies, start=1):
        k = k0 + j
        _c(ws, f"D{k}", nom, border=grid)
        _c(ws, f"E{k}", f"=Stratégies!{L(4 + n)}{S0 + j - 1}", f_link, PCT2, border=grid)
        _c(ws, f"F{k}", f"=Stratégies!{L(3 + n)}{S0 + j - 1}", f_link, PCT2, border=grid)
    sc = ScatterChart()
    sc.style = 13
    _chart_style(sc, "Frontière efficiente, actions et stratégies", "Volatilité annuelle (risque)", "Rendement annuel")
    s = Series(Reference(ws, min_col=2, min_row=5, max_row=fe), Reference(ws, min_col=1, min_row=5, max_row=fe), title="Frontière efficiente")
    s.marker.symbol = "none"
    s.smooth = True
    s.graphicalProperties.line.solidFill = "3A1F33"
    s.graphicalProperties.line.width = 28000
    sc.series.append(s)
    s = Series(Reference(ws, min_col=6, min_row=5, max_row=4 + n), Reference(ws, min_col=5, min_row=5, max_row=4 + n), title="Actions seules")
    s.marker.symbol = "circle"
    s.marker.size = 7
    s.marker.graphicalProperties.solidFill = "F4B6C2"
    s.marker.graphicalProperties.line.solidFill = INDIGO
    s.graphicalProperties.line.noFill = True
    sc.series.append(s)
    for j, nom in enumerate(strategies, start=1):
        k = k0 + j
        s = Series(Reference(ws, min_col=6, min_row=k), Reference(ws, min_col=5, min_row=k), title=nom)
        s.marker.symbol = "diamond"
        s.marker.size = 11
        _coul = [TEAL, CORAL, SUN, INDIGO, "A26DA8"][(j - 1) % 5]
        s.marker.graphicalProperties.solidFill = _coul
        s.marker.graphicalProperties.line.solidFill = _coul
        s.graphicalProperties.line.noFill = True
        sc.series.append(s)
    sc.x_axis.number_format = "0%"
    sc.y_axis.number_format = "0%"
    sc.height, sc.width = 11, 20
    ws.add_chart(sc, "H4")
    ws.column_dimensions["D"].width = 40
    for col in "ABEF":
        ws.column_dimensions[col].width = 13

    # ------------------------------------------------------------------ Suivi face à l'indice
    ws = wb.create_sheet("Face à l’indice")
    _title(ws, "Le portefeuille face à l’indice", "Rendement mensuel du portefeuille (poids de l’onglet Solveur) comparé à celui de l’indice.")
    heads = ["Fin de mois", "Portefeuille", P["indice"], "Écart", "100 € portefeuille", "100 € indice"]
    for j, h in enumerate(heads):
        _h(ws, f"{L(1 + j)}4", h)
    _c(ws, "A5", "='Cours (€)'!A2", f_link, "mm/yyyy")
    _c(ws, "E5", 100, fmt="0.00")
    _c(ws, "F5", 100, fmt="0.00")
    for r in range(3, last + 1):
        k = r + 3
        _c(ws, f"A{k}", f"=Rendements!A{r}", f_link, "mm/yyyy")
        _c(ws, f"B{k}", f"=SUMPRODUCT(Solveur!$B$4:${L(1 + n)}$4,Rendements!B{r}:{L(1 + n)}{r})", fmt=PCT2)
        _c(ws, f"C{k}", f"=Rendements!{cI}{r}", f_link, PCT2)
        _c(ws, f"D{k}", f"=B{k}-C{k}", fmt=PCT2)
        _c(ws, f"E{k}", f"=E{k - 1}*(1+B{k})", fmt="0.00")
        _c(ws, f"F{k}", f"=F{k - 1}*(1+C{k})", fmt="0.00")
    e = last + 3
    Rb, Rc, Rd = f"B6:B{e}", f"C6:C{e}", f"D6:D{e}"
    met = [("Rendement annuel du portefeuille", f"=AVERAGE({Rb})*Periodes", PCT2),
           ("Rendement annuel de l’indice", f"=AVERAGE({Rc})*Periodes", PCT2),
           ("Tracking error", f"=_xlfn.STDEV.S({Rd})*SQRT(Periodes)", PCT2),
           ("Surperformance annuelle", f"=AVERAGE({Rd})*Periodes", PCT2),
           ("Ratio d’information", "=K8/K7", NUM2),
           ("Bêta du portefeuille", f"=SLOPE({Rb},{Rc})", NUM2),
           ("Alpha de Jensen", "=K5-(TauxSansRisque+K10*(K6-TauxSansRisque))", PCT2),
           ("Ratio de Treynor", "=(K5-TauxSansRisque)/K10", NUM3),
           ("Ratio de Sortino", f"=(K5-TauxSansRisque)/(SQRT(SUMPRODUCT(({Rb}<TauxSansRisque/Periodes)*({Rb}-TauxSansRisque/Periodes)^2)/COUNT({Rb})*COUNT({Rb})/(COUNT({Rb})-1))*SQRT(Periodes))", NUM2),
           ("Contrôle : égal au rendement de l’onglet Solveur", '=IF(ABS(K5-Solveur!B10)<0.000001,"OK","Écart")', None),
           ("Contrôle : volatilité égale à l’onglet Solveur", f'=IF(ABS(_xlfn.STDEV.S({Rb})*SQRT(Periodes)-Solveur!B11)<0.000001,"OK","Écart")', None),
           ("Verdict", '=IF(K5>K6,"Le portefeuille a fait mieux que l’indice","Le portefeuille a fait moins bien que l’indice")', None)]
    _h(ws, "J4", "Indicateur")
    _h(ws, "K4", "Valeur")
    for k, (lab, fx, fm) in enumerate(met, start=5):
        _c(ws, f"J{k}", lab, f_bold, border=grid)
        _c(ws, f"K{k}", fx, f_bold if fm is None else f_txt, fm, border=box if k in (7, 9, 11) else grid)
    _c(ws, "J18", "La tracking error mesure l’écart annuel typique avec l’indice ; le ratio d’information dit si cet écart a été payant de façon régulière.", f_sub)
    lc = LineChart()
    _chart_style(lc, "Valeur de 100 € investis", None, "€")
    lc.add_data(Reference(ws, min_col=5, max_col=6, min_row=4, max_row=e), titles_from_data=True)
    lc.set_categories(Reference(ws, min_col=1, min_row=5, max_row=e))
    lc.x_axis.number_format = "mm/yyyy"
    lc.height, lc.width = 9, 20
    ws.add_chart(lc, "J20")
    for col, wd in zip("ABCDEFJK", [12, 13, 13, 12, 16, 14, 46, 14]):
        ws.column_dimensions[col].width = wd

    # ------------------------------------------------------------------ Projection
    ws = wb.create_sheet("Projection")
    _title(ws, "Ce que pourrait devenir le placement", "Si l’avenir ressemblait aux 5 dernières années. Fourchette : environ 2 chances sur 3 (± une volatilité).")
    for j, h in enumerate(["Année", "Scénario central", "Bas de fourchette", "Haut de fourchette", "Taux sans risque"]):
        _h(ws, f"{L(1 + j)}4", h)
    for t in range(0, int(P["duree"]) + 1):
        k = 5 + t
        _c(ws, f"A{k}", t, fmt="0", border=grid)
        _c(ws, f"B{k}", f"=Montant*(1+Solveur!$B$10)^A{k}", fmt=EURF, border=grid)
        _c(ws, f"C{k}", f"=Montant*EXP(LN(1+Solveur!$B$10)*A{k}-Solveur!$B$11*SQRT(A{k}))", fmt=EURF, border=grid)
        _c(ws, f"D{k}", f"=Montant*EXP(LN(1+Solveur!$B$10)*A{k}+Solveur!$B$11*SQRT(A{k}))", fmt=EURF, border=grid)
        _c(ws, f"E{k}", f"=Montant*(1+TauxSansRisque)^A{k}", fmt=EURF, border=grid)
    ke = 5 + int(P["duree"])
    lc = LineChart()
    _chart_style(lc, "Projection du placement", "Années", "€")
    lc.add_data(Reference(ws, min_col=2, max_col=5, min_row=4, max_row=ke), titles_from_data=True)
    lc.set_categories(Reference(ws, min_col=1, min_row=5, max_row=ke))
    lc.height, lc.width = 9, 18
    ws.add_chart(lc, "G4")
    for col, wd in zip("ABCDE", [8, 18, 18, 18, 18]):
        ws.column_dimensions[col].width = wd

    # ------------------------------------------------------------------ Méthode
    ws = wb.create_sheet("Méthode")
    _title(ws, "Méthode et justification", "D’après le cours de gestion de portefeuille.")
    txt = [("1. Les données", True),
           ("Cours de clôture de fin de mois sur 5 ans (61 fins de mois, 60 rendements), comme le recommande le cours ; actions étrangères converties en euros.", False),
           ("Source : Yahoo Finance, interrogé automatiquement à partir des codes ISIN du client.", False),
           ("2. La théorie de Markowitz", True),
           ("Espérance de rentabilité du portefeuille : E(Rp) = Σ wi × E(Ri).", False),
           ("Volatilité du portefeuille : σp = √(w Σ wᵀ). Elle dépend des corrélations : c’est l’effet de diversification.", False),
           ("Frontière efficiente : pour chaque niveau de risque, le portefeuille au rendement le plus élevé.", False),
           ("Actif sans risque : la droite tirée depuis le taux sans risque touche la frontière au portefeuille de Sharpe maximal.", False),
           ("3. L’optimisation", True),
           ("Recommandé : maximiser le ratio de Sharpe, sans vente à découvert, avec un poids maximum par action.", False),
           ("Prudent : minimiser la volatilité en gardant un rendement supérieur à celui de l’indice.", False),
           ("4. Le MEDAF et les ratios de performance", True),
           ("Bêta = Cov(R, RM) / Var(RM) ; E(R) = Rf + β (E(RM) − Rf).", False),
           ("Alpha de Jensen, ratios de Treynor et de Sortino, tracking error et ratio d’information : voir les onglets Statistiques et Face à l’indice.", False),
           ("5. Les limites (cours)", True),
           ("Les corrélations ne sont pas constantes dans le temps ; les marchés ne suivent pas toujours une loi normale ; les investisseurs ne sont pas toujours rationnels.", False),
           ("Les chiffres décrivent le passé ; ni frais ni impôts ; cours hors dividendes.", False),
           ("6. Comment vérifier", True),
           ("Tous les calculs sont des formules : modifiez un poids dans l’onglet Solveur ou un paramètre, tout se recalcule.", False),
           ("Relancez le Solveur (Données > Solveur) : il doit retrouver les poids proposés par l’application.", False)]
    for k, (t, b) in enumerate(txt, start=4):
        _c(ws, f"A{k}", t, f_bold if b else f_txt)
    ws.column_dimensions["A"].width = 140

    # ------------------------------------------------------------------ Synthèse (en premier)
    ws = wb.create_sheet("Synthèse", 0)
    _title(ws, "Proposition d’investissement", f"Stratégie retenue : {choix}. Les chiffres viennent des formules des autres onglets.")
    _h(ws, "A4", "Action")
    _h(ws, "B4", "ISIN")
    _h(ws, "C4", "Poids")
    _h(ws, "D4", "Montant (€)")
    _h(ws, "E4", "Dernier cours (€)")
    _h(ws, "F4", "Nombre d’actions")
    for a in range(n):
        k = 5 + a
        _c(ws, f"A{k}", noms[a], f_bold, border=grid)
        _c(ws, f"B{k}", isins[a], border=grid)
        _c(ws, f"C{k}", f"=Solveur!{L(2 + a)}4", f_link, PCT, border=grid)
        _c(ws, f"D{k}", f"=Montant*C{k}", fmt=EURF, border=grid)
        _c(ws, f"E{k}", float(dernier_cours[isins[a]]), f_in, EURF, border=grid)
        _c(ws, f"F{k}", f"=ROUNDDOWN(D{k}/E{k},0)", fmt="0", border=grid)
    kt = 5 + n
    _c(ws, f"A{kt}", "Total", f_bold, border=grid)
    _c(ws, f"C{kt}", f"=SUM(C5:C{kt - 1})", f_bold, PCT, border=grid)
    _c(ws, f"D{kt}", f"=SUMPRODUCT(E5:E{kt - 1},F5:F{kt - 1})", f_bold, EURF, border=grid)
    _c(ws, f"E{kt}", "investis en actions entières", f_sub)
    kk = kt + 2
    kpis = [("Rendement annuel", "=Solveur!B10", PCT2), ("Volatilité annuelle", "=Solveur!B11", PCT2),
            ("Ratio de Sharpe", "=Solveur!B12", NUM2), ("Rendement annuel de l’indice", "=Solveur!B14", PCT2),
            ("Tracking error", "=Solveur!B15", PCT2), ("Bêta", "=Solveur!B16", NUM2), ("Alpha de Jensen", "=Solveur!B17", PCT2),
            (f"Valeur estimée dans {P['duree']} ans", f"=Projection!B{ke}", EURF)]
    _h(ws, f"A{kk}", "Indicateur")
    _h(ws, f"B{kk}", "Valeur")
    for j, (lab, fx, fm) in enumerate(kpis, start=kk + 1):
        _c(ws, f"A{j}", lab, f_bold, border=grid)
        _c(ws, f"B{j}", fx, f_link, fm, border=box if j <= kk + 3 else grid)
    kv = kk + len(kpis) + 2
    _c(ws, f"A{kv}", '=IF(Solveur!B10>Solveur!B14,"✔ Le portefeuille a fait mieux que l’indice sur 5 ans.","✘ Le portefeuille a fait moins bien que l’indice sur 5 ans.")', f_bold)
    _c(ws, f"A{kv + 1}", '="Lecture du Sharpe (cours) : "&IF(Solveur!B12<0,"négatif, le risque n’est pas rémunéré.",IF(Solveur!B12<1,"entre 0 et 1, rémunération modeste du risque.","supérieur à 1, risque bien rémunéré."))')
    _c(ws, f"A{kv + 2}", "Les actions à 0 % n’améliorent pas le couple rendement-risque une fois les autres présentes. Chiffres passés, sans frais ni impôts.", f_sub)
    try:
        from openpyxl.drawing.image import Image as XLImage
        img = XLImage(io.BytesIO(logo_png(120)))
        img.width = img.height = 56
        ws.add_image(img, "H1")
    except Exception:
        pass
    pie = PieChart()
    pie.add_data(Reference(ws, min_col=3, min_row=4, max_row=kt - 1), titles_from_data=True)
    pie.set_categories(Reference(ws, min_col=1, min_row=5, max_row=kt - 1))
    pie.title = "Répartition proposée"
    pie.legend.position = "r"
    pie.legend.overlay = False
    pie.title.overlay = False
    pie.height, pie.width = 9, 13
    ws.add_chart(pie, "H5")
    for col, wd in zip("ABCDEF", [36, 16, 10, 16, 16, 16]):
        ws.column_dimensions[col].width = wd

    for feuille in wb.worksheets:
        feuille.page_setup.orientation = "landscape"
        feuille.sheet_properties.pageSetUpPr.fitToPage = True
        feuille.page_setup.fitToWidth = 1
        feuille.page_setup.fitToHeight = 0
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
