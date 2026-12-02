"""Outil de gestion de portefeuille : le client saisit ses codes ISIN, son montant et sa durée ;
l'application récupère les cours et propose la meilleure répartition (méthode du cours de gestion de portefeuille)."""
import io
import re

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st

import calculs as C
import donnees as D
import export_excel as X

st.set_page_config(page_title="Aurore Invest · Portefeuille sur mesure", page_icon="🌸", layout="wide")

# Identité visuelle d'Aurore Invest (société fictive du projet)
PLUM, ROSE, GOLD, DUSK, BLUSH, INK = "#7A2E5E", "#E07A9F", "#C99A3B", "#5B4B8A", "#F4B6C2", "#3A1F33"
TEAL, CORAL, SUN, INDIGO, SKY = PLUM, ROSE, GOLD, DUSK, BLUSH  # anciens noms conservés pour le reste du code
PALETTE = [PLUM, ROSE, GOLD, DUSK, BLUSH, "#A26DA8", "#D9A5B3", "#8C5A7A", "#E8C07D", "#6E8BB8"]

import plotly.io as pio
pio.templates["aurore"] = go.layout.Template(layout=dict(
    font=dict(family="DM Sans, sans-serif", color=INK), colorway=PALETTE,
    paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="#FFFFFF",
    title=dict(font=dict(family="Playfair Display, serif", size=20, color=PLUM))))
pio.templates.default = "plotly_white+aurore"

LOGO = f"""<svg width="54" height="54" viewBox="0 0 48 48" xmlns="http://www.w3.org/2000/svg">
<circle cx="24" cy="24" r="24" fill="{PLUM}"/>
<g stroke="{BLUSH}" stroke-width="2.2" stroke-linecap="round">
<line x1="24" y1="9" x2="24" y2="14"/><line x1="13.5" y1="13.5" x2="17" y2="17"/><line x1="34.5" y1="13.5" x2="31" y2="17"/>
<line x1="9" y1="24" x2="13.5" y2="24"/><line x1="39" y1="24" x2="34.5" y2="24"/></g>
<path d="M15 31 A9 9 0 0 1 33 31 Z" fill="{GOLD}"/>
<line x1="10" y1="31.5" x2="38" y2="31.5" stroke="#FFFFFF" stroke-width="2.4" stroke-linecap="round"/>
<line x1="15" y1="36" x2="33" y2="36" stroke="{BLUSH}" stroke-width="1.6" stroke-linecap="round"/></svg>"""

st.markdown(f"""<style>
@import url('https://fonts.googleapis.com/css2?family=Playfair+Display:wght@600;700&family=DM+Sans:wght@400;500;700&display=swap');
.stApp{{background:#FFF8FA}}
.block-container{{padding-top:3.6rem;max-width:1180px}}
[data-testid="stHeader"]{{background:transparent}}
.stApp p,.stApp label,.stApp li,.stApp input,.stApp textarea,.stApp button,.stMarkdown{{font-family:'DM Sans',sans-serif}}
.stApp h1,.stApp h2,.stApp h3{{font-family:'Playfair Display',serif;color:{PLUM}}}
.brand{{display:flex;align-items:center;gap:14px;padding:6px 0 18px;border-bottom:1px solid #F1D5E0;margin-bottom:22px}}
.brand .nm{{font-family:'Playfair Display',serif;font-size:1.65rem;font-weight:700;color:{PLUM};line-height:1}}
.brand .nm em{{font-style:normal;color:{ROSE}}}
.brand .tg{{font-size:.85rem;color:#8C6A7E;letter-spacing:.02em;margin-top:4px}}
.brand .sp{{flex:1}}
.brand .badge{{background:#FBE9F0;color:{PLUM};border-radius:999px;padding:6px 14px;font-size:.85rem;font-weight:500}}
.hero{{background:linear-gradient(120deg,#FBE9F0 0%,#F6DDEA 55%,#EFE3F6 100%);border-radius:22px;padding:30px 32px;margin-bottom:24px;border:1px solid #F1D5E0}}
.hero h1{{font-family:'Playfair Display',serif;color:{PLUM};font-size:2.3rem;margin:0 0 8px;line-height:1.1}}
.hero p{{color:#5E4256;margin:0;font-size:1.05rem;max-width:760px}}
.cards{{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:14px;margin:6px 0 18px}}
.card{{background:#fff;border:1px solid #F1D5E0;border-radius:18px;padding:16px 18px;box-shadow:0 2px 0 #F6E3EB}}
.card i{{display:inline-block;width:10px;height:10px;border-radius:50%;background:var(--c);margin-right:8px}}
.card b{{display:block;font-family:'Playfair Display',serif;font-size:1.9rem;color:{INK};line-height:1.15;margin-top:4px}}
.card span{{color:#8C6A7E;font-size:.9rem}}
.verdict{{border-radius:16px;padding:14px 18px;margin:8px 0 16px;font-size:1.02rem}}
.ok{{background:#FBE9F0;color:{PLUM};border:1px solid #F1D5E0}}
.ko{{background:#FFF1E6;color:#9A4B1C;border:1px solid #F6D9C3}}
.note{{color:#8C6A7E;font-size:.9rem}}
.foot{{margin-top:40px;padding-top:16px;border-top:1px solid #F1D5E0;color:#8C6A7E;font-size:.85rem;text-align:center}}
[data-testid="stForm"]{{background:#fff;border:1px solid #F1D5E0;border-radius:20px}}
/* boutons, curseurs, onglets et cases aux couleurs d'Aurore Invest */
button[kind="primary"],button[kind="primaryFormSubmit"],[data-testid="stBaseButton-primary"],[data-testid="stBaseButton-primaryFormSubmit"]{{background:{PLUM}!important;border-color:{PLUM}!important;color:#fff!important;border-radius:999px!important}}
button[kind="primary"]:hover,button[kind="primaryFormSubmit"]:hover,[data-testid="stBaseButton-primaryFormSubmit"]:hover,[data-testid="stBaseButton-primary"]:hover{{background:{ROSE}!important;border-color:{ROSE}!important}}
[data-testid="stSlider"] [role="group"]{{filter:hue-rotate(-22deg) saturate(.85)}}
[data-testid="stTab"][aria-selected="true"]{{filter:hue-rotate(-30deg) saturate(.8) brightness(.8)}}
[data-testid="stRadioOption"][data-selected="true"] > div{{filter:hue-rotate(-30deg) saturate(.8) brightness(.8)}}
</style>""", unsafe_allow_html=True)

st.markdown(f"""<div class="brand">{LOGO}<div><div class="nm">Aurore <em>Invest</em></div>
<div class="tg">Conseil en investissement · Portefeuilles sur mesure</div></div><div class="sp"></div>
<div class="badge">Espace client</div></div>
<div class="hero"><h1>Votre portefeuille, pensé pour vous</h1>
<p>Indiquez les actions qui vous intéressent par leur code ISIN, le montant et la durée de votre placement.
Nous récupérons les cours et cherchons la répartition qui offre le meilleur rendement pour une volatilité faible.</p></div>""",
            unsafe_allow_html=True)


@st.cache_data(ttl=3600, show_spinner=False)
def charger_cache(codes, indice):
    return D.charger(list(codes), indice)


def cartes(items):
    html = "".join(f'<div class="card" style="--c:{c}"><span><i></i>{l}</span><b>{v}</b></div>' for l, v, c in items)
    st.markdown(f'<div class="cards">{html}</div>', unsafe_allow_html=True)


pc = lambda x, d=1: "–" if x is None or not np.isfinite(x) else f"{x * 100:.{d}f} %".replace(".", ",")
nb = lambda x, d=2: "–" if x is None or not np.isfinite(x) else f"{x:.{d}f}".replace(".", ",")
eur = lambda x: f"{x:,.0f} €".replace(",", " ")

# ---------------------------------------------------------------- saisie du client
with st.form("client"):
    c1, c2 = st.columns([3, 2], gap="large")
    with c1:
        texte = st.text_area(
            "Codes ISIN des actions qui vous intéressent (un par ligne, ou séparés par des virgules)",
            value="FR0000120321\nFR0000073272\nFR0000131104\nUS0378331005\nCH0038863350",
            height=170,
            help="Le code ISIN identifie une action dans le monde entier : 2 lettres de pays, 9 caractères, 1 chiffre de contrôle.",
        )
        st.caption("Exemple de départ : L’Oréal, Safran, BNP Paribas, Apple, Nestlé. Remplacez-les par les vôtres.")
    with c2:
        montant = st.number_input("Montant à investir (€)", min_value=100.0, value=10000.0, step=500.0)
        duree = st.slider("Durée du placement (années)", 1, 30, 5)
        indice = st.selectbox("Indice de référence", list(D.INDICES), index=0,
                              help="CAC 40 pour des actions françaises, Euro Stoxx 50 pour la zone euro, S&P 500 pour les États-Unis, MSCI World pour un mélange mondial.")
        with st.expander("Réglages avancés"):
            plafond = st.slider("Poids maximum sur une seule action", 10, 100, 40, 5, format="%d %%") / 100
            rf = st.number_input("Taux sans risque (%)", value=1.70, step=0.05, format="%.2f",
                                 help="Livret A : 1,70 % depuis le 1er août 2026 (le cours cite le Livret A ou une obligation d’État).") / 100
    lancer = st.form_submit_button("Calculer mon portefeuille", type="primary", width="stretch")

if lancer:
    codes = [c for c in re.split(r"[\s,;]+", texte.upper()) if c]
    invalides = [c for c in codes if not D.isin_valide(c)]
    codes = list(dict.fromkeys(c for c in codes if D.isin_valide(c)))
    if invalides:
        st.warning("Codes ISIN non valides, ignorés : " + ", ".join(invalides))
    if len(codes) < 2:
        st.error("Il faut au moins deux codes ISIN valides pour construire un portefeuille.")
        st.stop()
    with st.spinner("Récupération des cours sur Yahoo Finance…"):
        try:
            st.session_state["data"] = charger_cache(tuple(codes), indice)
        except Exception as e:  # connexion, indice ou devise introuvable
            st.error(f"Les cours n’ont pas pu être récupérés : {e}")
            st.stop()
    st.session_state["params"] = dict(montant=montant, duree=duree, indice=indice, plafond=plafond, rf=rf)

if "data" not in st.session_state:
    st.info("Saisissez vos codes ISIN puis cliquez sur « Calculer mon portefeuille ».")
    st.stop()

data, P = st.session_state["data"], st.session_state["params"]
for a in data["alertes"]:
    st.warning(a)
prix = data["prix"]
if prix.shape[1] < 2:
    st.error("Moins de deux actions ont des cours : ajoutez d’autres codes ISIN.")
    st.stop()
if len(prix) < 25:
    st.warning(f"Seulement {len(prix) - 1} mois de cours en commun : les résultats sont fragiles (le cours recommande 5 ans).")

noms = dict(zip(data["infos"]["ISIN"], data["infos"]["Nom"]))
court = {i: (noms.get(i) or i)[:28] for i in prix.columns}
_vus = pd.Series(list(court.values()))
court = {i: (f"{n} ({i})" if (_vus == n).sum() > 1 else n) for i, n in court.items()}  # noms identiques : on ajoute l’ISIN
R = C.rendements(prix)
ri = C.rendements(data["indice"].to_frame())[data["indice"].name]
rf = P["rf"]
stats = C.statistiques(R, ri, rf)
pf = C.Portefeuille(R, rf)

# ---------------------------------------------------------------- stratégies
mu_i = ri.mean() * 12
w_ms = pf.sharpe_maximal(P["plafond"])
w_prudent = pf.variance_minimale(P["plafond"], rendement_min=mu_i)
prudent_ok = w_prudent is not None
if not prudent_ok:
    w_prudent = pf.variance_minimale(P["plafond"])
strategies = {
    "Recommandé : meilleur ratio de Sharpe": w_ms,
    "Prudent : volatilité la plus faible" + (", en battant l’indice" if prudent_ok else ""): w_prudent,
    "Variance minimale": pf.variance_minimale(1.0),
    "Sharpe maximal sans plafond": pf.sharpe_maximal(1.0),
    "Poids égaux": np.full(pf.n, 1 / pf.n),
}
res = {}
for k, w in strategies.items():
    f = C.face_indice(R, w, ri, rf)
    res[k] = {"w": w, "Rendement": pf.rendement(w), "Volatilité": pf.volatilite(w), "Sharpe": pf.sharpe(w), **f}

choix = st.radio("Profil du client", list(strategies)[:2], horizontal=True,
                 help="Recommandé : le meilleur rendement par point de risque (ratio de Sharpe). Prudent : le risque le plus bas possible tout en gardant un rendement supérieur à celui de l’indice.")
r = res[choix]
w = r["w"]

fr = pf.frontiere(1.0)
try:
    excel = X.construire_excel(prix, data["indice"], court, data["infos"], {**P, "rf": rf},
                               {k: v["w"] for k, v in res.items()}, choix, fr, data["dernier_cours"],
                               data.get("symbole_indice", ""), data.get("taux", []))
except Exception as e:  # l'export ne doit jamais bloquer l'application
    excel = None
    st.warning(f"L’export Excel n’a pas pu être préparé : {e}")


def bouton_excel(cle):
    if excel:
        st.download_button("⬇ Télécharger le dossier Excel complet (données, calculs, Solveur, graphiques)", excel,
                           "portefeuille_analyse_complete.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary", key=cle)


tabs = st.tabs(["Ma proposition", "Comparer les stratégies", "Face à l’indice", "Détail par action", "Méthode du cours"])

# ---------------------------------------------------------------- 1. proposition
with tabs[0]:
    bouton_excel("xl_haut")
    st.caption("Le fichier contient toutes les données, chaque calcul en formules Excel, les matrices de covariance et de corrélation, "
               "le Solveur déjà réglé, la comparaison des stratégies, la frontière efficiente, le suivi face à l’indice, la projection et la méthode du cours.")
    cartes([("Rendement annuel", pc(r["Rendement"]), TEAL), ("Volatilité annuelle", pc(r["Volatilité"]), CORAL),
            ("Ratio de Sharpe", nb(r["Sharpe"]), SUN), (f"Rendement du {P['indice'].split(' (')[0]}", pc(r["Rendement indice"]), INDIGO)])
    bat = r["Rendement"] > r["Rendement indice"]
    st.markdown(f'<div class="verdict {"ok" if bat else "ko"}">{"Le portefeuille a fait mieux que" if bat else "Attention : le portefeuille a fait moins bien que"} '
                f'l’indice sur 5 ans : {pc(r["Rendement"])} par an contre {pc(r["Rendement indice"])}.</div>', unsafe_allow_html=True)
    g1, g2 = st.columns([1, 1.3], gap="large")
    ordre = np.argsort(-w)
    with g1:
        fig = go.Figure(go.Pie(labels=[court[prix.columns[i]] for i in ordre if w[i] > 0], values=[w[i] for i in ordre if w[i] > 0],
                               hole=.55, marker=dict(colors=PALETTE), sort=False, textinfo="percent"))
        fig.update_layout(title="Répartition proposée", height=380, margin=dict(t=50, b=10, l=10, r=10), legend=dict(orientation="h", y=-0.1))
        st.plotly_chart(fig, width="stretch")
    with g2:
        der = data["dernier_cours"]
        lignes = []
        for i in ordre:
            isin = prix.columns[i]
            montant_i = P["montant"] * w[i]
            n_act = int(montant_i // der[isin]) if w[i] > 0 else 0
            lignes.append({"Action": court[isin], "ISIN": isin, "Poids": w[i], "Montant (€)": montant_i,
                           "Dernier cours (€)": der[isin], "Nombre d’actions": n_act})
        alloc = pd.DataFrame(lignes)
        investi = (alloc["Nombre d’actions"] * alloc["Dernier cours (€)"]).sum()
        st.dataframe(alloc.style.format({"Poids": lambda x: pc(x), "Montant (€)": lambda x: f"{x:,.2f}".replace(",", " ").replace(".", ","),
                                        "Dernier cours (€)": lambda x: f"{x:,.2f}".replace(",", " ").replace(".", ",")}),
                     hide_index=True, width="stretch")
        st.caption(f"En actions entières : {eur(investi)} investis, {eur(P['montant'] - investi)} restent disponibles. Cours convertis en euros.")
    # projection sur la durée choisie
    pj = C.projection(P["montant"], r["Rendement"], r["Volatilité"], P["duree"])
    livret = P["montant"] * (1 + rf) ** pj["Année"]
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=pj["Année"], y=pj["Haut"], line=dict(width=0), showlegend=False, hoverinfo="skip"))
    fig.add_trace(go.Scatter(x=pj["Année"], y=pj["Bas"], fill="tonexty", fillcolor="rgba(224,122,159,.18)", line=dict(width=0), name="Fourchette probable"))
    fig.add_trace(go.Scatter(x=pj["Année"], y=pj["Central"], line=dict(color=TEAL, width=3), name="Scénario central"))
    fig.add_trace(go.Scatter(x=pj["Année"], y=livret, line=dict(color=SUN, width=2, dash="dash"), name=f"Taux sans risque ({pc(rf, 2)})"))
    fig.update_layout(title=f"Ce que pourraient devenir {eur(P['montant'])} en {P['duree']} ans", height=380, yaxis_title="€", xaxis_title="Années",
                      margin=dict(t=50, b=10), legend=dict(orientation="h", y=-0.2))
    st.plotly_chart(fig, width="stretch")
    fin = pj.iloc[-1]
    zero = [court[prix.columns[i]] for i in range(pf.n) if w[i] == 0]
    st.markdown(f"**Notre proposition.** Avec cette répartition, {eur(P['montant'])} placés {P['duree']} ans deviendraient environ **{eur(fin['Central'])}** "
                f"si l’avenir ressemblait aux 5 dernières années, avec une fourchette probable de {eur(fin['Bas'])} à {eur(fin['Haut'])}. "
                + (f"{', '.join(zero)} {'reçoivent' if len(zero) > 1 else 'reçoit'} 0 % : {'elles n’améliorent' if len(zero) > 1 else 'elle n’améliore'} pas le couple rendement et risque une fois les autres présentes. " if zero else "")
                + "Les performances passées ne préjugent pas des performances futures ; ni frais ni impôts ne sont pris en compte.")
    if not prudent_ok and choix.startswith("Prudent"):
        st.info("Aucune combinaison de ces actions ne bat l’indice : le profil prudent montre donc simplement la volatilité la plus faible possible.")

# ---------------------------------------------------------------- 2. stratégies
with tabs[1]:
    tab = pd.DataFrame({k: {**{court[c]: v["w"][j] for j, c in enumerate(prix.columns)}, "Rendement": v["Rendement"], "Volatilité": v["Volatilité"],
                            "Ratio de Sharpe": v["Sharpe"], "Tracking error": v["Tracking error"], "Alpha de Jensen": v["Alpha de Jensen"]}
                        for k, v in res.items()})
    st.dataframe(tab.style.format(pc, subset=pd.IndexSlice[[*court.values(), "Rendement", "Volatilité", "Tracking error", "Alpha de Jensen"], :])
                 .format(nb, subset=pd.IndexSlice[["Ratio de Sharpe"], :]), width="stretch")
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=fr["Volatilité"], y=fr["Rendement"], mode="lines", line=dict(color=INK, width=3), name="Frontière efficiente"))
    fig.add_trace(go.Scatter(x=stats["Volatilité annuelle"], y=stats["Rendement annuel"], mode="markers+text", text=[court[c] for c in stats.index],
                             textposition="top center", marker=dict(size=10, color=SKY, line=dict(color=INDIGO, width=1)), name="Chaque action seule"))
    for (k, v), c in zip(res.items(), [TEAL, CORAL, SUN, INDIGO, "#8E6C8A"]):
        fig.add_trace(go.Scatter(x=[v["Volatilité"]], y=[v["Rendement"]], mode="markers", marker=dict(size=15, color=c, line=dict(color="#fff", width=2)), name=k))
    xs = np.linspace(0, max(fr["Volatilité"].max(), stats["Volatilité annuelle"].max()) * 1.05, 20)
    vt = res["Sharpe maximal sans plafond"]
    fig.add_trace(go.Scatter(x=xs, y=rf + vt["Sharpe"] * xs, mode="lines", line=dict(color="#999", dash="dot"), name="Droite de marché des capitaux"))
    fig.update_layout(title="Frontière efficiente de Markowitz", xaxis_title="Volatilité annuelle (risque)", yaxis_title="Rendement annuel",
                      xaxis_tickformat=".0%", yaxis_tickformat=".0%", height=520, legend=dict(orientation="h", y=-0.25))
    st.plotly_chart(fig, width="stretch")
    st.caption("Chaque point de la courbe noire est le portefeuille le moins risqué pour un rendement donné. La droite en pointillés part du taux sans risque et touche la frontière au portefeuille de Sharpe maximal.")

# ---------------------------------------------------------------- 3. indice
with tabs[2]:
    cartes([("Tracking error", pc(r["Tracking error"]), CORAL), ("Ratio d’information", nb(r["Ratio d'information"]), SUN),
            ("Bêta", nb(r["Bêta"]), INDIGO), ("Alpha de Jensen", pc(r["Alpha de Jensen"]), TEAL),
            ("Ratio de Treynor", nb(r["Ratio de Treynor"], 3), SKY), ("Ratio de Sortino", nb(r["Ratio de Sortino"]), "#8E6C8A")])
    cum_p = 100 * (1 + r["serie"]).cumprod()
    cum_i = 100 * (1 + ri).cumprod()
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=cum_p.index, y=cum_p, line=dict(color=TEAL, width=3), name="Portefeuille proposé"))
    fig.add_trace(go.Scatter(x=cum_i.index, y=cum_i, line=dict(color=INDIGO, width=2), name=P["indice"]))
    fig.update_layout(title="100 € investis il y a 5 ans", yaxis_title="€", height=420, legend=dict(orientation="h", y=-0.15))
    st.plotly_chart(fig, width="stretch")
    st.markdown(f"Le bêta de {nb(r['Bêta'])} signifie que le portefeuille bouge en moyenne de {nb(r['Bêta'])} % quand l’indice bouge de 1 %. "
                f"La tracking error de {pc(r['Tracking error'])} mesure l’écart annuel typique avec l’indice. "
                f"L’alpha de Jensen de {pc(r['Alpha de Jensen'])} compare le rendement obtenu à celui que prévoit le MEDAF pour ce bêta : "
                + ("positif, le portefeuille a fait mieux que prévu." if r["Alpha de Jensen"] > 0 else "négatif, le portefeuille a fait moins bien que prévu."))

# ---------------------------------------------------------------- 4. détail
with tabs[3]:
    det = stats.copy()
    det.insert(0, "Action", [court[c] for c in det.index])
    st.dataframe(det.style.format({"Rendement annuel": pc, "Volatilité annuelle": pc, "Ratio de Sharpe": nb, "Bêta": nb,
                                   "Rentabilité MEDAF": pc, "Alpha de Jensen": pc, "Ratio de Treynor": lambda x: nb(x, 3), "Ratio de Sortino": nb}),
                 width="stretch")
    corr = R.corr()
    fig = go.Figure(go.Heatmap(z=corr.values, x=[court[c] for c in corr.columns], y=[court[c] for c in corr.index], zmin=-1, zmax=1,
                               colorscale=[[0, GOLD], [.5, "#ffffff"], [1, PLUM]], text=np.round(corr.values, 2), texttemplate="%{text}"))
    fig.update_layout(title="Matrice de corrélation des rendements mensuels", height=460)
    st.plotly_chart(fig, width="stretch")
    st.markdown("**Données utilisées**")
    st.dataframe(data["infos"], hide_index=True, width="stretch")
    st.caption(f"Source : Yahoo Finance (indice {P['indice']} : {data['symbole_indice']}). Cours de clôture de fin de mois, du {prix.index[0]:%m/%Y} au {prix.index[-1]:%m/%Y}, "
               f"soit {len(R)} rendements mensuels" + (f" ; convertis en euros avec {', '.join('EUR/' + d for d in data['taux'])}." if data["taux"] else "."))
    bouton_excel("xl_detail")


# ---------------------------------------------------------------- 5. méthode
with tabs[4]:
    m1, m2 = st.columns(2, gap="large")
    with m1:
        st.markdown(r"""
**Les données.** Cours de clôture de fin de mois sur 5 ans, comme le recommande le cours (« on travaille généralement avec les rendements mensuels sur une période de 5 ans »), convertis en euros pour les actions étrangères.

**Rendement d’un mois** : $R_t = \dfrac{P_t}{P_{t-1}} - 1$. Rendement annuel = moyenne × 12 ; volatilité annuelle = écart-type × $\sqrt{12}$.

**Markowitz.** Espérance de rentabilité du portefeuille : $E(R_p) = \sum w_i\,E(R_i)$. Sa volatilité dépend des corrélations : $\sigma_p = \sqrt{w^\top \Sigma\, w}$, avec $\Sigma$ la matrice de covariance.

**Ratio de Sharpe** = $(R_p - R_f)\,/\,\sigma_p$ : le rendement obtenu pour chaque point de risque.

**Optimisation.** Les poids qui maximisent le Sharpe, sans vente à découvert, avec un poids maximum par action, et une somme de 100 %. Le profil prudent cherche la volatilité la plus faible avec un rendement supérieur à celui de l’indice.
""")
    with m2:
        st.markdown(r"""
**MEDAF** : $E(R) = R_f + \beta\,(E(R_M) - R_f)$, avec $\beta = \dfrac{\mathrm{Cov}(R, R_M)}{\mathrm{Var}(R_M)}$ et $R_M$ la rentabilité de l’indice.

**Alpha de Jensen** = rentabilité obtenue − rentabilité prévue par le MEDAF. Positif : surperformance.

**Ratio de Treynor** = $(R_p - R_f)\,/\,\beta_p$ : le rendement par unité de risque de marché.

**Ratio de Sortino** = $(R_p - T)\,/\,D_d$, avec $D_d = \sqrt{\dfrac{\sum (R_i - T)^2}{N}\times\dfrac{N}{N-1}}$ pour les seules périodes où $R_i < T$, et $T$ = taux sans risque.

**Tracking error** = écart-type annualisé de (rendement du portefeuille − rendement de l’indice).

**Limites (cours).** Les corrélations ne sont pas constantes, les marchés ne suivent pas toujours une loi normale et les investisseurs ne sont pas toujours rationnels ; les chiffres décrivent le passé.
""")
    st.caption("Lecture du ratio de Sharpe selon le cours : négatif, le risque n’est pas rémunéré ; entre 0 et 1, rémunération insuffisante ; au-dessus de 1, satisfaisant.")

st.markdown('<div class="foot">Aurore Invest · Société fictive créée pour un projet d’études en gestion de portefeuille · '
            'Les performances passées ne préjugent pas des performances futures.</div>', unsafe_allow_html=True)
