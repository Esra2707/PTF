"""Récupération automatique des cours sur Yahoo Finance à partir des codes ISIN."""
import datetime as dt
import re

import pandas as pd
import yfinance as yf

INDICES = {
    "CAC 40": "^FCHI",
    "Euro Stoxx 50": "^STOXX50E",
    "S&P 500": "^GSPC",
    "MSCI World (ETF iShares URTH)": "URTH",
}


def isin_valide(code: str) -> bool:
    """Contrôle du code ISIN : 2 lettres de pays, 9 caractères, 1 chiffre de contrôle (algorithme de Luhn)."""
    if not re.fullmatch(r"[A-Z]{2}[A-Z0-9]{9}[0-9]", code):
        return False
    chiffres = "".join(str(int(c, 36)) for c in code[:-1])
    total = 0
    for i, ch in enumerate(reversed(chiffres)):
        d = int(ch)
        if i % 2 == 0:
            d *= 2
            if d > 9:
                d -= 9
        total += d
    return (10 - total % 10) % 10 == int(code[-1])


def telecharger(symbole: str, debut: dt.date):
    """Cours de clôture quotidiens d'un titre (ISIN ou symbole Yahoo), sa devise, son nom et son symbole."""
    t = yf.Ticker(symbole)  # yfinance accepte un ISIN et retrouve le symbole boursier
    h = t.history(start=debut.isoformat(), interval="1d", auto_adjust=False)
    if h is None or h.empty:
        return None
    s = h["Close"].copy()
    s.index = pd.to_datetime(s.index).tz_localize(None).normalize()
    try:
        devise = t.fast_info["currency"] or "EUR"
    except Exception:
        devise = "EUR"
    nom = None
    try:
        info = t.info
        nom = info.get("longName") or info.get("shortName")
    except Exception:
        pass
    if devise == "GBp":  # Londres cote en pence
        s, devise = s / 100, "GBP"
    return {"cours": s, "devise": devise.upper(), "nom": nom or symbole, "symbole": t.ticker}


def en_euros(s: pd.Series, devise: str, taux: dict) -> pd.Series:
    if devise == "EUR":
        return s
    fx = taux[devise].reindex(s.index).ffill().bfill()  # EUR/XXX = nombre de XXX pour 1 euro
    return s / fx


def charger(isins, indice: str, annees: int = 5, telecharge=None):
    """Télécharge les actions, l'indice et les taux de change, convertit tout en euros
    et renvoie les cours de fin de mois sur la période commune."""
    telecharge = telecharge or telecharger
    debut = dt.date.today() - dt.timedelta(days=int(365.25 * annees) + 40)
    infos, alertes, series = [], [], {}
    for isin in isins:
        d = telecharge(isin, debut)
        if d is None:
            alertes.append(f"{isin} : aucun cours trouvé sur Yahoo Finance, action ignorée.")
            continue
        infos.append({"ISIN": isin, "Nom": d["nom"], "Symbole Yahoo": d["symbole"], "Devise": d["devise"]})
        series[isin] = d
    ind = telecharge(INDICES[indice], debut)
    if ind is None:
        raise RuntimeError(f"Impossible de télécharger l'indice {indice}.")
    devises = {d["devise"] for d in series.values()} | {ind["devise"]}
    taux = {}
    for dev in sorted(devises - {"EUR"}):
        fx = telecharge(f"EUR{dev}=X", debut)
        if fx is None:
            raise RuntimeError(f"Impossible de télécharger le taux de change EUR/{dev}.")
        taux[dev] = fx["cours"]
    prix = pd.DataFrame({i: en_euros(d["cours"], d["devise"], taux) for i, d in series.items()})
    prix_indice = en_euros(ind["cours"], ind["devise"], taux)
    # cours de fin de mois, puis période commune à tous les titres et à l'indice
    mensuel = prix.resample("ME").last()
    mensuel_i = prix_indice.resample("ME").last()
    tout = mensuel.join(mensuel_i.rename("__indice__"), how="inner").dropna()
    tout = tout.iloc[-(annees * 12 + 1):]  # 5 ans de rendements mensuels = 61 fins de mois
    # dernier cours connu en euros, pour le nombre d'actions à acheter
    dernier = prix.ffill().iloc[-1]
    return {
        "prix": tout.drop(columns="__indice__"),
        "indice": tout["__indice__"],
        "infos": pd.DataFrame(infos),
        "alertes": alertes,
        "dernier_cours": dernier,
        "taux": sorted(taux),
        "symbole_indice": ind["symbole"],
    }
