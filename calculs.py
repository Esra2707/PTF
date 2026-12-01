"""Calculs du portefeuille, d'après le cours de gestion de portefeuille :
rendements mensuels sur 5 ans, théorie de Markowitz, MEDAF, ratios de Sharpe, Sortino, Treynor et alpha de Jensen."""
import numpy as np
import pandas as pd
from scipy.optimize import minimize

PERIODES_PAR_AN = 12  # rendements mensuels, comme le recommande le cours


def rendements(prix: pd.DataFrame) -> pd.DataFrame:
    """Rendement de chaque mois : cours de fin de mois / cours du mois précédent − 1."""
    return prix.pct_change().dropna(how="any")


def ecart_baisse(r: pd.Series, cible_periode: float) -> float:
    """Écart à la baisse du cours : Dd = racine( somme((Ri − T)² pour Ri < T) / N × N / (N − 1) )."""
    n = len(r)
    d = np.minimum(r.values - cible_periode, 0.0)
    return float(np.sqrt((d ** 2).sum() / n * n / (n - 1)))


def statistiques(R: pd.DataFrame, r_indice: pd.Series, rf: float) -> pd.DataFrame:
    """Statistiques annualisées de chaque action."""
    k = PERIODES_PAR_AN
    mu = R.mean() * k
    vol = R.std(ddof=1) * np.sqrt(k)
    var_i = r_indice.var(ddof=1)
    mu_i = r_indice.mean() * k
    lignes = {}
    for c in R.columns:
        beta = R[c].cov(r_indice) / var_i
        dd = ecart_baisse(R[c], rf / k) * np.sqrt(k)
        rmedaf = rf + beta * (mu_i - rf)
        lignes[c] = {
            "Rendement annuel": mu[c],
            "Volatilité annuelle": vol[c],
            "Ratio de Sharpe": (mu[c] - rf) / vol[c],
            "Bêta": beta,
            "Rentabilité MEDAF": rmedaf,
            "Alpha de Jensen": mu[c] - rmedaf,
            "Ratio de Treynor": (mu[c] - rf) / beta,
            "Ratio de Sortino": (mu[c] - rf) / dd if dd > 0 else np.nan,
        }
    return pd.DataFrame(lignes).T


class Portefeuille:
    """Espérance de rentabilité et volatilité d'un portefeuille (formules de Markowitz)."""

    def __init__(self, R: pd.DataFrame, rf: float):
        self.R = R
        self.rf = rf
        self.mu = R.mean().values * PERIODES_PAR_AN
        self.cov = R.cov().values * PERIODES_PAR_AN
        self.n = R.shape[1]

    def rendement(self, w):
        return float(w @ self.mu)

    def volatilite(self, w):
        return float(np.sqrt(max(w @ self.cov @ w, 0.0)))

    def sharpe(self, w):
        return (self.rendement(w) - self.rf) / self.volatilite(w)

    def _optimise(self, objectif, plafond, contraintes=()):
        plafond = max(plafond, 1.0 / self.n)
        bornes = [(0.0, plafond)] * self.n  # pas de vente à découvert
        cons = [{"type": "eq", "fun": lambda w: w.sum() - 1.0}, *contraintes]
        rng = np.random.default_rng(0)
        departs = [np.full(self.n, 1.0 / self.n)] + list(rng.dirichlet(np.ones(self.n), 25))
        meilleur = None
        for x0 in departs:  # plusieurs points de départ, comme le multidémarrage du Solveur
            x0 = np.clip(x0, 0, plafond)
            x0 = x0 / x0.sum()
            res = minimize(objectif, x0, bounds=bornes, constraints=cons, method="SLSQP",
                           options={"ftol": 1e-12, "maxiter": 1000})
            if res.success and (meilleur is None or res.fun < meilleur.fun - 1e-12):
                meilleur = res
        if meilleur is None:
            return None
        w = np.clip(meilleur.x, 0, None)
        w[w < 1e-6] = 0.0
        return w / w.sum()

    def sharpe_maximal(self, plafond=1.0):
        return self._optimise(lambda w: -self.sharpe(w), plafond)

    def variance_minimale(self, plafond=1.0, rendement_min=None):
        cons = []
        if rendement_min is not None:
            cons.append({"type": "ineq", "fun": lambda w: w @ self.mu - rendement_min})
        return self._optimise(lambda w: w @ self.cov @ w, plafond, cons)

    def frontiere(self, plafond=1.0, points=30):
        """Frontière efficiente : pour chaque rendement visé, la volatilité la plus faible possible."""
        wmv = self.variance_minimale(plafond)
        bas = self.rendement(wmv)
        wmax = self._optimise(lambda w: -(w @ self.mu), plafond)
        haut = self.rendement(wmax)
        out = [(self.volatilite(wmv), bas)]
        for t in np.linspace(bas, haut, points)[1:]:
            w = self._optimise(lambda w: w @ self.cov @ w, plafond,
                               [{"type": "eq", "fun": lambda w, t=t: w @ self.mu - t}])
            if w is not None:
                out.append((self.volatilite(w), self.rendement(w)))
        return pd.DataFrame(out, columns=["Volatilité", "Rendement"])


def face_indice(R: pd.DataFrame, w, r_indice: pd.Series, rf: float) -> dict:
    """Comparaison du portefeuille avec l'indice de référence."""
    k = PERIODES_PAR_AN
    rp = R.values @ w
    rp = pd.Series(rp, index=R.index)
    ecart = rp - r_indice
    beta = rp.cov(r_indice) / r_indice.var(ddof=1)
    mu_p, mu_i = rp.mean() * k, r_indice.mean() * k
    te = ecart.std(ddof=1) * np.sqrt(k)
    dd = ecart_baisse(rp, rf / k) * np.sqrt(k)
    return {
        "serie": rp,
        "Rendement indice": mu_i,
        "Volatilité indice": r_indice.std(ddof=1) * np.sqrt(k),
        "Tracking error": te,
        "Surperformance": mu_p - mu_i,
        "Ratio d'information": (mu_p - mu_i) / te if te > 0 else np.nan,
        "Bêta": beta,
        "Alpha de Jensen": mu_p - (rf + beta * (mu_i - rf)),
        "Ratio de Treynor": (mu_p - rf) / beta,
        "Ratio de Sortino": (mu_p - rf) / dd if dd > 0 else np.nan,
    }


def projection(montant: float, rendement: float, volatilite: float, annees: int) -> pd.DataFrame:
    """Valeur du placement année par année : scénario central et fourchette d'environ 2 chances sur 3."""
    t = np.arange(0, annees + 1)
    g = np.log1p(rendement)
    central = montant * np.exp(g * t)
    bas = montant * np.exp(g * t - volatilite * np.sqrt(t))
    haut = montant * np.exp(g * t + volatilite * np.sqrt(t))
    return pd.DataFrame({"Année": t, "Central": central, "Bas": bas, "Haut": haut})
