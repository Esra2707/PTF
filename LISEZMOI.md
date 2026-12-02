# Aurore Invest · Portefeuille sur mesure

*Aurore Invest est une société fictive créée pour le projet de gestion de portefeuille.*

Application web : le client saisit les codes ISIN des actions qui l’intéressent, le montant et la durée de son placement. L’application récupère toute seule les cours sur Yahoo Finance, puis propose la répartition qui donne le meilleur rendement pour une volatilité faible, selon la méthode du cours de gestion de portefeuille.

## Lancer l’application sur son ordinateur

1. Installer Python 3.10 ou plus récent (python.org).
2. Ouvrir un terminal dans ce dossier, puis installer les bibliothèques (une seule fois) :
   ```
   pip install -r requirements.txt
   ```
3. Lancer :
   ```
   streamlit run app.py
   ```
   L’application s’ouvre dans le navigateur, à l’adresse http://localhost:8501. Il faut une connexion internet pour récupérer les cours.

## La mettre en ligne gratuitement (lien à envoyer au professeur)

1. Créer un compte sur github.com, puis un dépôt (par exemple `portefeuille`) et y déposer les 6 fichiers de ce dossier.
2. Aller sur share.streamlit.io, se connecter avec GitHub, cliquer sur « Create app », choisir le dépôt et le fichier `app.py`, puis « Deploy ».
3. Au bout de quelques minutes, l’application a une adresse publique du type `https://portefeuille.streamlit.app`.

## Ce que fait l’application

- Vérifie chaque code ISIN (format et chiffre de contrôle) et retrouve l’action sur Yahoo Finance.
- Télécharge 5 ans de cours, garde le cours de fin de chaque mois et calcule les rendements mensuels, comme le recommande le cours.
- Convertit en euros les actions cotées dans une autre devise (dollar, franc suisse, livre…) avec le taux de change du jour.
- Calcule pour chaque action : rendement, volatilité, ratio de Sharpe, bêta, rentabilité MEDAF, alpha de Jensen, ratios de Treynor et de Sortino.
- Optimise les poids (théorie de Markowitz), sans vente à découvert et avec un poids maximum par action :
  - **Recommandé** : le meilleur ratio de Sharpe, c’est-à-dire le meilleur rendement par point de risque ;
  - **Prudent** : la volatilité la plus faible possible avec un rendement supérieur à celui de l’indice.
- Compare au choix de l’indice de référence (CAC 40, Euro Stoxx 50, S&P 500 ou MSCI World) : tracking error, ratio d’information, bêta, alpha de Jensen.
- Traduit la proposition en euros et en nombre d’actions à acheter, et projette la valeur du placement sur la durée choisie.
- Exporte un dossier Excel complet : données, chaque calcul en formules, statistiques, matrices de covariance et de corrélation, Solveur déjà réglé, comparaison des stratégies, frontière efficiente, suivi face à l’indice, projection, graphiques et méthode du cours.

## Fichiers

- `app.py` : l’interface.
- `calculs.py` : les formules du cours (Markowitz, MEDAF, Sharpe, Sortino, Treynor, Jensen, tracking error).
- `donnees.py` : la récupération des cours et la conversion des devises.
- `export_excel.py` : le dossier Excel complet (formules, Solveur, graphiques).
- `requirements.txt` : les bibliothèques nécessaires.

## Limites

Les chiffres décrivent les 5 dernières années et ne garantissent rien pour l’avenir. Les frais et les impôts ne sont pas pris en compte. Les cours de Yahoo Finance sont des cours de clôture, hors dividendes. Yahoo Finance est une source gratuite et non officielle : si un ISIN n’est pas trouvé, l’application le signale et l’ignore.
