# 🏭 Analyseur d'Arrets & Escalade Production

**Objectif** : la Production ne repare pas ses propres arrets — elle les
subit et doit escalader vers le bon departement (Maintenance, MPC, Ingenierie
Process, IT/Reseau, Qualite, RH...). Cette appli lit n'importe quel fichier
Excel de suivi des arrets, identifie automatiquement **quel departement est
responsable de combien de temps perdu**, genere des **notes d'escalade
pretes a envoyer**, et sort en quelques secondes tout ce qu'un technicien
ferait a la main en plus : Pareto, comparaison des equipes/postes, suivi des
presences, alertes objectifs, tendance, Ishikawa (5M), plan d'action — avec
un rapport Excel complet pret a partager.

## 1. Installation (une seule fois)

```bash
python -m venv venv
source venv/bin/activate        # sous Windows : venv\Scripts\activate
pip install -r requirements.txt
```

## 2. Lancement

```bash
streamlit run app.py
```

Un onglet s'ouvre dans le navigateur (par defaut http://localhost:8501).
Meme principe que ton app Maintenance ("nabnp" / nisrinep) : tu deposes le
fichier, tout se calcule automatiquement.

## 3. Ce que le fichier depose doit contenir

L'appli reconnait automatiquement 2 formats, tant que la structure
"categories + sous-causes" est respectee (comme dans les exports de suivi
d'arrets standards) :

- **Fichier evenementiel (hebdo)** : une feuille avec une ligne
  d'en-tete "Date / Project / Fam / Eq / SH / Per / Total tps d'arret / %DT"
  suivie de blocs par categorie (sous-causes + colonne "Tot" + colonne
  "Com" pour le commentaire), une ligne = un enregistrement.
- **Classeur mensuel multi-feuilles** : une feuille recap `All month`
  (matrice categorie x jour en %DT, avec cibles) + une feuille par jour
  (1, 2, 3... 31) reprenant la meme structure "categories + sous-causes"
  que le format hebdo mais sans colonne Date (la date est deduite du nom
  de la feuille + du mois/annee choisis dans la barre laterale).

Si le classeur mensuel est depose sans cocher **"Analyser le detail par
cause"**, l'appli reste tres rapide en utilisant directement la feuille
recap `All month` (mode "proxy", en % cumule). En cochant la case, elle
parcourt les 31 feuilles-jour pour donner les memes analyses qu'en mode
hebdo, en minutes reelles (equipements, commentaires, Ishikawa detaille) —
un peu plus long mais reste de l'ordre de quelques secondes/dizaines de
secondes.

## 4. Ce que l'appli calcule automatiquement

| Onglet | Contenu |
|---|---|
| 📊 Vue d'ensemble | **Resume executif redige automatiquement** (texte pret a coller dans un mail/rapport) + KPI + repartition |
| 📉 Pareto | Pareto par categorie, par sous-cause, par equipement, **par projet/ligne (ASS)**, mots-cles frequents des commentaires |
| 📨 Escalade Departements | **Coeur de l'outil** : identifie quel departement externe (Maintenance, MPC, Process, IT, Qualite, RH) est responsable de quelle part des arrets, et genere une note (objet + message) prete a copier-coller/envoyer, par departement |
| 👥 Equipes & Presences | Comparaison des equipes/postes (matin/apres-midi/nuit) + suivi des presences (Actif/CTP/ABS/Retards) et taux d'absenteisme, jour par jour |
| 🚨 Alertes Objectifs | **Detection automatique des depassements** Cible vs Reel par categorie et par jour, classes par ecart |
| 📅 Tendance | Evolution journaliere par categorie + carte de chaleur (type Paynter) |
| 🐟 Ishikawa (5M) | Diagramme causes-effet auto-genere a partir du Pareto (classement Machine/Methode/Matiere/Main-d'oeuvre/Milieu) |
| 📝 Plan d'action | Table d'actions proposees sur les causes principales (regle 80/20), a completer (responsable/delai) |
| 📤 Export Excel | Rapport multi-feuilles complet (resume, Pareto, equipes/presences, alertes, tendance, plan d'action) avec graphiques natifs |

Les onglets **Equipes & Presences** et **Alertes Objectifs** s'activent
automatiquement des que le fichier depose contient les colonnes
correspondantes (SH pour les equipes, bloc "Total heures Payees" pour les
presences, cibles dans la feuille "All month" pour les alertes) — rien a
configurer manuellement.

## 5. Structure du code

- `core.py` : toute la logique (parsing, Pareto, Ishikawa, export Excel) —
  aucune dependance a Streamlit, testable en ligne de commande.
- `app.py` : l'interface Streamlit (mise en page, onglets, style), qui
  importe `core.py`.

> ⚠️ Si tu renommes `core.py` (par ex. en `noyau.py`), pense a mettre a
> jour la ligne `from core import (...)` en haut de `app.py` en
> consequence (`from noyau import (...)`), sinon l'appli plantera au
> demarrage avec `ModuleNotFoundError`.

## 6. Pour aller plus loin / adapter

- **Categories differentes** : le mapping Ishikawa (5M) et les suggestions
  d'action sont dans `MAPPING_5M` et `ACTION_TEMPLATES` en haut de
  `core.py` — ajoute simplement une entree si une nouvelle categorie
  apparait dans les fichiers de l'usine.
- **Branding** : couleurs/logo dans la constante `CUSTOM_CSS` de `app.py`.
- **Deploiement partage** (comme pour l'app Maintenance) : meme demarche —
  heberger sur Streamlit Community Cloud, un serveur interne, ou un
  simple `streamlit run` sur un PC dedie accessible sur le reseau
  (`streamlit run app.py --server.address 0.0.0.0`).
- **Robustesse** : la detection de structure se base sur la presence
  d'une ligne d'en-tete "Date"/"Project" avec >=5 colonnes remplies, et
  d'une ligne de categories fusionnees juste au-dessus. Si un futur
  fichier a une mise en page tres differente, il suffit d'ajuster
  `find_header_rows()` dans `core.py`.

## 7. Astuce pour convaincre le departement Production

Prepare une demo courte : depose un fichier reel devant eux, montre le
temps ecoule (quelques secondes), puis le rapport Excel telecharge. C'est
exactement l'argument qui a fait adopter l'app Maintenance — la valeur
n'est pas dans la complexite technique mais dans le temps gagne et la
lisibilite (Pareto + Ishikawa + plan d'action deja structures).
