# Reporting RH

Application locale de reporting RH pour analyser quatre volets a partir des fichiers mensuels `Base oracle`, `Paie` et `pntg` :

- effectifs
- masse salariale
- absenteisme
- heures supplementaires

## Principe

La V1 lit les fichiers Excel mensuels presents dans le dossier de travail, les charge dans une base SQLite locale puis expose des tableaux de bord via Streamlit.

L'application est prevue pour monter en charge :

- stockage analytique local separe des Excel
- historique des imports
- index SQLite pour les requetes frequentes
- reconstruction possible de l'entrepot depuis les sources

## Lancer l'application

Depuis `C:\Users\SNAIKI\Documents\Reporting RH` :

```bash
python -m streamlit run app.py
```

Puis ouvrir l'URL affichee par Streamlit.

## Flux de travail

1. Deposer les fichiers mensuels dans le dossier de travail en respectant les noms:
   - `Base oracle MM AAAA.xlsm`
   - `Paie MM AAAA.xlsx`
   - `pntg MM AAAA.xlsx`
2. Ouvrir l'onglet `Qualite & Import`
3. Cliquer sur `Reconstruire l'entrepot analytique`
4. Consulter les volets de reporting

## Structure generee

- `app.py` : interface Streamlit
- `reporting_rh/config.py` : configuration et mappings metier
- `reporting_rh/database.py` : schema SQLite et connexions
- `reporting_rh/ingest.py` : pipeline d'import Excel -> SQLite
- `reporting_rh/metrics.py` : requetes et indicateurs des dashboards
- `app_data/reporting_rh.sqlite` : entrepot local genere par l'application

## Regles V1

- effectif actif = collaborateur present dans `Base oracle` avec `type agent != Ex-employe`
- sorties du mois = collaborateurs marques `Ex-employe`
- masse salariale = rubrique `BRUT IMPOSABLE`
- montant HS = rubriques de paie HS identifiees dans les fichiers
- absenteisme = somme des heures d'evenement `AT`, `IRR`, `MLD`, `RM`, `PES`, `RC`, `MPA` rapportee aux heures travaillees
- heures travaillees = `Heures Normales (Variation)` + `HS 25` + `HS 50` + `HS 100`
- heures sup = somme HS 25 + HS 50 + HS 100 issue du pointage
- hierarchie organisationnelle derivee de `Ent_affect` : site -> entite -> division -> service

## Suite recommandee

- ajouter un module d'import incremental par mois
- enrichir les mappings des codes absence et rubriques de paie
- brancher une base PostgreSQL pour le long historique multi-annees
- ajouter des exports Excel/PDF et des profils utilisateurs
