from __future__ import annotations

import os
from pathlib import Path

import calendar
import unicodedata


ROOT_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = Path(os.environ.get("REPORTING_RH_DATA_DIR", str(ROOT_DIR / "app_data")))
DB_PATH = Path(os.environ.get("REPORTING_RH_DB_PATH", str(DATA_DIR / "reporting_rh.sqlite")))
RAW_DIR = ROOT_DIR

DATA_DIR.mkdir(parents=True, exist_ok=True)

BASE_PATTERN = "Base oracle"
PAIE_PATTERN = "Paie"
PNTG_PATTERN = "pntg"

GROSS_REPORTING_NAMES = {
    "BRUT IMPOSABLE",
}
NET_REPORTING_NAMES = {
    "NET A PAYER",
}
OVERTIME_REPORTING_NAMES = {
    "HEURES SUPPLEMENTAIRES",
    "REDRESSEMENT MONTANT HEURES SUPPLEMENTAIRES",
}
OVERTIME_ELEMENT_NAMES = {
    "MONTANT_HEURES_SUPP",
    "REDR_RETRO_MONTANT_HEURES_SUPP",
}
OVERTIME_NUMBER_ELEMENTS = {
    "NOMBRE_HEURES_SUP_A25",
    "NOMBRE_HEURES_SUP_A50",
    "NOMBRE_HEURES_SUP_A100",
}
MONTHLY_CATEGORIES = {"PM", "GM", "AP"}
ABSENCE_EVENT_CODES = {"AT", "IRR", "MLD", "RM", "PES", "RC", "MPA"}

ORG_LEVEL_COLUMNS = {
    "Global": None,
    "Site": "org_site",
    "Entite": "org_entite",
    "Division": "org_division",
    "Service": "org_service",
}

MONTH_LABELS = {month: calendar.month_abbr[month] for month in range(1, 13)}


def normalize_key(value: object) -> str:
    if value is None:
        return ""
    text = str(value).replace("\u00a0", " ").replace("�", "e").strip()
    normalized = unicodedata.normalize("NFKD", text)
    ascii_text = "".join(char for char in normalized if not unicodedata.combining(char))
    return " ".join(ascii_text.upper().split())


_PAYROLL_MASS_RULES_RAW = """
AIDE EXCEPTIONNELLE AU LOGEMENT;Indemnites
ALLOCATION ENFANT HANDICAPE;Indemnites
ALLOCATION EXCEPTIONNELLE  DE TRANSFERT;Indemnites
ALLOCATION FORFAITAIRE DE CONGE;Indemnites
ALLOCATION_ACQUISITION_ORDINATEUR;Indemnites
FETES PAYEES;Salaires et Appointements
REDRESSEMENT AIDE EXCEPTIONNELLE AU LOGEMENT;Indemnites
REDRESSEMENT ALLOCATION FORFAITAIRE CONGE;Indemnites
REDRESSEMENT ALLOCATION RENTREE SCOLAIRE;Indemnites
REDRESSEMENT FETES PAYEES;Salaires et Appointements
PRIME NAISSANCE;Primes et Gratifications
HEURES SUPPLEMENTAIRES;Heures Supp.
REDRESSEMENT MONTANT HEURES SUPPLEMENTAIRES;Heures Supp.
INDEMNITE COMPENSATRICE LOGEMENT;Indemnites
INDEMNITE DE LOGEMENT;Indemnites
INDEMNITE DE SCOLARITE;Indemnites
INDEMNITE FORFAITAIRE TRANSPORT;Indemnites
INDEMNITE REPRESENTATION;Indemnites
INDEMNITE TRAVAIL NUIT;Indemnites
MONTANT INDEMNITE DE PANIER;Indemnites
REDRESSEMENT INDEMN. NUIT;Indemnites
REDRESSEMENT INDEMNITE COMPENSATRICE LOGEMENT;Indemnites
REDRESSEMENT INDEMNITE LOGEMENT;Indemnites
REDRESSEMENT INDEMNITE PANIER;Indemnites
80% DE LA BONIFICATION ACTUALISEE;Aide a l'acces a la propriete
BONIFICATION FINANCEMENT BIEN IMMOBILIER;Aide a l'acces a la propriete
MONTANT PRIME DE CONSTRUCTION;Aide a l'acces a la propriete
PART PATRONALE  RCAR COMPLEMENTAIRE;Parts patronales
PART PATRONALE AU TITRE DES ACCIDENTS DE TRAVAIL;Parts patronales
PART PATRONALE AU TITRE DES FRAIS MEIDCAUX;Parts patronales
PART PATRONALE AU TITRE DU REGIME DE RETRAITE RCAR (MENSUELLE);Parts patronales
PART PATRONALE AUTRES PRESTATIONS;Parts patronales
PART PATRONALE COMPLEMENTAIRE AU TITRE DU REGIME DE RETRAITE RCAR (MENSUELLE);Parts patronales
PART PATRONALE GARANTIE DECES INVALIDITE;Parts patronales
PART PATRONALE IFC;Parts patronales
RECORE CNRA PATRONALE;Parts patronales
REDRESSEMENT PART PATRONALE GARANTIE DECES INVALIDITE;Parts patronales
PART PATRONALE CIMR;Parts patronales
REDRESSEMENT INDEMNITE REPRESENTATION;Indemnites
PRIME ASTREINTE;Primes et Gratifications
REDRESSEMENT PRIME ASTREINTE;Primes et Gratifications
PRIME FONCTION POLE INDUSTRIEL;Primes et Gratifications
REDR_RETRO_PRIME_FONCTION;Primes et Gratifications
PRIME RESPONSABILITE;Primes et Gratifications
REDRESSEMENT PRIME DE RESPONSABILITE AP;Primes et Gratifications
PRIME PERFORMANCE;Primes et Gratifications
PRIME_PERFORMANCE;Primes et Gratifications
MAJORATION PFA;Primes et Gratifications
PRIME DE RENDEMENT INFORMATIQUE;Primes et Gratifications
PRIME SPECIALE SURETE;Primes et Gratifications
REDRESSEMENT PRIME INTERESSEMENT;Primes et Gratifications
REDRESSEMENT PRIME SPECIALE SURETE;Primes et Gratifications
REDRESSEMNT DE LA PRIME DE FIN D'ANNEE;Primes et Gratifications
CONGE DECES;Indemnites
DETACHEMENT;Indemnites
DETACHEMENT C.S.P;Indemnites
FORMATION CONTINUE;Indemnites
INDEMNITE COMPLEMENTAIRE;Indemnites
INDEMNITE CONGE ANNUEL;Indemnites
MISSION;Indemnites
PERMISSION EXCEPTIONNELLE AVEC SOLDE;Indemnites
REDRESSEMENT  CONGE DECES;Indemnites
REDRESSEMENT  CONGE EVENEMENT SPORTIF;Indemnites
REDRESSEMENT CONGE DE MARIAGE;Indemnites
REDRESSEMENT CONGE DE PELERINAGE;Indemnites
REDRESSEMENT DETACHEMENT;Indemnites
REDRESSEMENT DETACHEMENT CSP;Indemnites
REDRESSEMENT FORMATION CONTINUE;Indemnites
REDRESSEMENT INDEMNITE COMPLEMENTAIRE;Indemnites
REDRESSEMENT INDEMNITE CONGE ANNUEL;Indemnites
REDRESSEMENT MISSION;Indemnites
REDRESSEMENT SEMINAIRE;Indemnites
AJUSTEMENT ARTICLE 184 DU CT;Salaires et Appointements
HOSPITALISATION SUITE VISITE SYSTEMATIQUE;Salaires et Appointements
INDEMNITE ACCIDENT DE TRAVAIL;Salaires et Appointements
INDEMNITE CONGE DE MATERNITE;Salaires et Appointements
INDEMNITE CONGE PATERNITE;Salaires et Appointements
INDEMNITE MALADIE LONGUE DUREE;Salaires et Appointements
INDEMNITE MALADIE ORDINAIRE;Salaires et Appointements
MONTANT DES HEURES TRAVAILLEES;Salaires et Appointements
MONTANT TOTAL ABSENCES;Salaires et Appointements
REDRESSEMENT  INDEMNITE ACCIDENT DE TRAVAIL;Salaires et Appointements
REDRESSEMENT AJUSTEMENT ARTICLE 184 DU CT;Salaires et Appointements
REDRESSEMENT AJUSTEMENT ARTICLE 184 DU CT  (QUINZAINE);Salaires et Appointements
REDRESSEMENT HOSPITALISATION SUITE VISITE SYSTEMATIQUE;Salaires et Appointements
REDRESSEMENT INDEMNITE MALADIE ORDINAIRE;Salaires et Appointements
REDRESSEMENT MONTANT ABSENCE;Salaires et Appointements
REDRESSEMENT TRAITEMENT MENSUEL;Salaires et Appointements
REDRESSMENT SALAIRE JOURNALIER;Salaires et Appointements
TRAITEMENT MENSUEL;Salaires et Appointements
REDRESSEMENT SAISIE-ARRET;Salaires et Appointements
MONTANT DES HEURES A RETENIR;Salaires et Appointements a Retenir
FRAIS DE VOYAGE;Frais de deplacement
INDEMNITE DEPLACEMENT;Frais de deplacement
"""


def _canonical_category(value: str) -> str:
    v = value.strip()
    # Ensure consistent naming
    mapping = {
        "Salaires et appointements": "Salaires et Appointements",
        "Salaires et Appointements": "Salaires et Appointements",
        "Salaires et Appointements a Retenir": "Salaires et Appointements a Retenir",
        "Frais de deplacement": "Frais de deplacement",
        "Heures Supp.": "Heures Supp.",
        "Indemnites": "Indemnites",
        "Primes et Gratifications": "Primes et Gratifications",
        "Parts patronales": "Parts patronales",
        "Aide a l'acces a la propriete": "Aide a l'acces a la propriete",
    }
    return mapping.get(v, v)


PAYROLL_ELEMENT_CATEGORY: dict[str, str] = {}
for line in _PAYROLL_MASS_RULES_RAW.strip().splitlines():
    if not line.strip() or ";" not in line:
        continue
    element, category = line.split(";", 1)
    PAYROLL_ELEMENT_CATEGORY[normalize_key(element)] = _canonical_category(category)
