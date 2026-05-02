from __future__ import annotations

import sqlite3
from contextlib import contextmanager
from typing import Generator

from reporting_rh.config import DB_PATH


def get_connection() -> sqlite3.Connection:
    connection = sqlite3.connect(DB_PATH)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA journal_mode=WAL")
    connection.execute("PRAGMA synchronous=NORMAL")
    return connection


@contextmanager
def connect() -> Generator[sqlite3.Connection, None, None]:
    connection = get_connection()
    try:
        yield connection
        connection.commit()
    finally:
        connection.close()


def initialize_database() -> None:
    with connect() as connection:
        connection.executescript(
            """
            CREATE TABLE IF NOT EXISTS audit_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                at TEXT NOT NULL,
                actor_username TEXT,
                action TEXT NOT NULL,
                target TEXT,
                details TEXT
            );

            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT NOT NULL UNIQUE,
                full_name TEXT,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL,
                allowed_pages TEXT NOT NULL,
                locked_org_level TEXT,
                locked_scope_value TEXT,
                is_active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS login_failures (
                username TEXT PRIMARY KEY,
                failed_attempts INTEGER NOT NULL,
                locked_until TEXT,
                updated_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS import_runs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                source_type TEXT NOT NULL,
                year INTEGER NOT NULL,
                month INTEGER NOT NULL,
                file_name TEXT NOT NULL,
                file_path TEXT NOT NULL,
                file_mtime REAL NOT NULL,
                file_size INTEGER NOT NULL,
                row_count INTEGER NOT NULL,
                imported_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS employees_monthly (
                year INTEGER NOT NULL,
                month INTEGER NOT NULL,
                month_key TEXT NOT NULL,
                matricule TEXT NOT NULL,
                nom TEXT,
                prenom TEXT,
                code_sexe TEXT,
                date_naissance TEXT,
                date_embauche TEXT,
                age INTEGER,
                anciennete INTEGER,
                categorie TEXT,
                category_family TEXT,
                type_paie_source TEXT,
                type_agent TEXT,
                is_active INTEGER NOT NULL,
                is_exit INTEGER NOT NULL,
                regime_retraite TEXT,
                ent_affect TEXT,
                org_site TEXT,
                org_entite TEXT,
                org_division TEXT,
                org_service TEXT,
                entite_gestion TEXT,
                filiale TEXT,
                fonction TEXT,
                poste TEXT,
                statut TEXT,
                adresse TEXT,
                lieu_affect TEXT,
                motif_lic TEXT,
                date_lic TEXT,
                PRIMARY KEY (year, month, matricule)
            );

            CREATE TABLE IF NOT EXISTS payroll_lines (
                year INTEGER NOT NULL,
                month INTEGER NOT NULL,
                month_key TEXT NOT NULL,
                matricule TEXT NOT NULL,
                type_paie TEXT,
                date_paie TEXT,
                statut TEXT,
                entite_gestion TEXT,
                filiale TEXT,
                division_paie TEXT,
                entite_affectation TEXT,
                poste TEXT,
                nom_element TEXT,
                reporting_name TEXT,
                ordre_affichage REAL,
                valeur REAL,
                is_overtime_amount INTEGER NOT NULL,
                is_overtime_hours INTEGER NOT NULL,
                is_gross INTEGER NOT NULL,
                is_net INTEGER NOT NULL,
                payroll_category TEXT,
                in_mass INTEGER NOT NULL DEFAULT 0
            );

            CREATE TABLE IF NOT EXISTS pointage_daily (
                year INTEGER NOT NULL,
                month INTEGER NOT NULL,
                month_key TEXT NOT NULL,
                matricule TEXT NOT NULL,
                nom TEXT,
                prenom TEXT,
                category_label TEXT,
                date_pointage TEXT NOT NULL,
                entite_gestion TEXT,
                direction TEXT,
                sous_direction TEXT,
                departement TEXT,
                service TEXT,
                groupe_gestion TEXT,
                code_evenement TEXT,
                duree_evenement REAL,
                heures_normales_variation REAL,
                hs25_variation REAL,
                hs50_variation REAL,
                hs100_variation REAL,
                heures_a_payer_variation REAL,
                heures_retenir_variation REAL,
                retard_variation REAL,
                jour_retraite_variation REAL,
                jour_fete_variation REAL,
                panier_poste1_variation REAL,
                panier_poste3_variation REAL,
                cycle TEXT,
                rang REAL,
                profil_horaire TEXT,
                libelle_profil_horaire TEXT,
                hs_fete_50 REAL NOT NULL DEFAULT 0,
                hs_fete_100 REAL NOT NULL DEFAULT 0,
                hs_struct_25 REAL NOT NULL DEFAULT 0,
                hs_struct_50 REAL NOT NULL DEFAULT 0,
                hs_conjoncturelle REAL NOT NULL DEFAULT 0,
                absence_hours REAL,
                worked_hours REAL,
                overtime_hours REAL NOT NULL,
                is_absence_day INTEGER NOT NULL,
                is_overtime_day INTEGER NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_employees_period ON employees_monthly (year, month, category_family, entite_gestion);
            CREATE INDEX IF NOT EXISTS idx_employees_matricule ON employees_monthly (matricule, year, month);
            CREATE INDEX IF NOT EXISTS idx_employees_org ON employees_monthly (month_key, org_site, org_entite, org_division, org_service);
            CREATE INDEX IF NOT EXISTS idx_payroll_period ON payroll_lines (year, month, type_paie, entite_gestion);
            CREATE INDEX IF NOT EXISTS idx_payroll_matricule ON payroll_lines (matricule, year, month);
            CREATE INDEX IF NOT EXISTS idx_pointage_period ON pointage_daily (year, month, category_label, entite_gestion);
            CREATE INDEX IF NOT EXISTS idx_pointage_matricule ON pointage_daily (matricule, date_pointage);
            CREATE UNIQUE INDEX IF NOT EXISTS uq_pointage_day ON pointage_daily (month_key, matricule, date_pointage);
            """
        )

        # Lightweight migration: add missing columns if DB already exists.
        cols = {row["name"] for row in connection.execute("PRAGMA table_info(pointage_daily)").fetchall()}
        for name, ddl in (
            ("hs_fete_50", "ALTER TABLE pointage_daily ADD COLUMN hs_fete_50 REAL NOT NULL DEFAULT 0"),
            ("hs_fete_100", "ALTER TABLE pointage_daily ADD COLUMN hs_fete_100 REAL NOT NULL DEFAULT 0"),
            ("hs_struct_25", "ALTER TABLE pointage_daily ADD COLUMN hs_struct_25 REAL NOT NULL DEFAULT 0"),
            ("hs_struct_50", "ALTER TABLE pointage_daily ADD COLUMN hs_struct_50 REAL NOT NULL DEFAULT 0"),
            ("hs_conjoncturelle", "ALTER TABLE pointage_daily ADD COLUMN hs_conjoncturelle REAL NOT NULL DEFAULT 0"),
        ):
            if name not in cols:
                connection.execute(ddl)

        payroll_cols = {row["name"] for row in connection.execute("PRAGMA table_info(payroll_lines)").fetchall()}
        for name, ddl in (
            ("payroll_category", "ALTER TABLE payroll_lines ADD COLUMN payroll_category TEXT"),
            ("in_mass", "ALTER TABLE payroll_lines ADD COLUMN in_mass INTEGER NOT NULL DEFAULT 0"),
        ):
            if name not in payroll_cols:
                connection.execute(ddl)


def reset_database() -> None:
    with connect() as connection:
        connection.executescript(
            """
            DROP TABLE IF EXISTS import_runs;
            DROP TABLE IF EXISTS employees_monthly;
            DROP TABLE IF EXISTS payroll_lines;
            DROP TABLE IF EXISTS pointage_daily;
            """
        )
    initialize_database()
