from __future__ import annotations

from typing import Any

import pandas as pd

from reporting_rh.config import MONTH_LABELS, ORG_LEVEL_COLUMNS
from reporting_rh.database import connect, initialize_database
from reporting_rh.config import PAYROLL_ELEMENT_CATEGORY, normalize_key


ZERO_PLANNED_PROFILES = {"RPJ", "RHJ", "RPN", "RHN"}


def planned_hours_from_profile(values: object) -> pd.Series:
    if isinstance(values, pd.DataFrame):
        series = values.iloc[:, 0] if not values.empty else pd.Series([], dtype=object)
    elif isinstance(values, pd.Series):
        series = values
    else:
        series = pd.Series(values)
    profiles = series.fillna("").astype(str).str.strip().str.upper()
    return profiles.apply(lambda value: 0.0 if value in ZERO_PLANNED_PROFILES else 7.4)


def load_table(query: str, params: tuple = ()) -> pd.DataFrame:
    initialize_database()
    with connect() as connection:
        return pd.read_sql_query(query, connection, params=list(params))


def get_available_periods() -> pd.DataFrame:
    df = load_table(
        """
        SELECT DISTINCT year, month, month_key
        FROM employees_monthly
        ORDER BY year, month
        """
    )
    if df.empty:
        return df
    df["label"] = [f"{int(month):02d}/{int(year)}" for year, month in zip(df["year"], df["month"])]
    return df


def get_all_periods() -> pd.DataFrame:
    df = load_table(
        """
        SELECT DISTINCT month_key,
               CAST(substr(month_key, 1, 4) AS INTEGER) AS year,
               CAST(substr(month_key, 6, 2) AS INTEGER) AS month
        FROM (
            SELECT month_key FROM employees_monthly
            UNION
            SELECT month_key FROM payroll_lines
            UNION
            SELECT month_key FROM pointage_daily
        )
        ORDER BY year, month
        """
    )
    if df.empty:
        return df
    df["label"] = [f"{int(month):02d}/{int(year)}" for year, month in zip(df["year"], df["month"])]
    out = df.loc[:, ["year", "month", "month_key", "label"]].copy()
    return pd.DataFrame(out)


def resolve_scope_column(org_level: str) -> str | None:
    return ORG_LEVEL_COLUMNS.get(org_level)


def get_scope_options(
    month_key: str,
    org_level: str,
    locked_org_level: str | None = None,
    locked_scope_value: str | None = None,
) -> list[str]:
    scope_column = resolve_scope_column(org_level)
    if scope_column is None:
        return ["Global"]

    locked_column = resolve_scope_column(locked_org_level or "") if locked_org_level else None
    where = "month_key = ? AND is_active = 1"
    params: list[object] = [month_key]
    if locked_column and locked_scope_value:
        where += f" AND {locked_column} = ?"
        params.append(locked_scope_value)

    df = load_table(
        f"""
        SELECT DISTINCT {scope_column} AS scope_value
        FROM employees_monthly
        WHERE {where}
        ORDER BY {scope_column}
        """,
        tuple(params),
    )
    return [value for value in df["scope_value"].tolist() if value]


def get_default_scope_value(
    month_key: str,
    org_level: str,
    locked_org_level: str | None = None,
    locked_scope_value: str | None = None,
) -> str | None:
    scope_column = resolve_scope_column(org_level)
    if scope_column is None:
        return "Global"
    locked_column = resolve_scope_column(locked_org_level or "") if locked_org_level else None
    where = "month_key = ? AND is_active = 1"
    params: list[object] = [month_key]
    if locked_column and locked_scope_value:
        where += f" AND {locked_column} = ?"
        params.append(locked_scope_value)
    df = load_table(
        f"""
        SELECT {scope_column} AS scope_value, COUNT(*) AS c
        FROM employees_monthly
        WHERE {where}
        GROUP BY {scope_column}
        ORDER BY c DESC
        LIMIT 1
        """,
        tuple(params),
    )
    if df.empty:
        return None
    value = df.loc[0, "scope_value"]
    return str(value) if value else None


def apply_scope(
    df: pd.DataFrame,
    org_level: str,
    scope_value: str | None,
    locked_org_level: str | None = None,
    locked_scope_value: str | None = None,
) -> pd.DataFrame:
    locked_column = resolve_scope_column(locked_org_level or "") if locked_org_level else None
    if locked_column and locked_scope_value and locked_column in df.columns:
        df = pd.DataFrame(df[df[locked_column] == locked_scope_value].copy())

    scope_column = resolve_scope_column(org_level)
    if scope_column is None or not scope_value or scope_value == "Global":
        return df.copy()
    filtered = df[df[scope_column] == scope_value].copy()
    return pd.DataFrame(filtered)


def next_scope_column(org_level: str) -> str:
    mapping = {
        "Global": "org_entite",
        "Site": "org_entite",
        "Entite": "org_division",
        "Division": "org_service",
        "Service": "org_service",
    }
    return mapping.get(org_level, "org_entite")


def month_keys_ytd(selected_month_key: str) -> list[str]:
    year = int(selected_month_key[:4])
    month = int(selected_month_key[5:7])
    return [f"{year:04d}-{m:02d}" for m in range(1, month + 1)]


def load_employee_org(month_key: str) -> pd.DataFrame:
    return load_table(
        """
        SELECT month_key, matricule, ent_affect, org_site, org_entite, org_division, org_service, category_family, categorie, type_agent, is_active
        FROM employees_monthly
        WHERE month_key = ?
        """,
        (month_key,),
    )


def _month_scaffold(year: int, selected_month: int) -> pd.DataFrame:
    rows = []
    for month in range(1, 13):
        month_key = f"{year:04d}-{month:02d}"
        rows.append(
            {
                "year": year,
                "month": month,
                "month_key": month_key,
                "label": f"{MONTH_LABELS[month]}",
                "visible": month <= selected_month,
            }
        )
    return pd.DataFrame(rows)


def overview_monthly(
    selected_month_key: str,
    org_level: str = "Global",
    scope_value: str | None = None,
    locked_org_level: str | None = None,
    locked_scope_value: str | None = None,
) -> pd.DataFrame:
    year = int(selected_month_key[:4])
    selected_month = int(selected_month_key[5:7])

    employees = load_table(
        """
        SELECT month_key, year, month, matricule, is_active, is_exit, category_family,
               org_site, org_entite, org_division, org_service
        FROM employees_monthly
        WHERE year = ?
        """,
        (year,),
    )
    employees = apply_scope(employees, org_level, scope_value, locked_org_level, locked_scope_value)

    employee_monthly = (
        employees.groupby(["month_key", "year", "month"], dropna=False)
        .agg(
            effectif_actif=("is_active", "sum"),
            sorties=("is_exit", "sum"),
            tamca=("category_family", lambda s: int((s == "TAMCA").sum())),
            oe=("category_family", lambda s: int((s == "OE").sum())),
        )
        .reset_index()
    )

    active_sets = {}
    for month_key, group in employees[employees["is_active"] == 1].groupby("month_key"):
        active_sets[month_key] = set(group["matricule"])

    payroll = load_table(
        """
        SELECT p.month_key, p.year, p.month, p.matricule, p.nom_element, p.reporting_name, p.valeur,
               p.payroll_category, p.in_mass,
               e.org_site, e.org_entite, e.org_division, e.org_service
        FROM payroll_lines p
        LEFT JOIN employees_monthly e
          ON p.month_key = e.month_key AND p.matricule = e.matricule
        WHERE p.year = ?
        """,
        (year,),
    )
    payroll = apply_scope(payroll, org_level, scope_value, locked_org_level, locked_scope_value)
    if "in_mass" not in payroll.columns:
        payroll["in_mass"] = 0
    if "payroll_category" not in payroll.columns:
        payroll["payroll_category"] = ""
    if not payroll.empty and payroll["in_mass"].sum() == 0:
        # Backfill categorization if data predates the new rule
        def _cat(row):
            rn = normalize_key(row.get("reporting_name"))
            ne = normalize_key(row.get("nom_element"))
            cat = PAYROLL_ELEMENT_CATEGORY.get(rn) or PAYROLL_ELEMENT_CATEGORY.get(ne)
            return cat or ""

        payroll["payroll_category"] = payroll.apply(_cat, axis=1)
        payroll["in_mass"] = (payroll["payroll_category"] != "").astype(int)
    payroll_monthly = (
        payroll.groupby(["month_key", "year", "month"], dropna=False)
        .agg(masse_salariale=("valeur", lambda s: s[payroll.loc[s.index, "in_mass"] == 1].sum()))
        .reset_index()
    )

    pointage = load_table(
        """
        SELECT p.month_key, p.year, p.month, p.matricule, p.absence_hours, p.worked_hours, p.overtime_hours, p.profil_horaire,
               e.org_site, e.org_entite, e.org_division, e.org_service
        FROM pointage_daily p
        LEFT JOIN employees_monthly e
          ON p.month_key = e.month_key AND p.matricule = e.matricule
        WHERE p.year = ?
        """,
        (year,),
    )
    pointage = apply_scope(pointage, org_level, scope_value, locked_org_level, locked_scope_value)
    if not pointage.empty:
        pointage["planned_hours"] = planned_hours_from_profile(pd.Series(pointage["profil_horaire"]))
    else:
        pointage["planned_hours"] = 0.0
    pointage_monthly = (
        pointage.groupby(["month_key", "year", "month"], dropna=False)
        .agg(
            absence_hours=("absence_hours", "sum"),
            worked_hours=("worked_hours", "sum"),
            heures_sup=("overtime_hours", "sum"),
            planned_hours=("planned_hours", "sum"),
        )
        .reset_index()
    )
    pointage_monthly["taux_absenteisme"] = pointage_monthly.apply(
        lambda row: (row["absence_hours"] / row["planned_hours"] * 100) if row["planned_hours"] else 0.0,
        axis=1,
    )
    pointage_monthly["taux_heures_sup"] = pointage_monthly.apply(
        lambda row: (row["heures_sup"] / row["worked_hours"] * 100) if row["worked_hours"] else 0.0,
        axis=1,
    )

    df = _month_scaffold(year, selected_month)
    df = df.merge(employee_monthly, on=["month_key", "year", "month"], how="left")
    df = df.merge(payroll_monthly[["month_key", "masse_salariale"]], on="month_key", how="left")
    df = df.merge(
        pointage_monthly[[
            "month_key",
            "absence_hours",
            "planned_hours",
            "worked_hours",
            "heures_sup",
            "taux_absenteisme",
            "taux_heures_sup",
        ]],
        on="month_key",
        how="left",
    )
    fill_zero = [
        "effectif_actif",
        "sorties",
        "tamca",
        "oe",
        "masse_salariale",
        "absence_hours",
        "planned_hours",
        "worked_hours",
        "heures_sup",
        "taux_absenteisme",
        "taux_heures_sup",
    ]
    for column in fill_zero:
        df[column] = df[column].fillna(0)

    entries = []
    previous = set()
    for month_key in df["month_key"]:
        current = active_sets.get(month_key, set())
        entries.append(len(current - previous))
        previous = current
    df["entrees"] = entries

    hidden_columns = [
        "effectif_actif",
        "sorties",
        "tamca",
        "oe",
        "masse_salariale",
        "absence_hours",
        "planned_hours",
        "worked_hours",
        "heures_sup",
        "taux_absenteisme",
        "taux_heures_sup",
        "entrees",
    ]
    for column in hidden_columns:
        df.loc[~df["visible"], column] = None
    return df


def effectif_detail(
    month_key: str,
    org_level: str = "Global",
    scope_value: str | None = None,
    locked_org_level: str | None = None,
    locked_scope_value: str | None = None,
) -> dict[str, Any]:
    detail = load_table("SELECT * FROM employees_monthly WHERE month_key = ?", (month_key,))
    detail = apply_scope(detail, org_level, scope_value, locked_org_level, locked_scope_value)
    active = detail[detail["is_active"] == 1].copy()
    group_col = next_scope_column(org_level)
    by_org = (
        active.groupby(group_col, dropna=False)
        .agg(effectif=("matricule", "count"), age_moyen=("age", "mean"), anciennete_moyenne=("anciennete", "mean"))
        .reset_index()
        .sort_values("effectif", ascending=False)
    )
    by_category = (
        active.groupby(["category_family", "categorie"], dropna=False)
        .agg(effectif=("matricule", "count"))
        .reset_index()
        .sort_values("effectif", ascending=False)
    )
    exits = detail[detail["is_exit"] == 1].copy()
    return {"detail": detail, "active": active, "by_org": by_org, "by_category": by_category, "exits": exits, "group_col": group_col}


def payroll_detail(
    month_key: str,
    org_level: str = "Global",
    scope_value: str | None = None,
    locked_org_level: str | None = None,
    locked_scope_value: str | None = None,
) -> dict[str, Any]:
    detail = load_table("SELECT * FROM payroll_lines WHERE month_key = ?", (month_key,))
    org = load_employee_org(month_key)
    detail = detail.merge(org, on=["month_key", "matricule"], how="left")
    detail = apply_scope(detail, org_level, scope_value, locked_org_level, locked_scope_value)
    if "in_mass" not in detail.columns:
        detail["in_mass"] = 0
    if "payroll_category" not in detail.columns:
        detail["payroll_category"] = ""
    if not detail.empty and detail["in_mass"].sum() == 0:
        def _cat(row):
            rn = normalize_key(row.get("reporting_name"))
            ne = normalize_key(row.get("nom_element"))
            cat = PAYROLL_ELEMENT_CATEGORY.get(rn) or PAYROLL_ELEMENT_CATEGORY.get(ne)
            return cat or ""

        detail["payroll_category"] = detail.apply(_cat, axis=1)
        detail["in_mass"] = (detail["payroll_category"] != "").astype(int)
    group_col = next_scope_column(org_level)
    by_org = (
        detail.groupby(group_col, dropna=False)
        .agg(
            masse_salariale=("valeur", lambda s: s[detail.loc[s.index, "in_mass"] == 1].sum()),
            montant_hs=("valeur", lambda s: s[detail.loc[s.index, "is_overtime_amount"] == 1].sum()),
        )
        .reset_index()
    )
    by_category = (
        detail[detail["in_mass"] == 1]
        .groupby("payroll_category", dropna=False)
        .agg(montant_total=("valeur", "sum"), lignes=("matricule", "count"))
        .reset_index()
        .sort_values("montant_total", ascending=False)
    )
    by_rubrique = (
        detail[detail["in_mass"] == 1].groupby(["payroll_category", "reporting_name", "nom_element"], dropna=False)
        .agg(montant_total=("valeur", "sum"), lignes=("matricule", "count"))
        .reset_index()
        .sort_values("montant_total", ascending=False)
    )
    by_type = (
        detail.groupby("type_paie", dropna=False)
        .agg(montant_total=("valeur", lambda s: s[detail.loc[s.index, "in_mass"] == 1].sum()), matricules=("matricule", pd.Series.nunique))
        .reset_index()
    )
    return {"detail": detail, "by_org": by_org, "by_category": by_category, "by_rubrique": by_rubrique, "by_type": by_type, "group_col": group_col}


def payroll_detail_ytd(
    selected_month_key: str,
    org_level: str = "Global",
    scope_value: str | None = None,
    locked_org_level: str | None = None,
    locked_scope_value: str | None = None,
) -> dict[str, Any]:
    keys = month_keys_ytd(selected_month_key)
    placeholders = ",".join(["?"] * len(keys))
    detail = load_table(
        f"""
        SELECT p.*, e.ent_affect, e.org_site, e.org_entite, e.org_division, e.org_service,
               e.category_family, e.categorie, e.type_agent, e.is_active
        FROM payroll_lines p
        LEFT JOIN employees_monthly e
          ON p.month_key = e.month_key AND p.matricule = e.matricule
        WHERE p.month_key IN ({placeholders})
        """,
        tuple(keys),
    )
    detail = apply_scope(detail, org_level, scope_value, locked_org_level, locked_scope_value)
    if "in_mass" not in detail.columns:
        detail["in_mass"] = 0
    if "payroll_category" not in detail.columns:
        detail["payroll_category"] = ""
    if not detail.empty and detail["in_mass"].sum() == 0:
        def _cat(row):
            rn = normalize_key(row.get("reporting_name"))
            ne = normalize_key(row.get("nom_element"))
            cat = PAYROLL_ELEMENT_CATEGORY.get(rn) or PAYROLL_ELEMENT_CATEGORY.get(ne)
            return cat or ""

        detail["payroll_category"] = detail.apply(_cat, axis=1)
        detail["in_mass"] = (detail["payroll_category"] != "").astype(int)
    group_col = next_scope_column(org_level)
    by_org = (
        detail.groupby(group_col, dropna=False)
        .agg(
            masse_salariale=("valeur", lambda s: s[detail.loc[s.index, "in_mass"] == 1].sum()),
            montant_hs=("valeur", lambda s: s[detail.loc[s.index, "is_overtime_amount"] == 1].sum()),
        )
        .reset_index()
    )
    by_category = (
        detail[detail["in_mass"] == 1]
        .groupby("payroll_category", dropna=False)
        .agg(montant_total=("valeur", "sum"), lignes=("matricule", "count"))
        .reset_index()
        .sort_values("montant_total", ascending=False)
    )
    by_rubrique = (
        detail[detail["in_mass"] == 1]
        .groupby(["payroll_category", "reporting_name", "nom_element"], dropna=False)
        .agg(montant_total=("valeur", "sum"), lignes=("matricule", "count"))
        .reset_index()
        .sort_values("montant_total", ascending=False)
    )
    by_type = (
        detail.groupby("type_paie", dropna=False)
        .agg(montant_total=("valeur", lambda s: s[detail.loc[s.index, "in_mass"] == 1].sum()), matricules=("matricule", pd.Series.nunique))
        .reset_index()
    )
    return {"detail": detail, "by_org": by_org, "by_category": by_category, "by_rubrique": by_rubrique, "by_type": by_type, "group_col": group_col}


def pointage_detail(
    month_key: str,
    org_level: str = "Global",
    scope_value: str | None = None,
    locked_org_level: str | None = None,
    locked_scope_value: str | None = None,
) -> dict[str, Any]:
    detail = load_table("SELECT * FROM pointage_daily WHERE month_key = ?", (month_key,))
    org = load_employee_org(month_key)
    detail = detail.merge(org, on=["month_key", "matricule"], how="left")
    detail = apply_scope(detail, org_level, scope_value, locked_org_level, locked_scope_value)
    if not detail.empty:
        detail["planned_hours"] = planned_hours_from_profile(pd.Series(detail["profil_horaire"]))
    else:
        detail["planned_hours"] = 0.0
    group_col = next_scope_column(org_level)
    by_org = (
        detail.groupby(group_col, dropna=False)
        .agg(
            absence_hours=("absence_hours", "sum"),
            planned_hours=("planned_hours", "sum"),
            worked_hours=("worked_hours", "sum"),
            heures_sup=("overtime_hours", "sum"),
            hs_fete_50=("hs_fete_50", "sum"),
            hs_fete_100=("hs_fete_100", "sum"),
            hs_struct_25=("hs_struct_25", "sum"),
            hs_struct_50=("hs_struct_50", "sum"),
            hs_conjoncturelle=("hs_conjoncturelle", "sum"),
            collaborateurs=("matricule", pd.Series.nunique),
        )
        .reset_index()
    )
    by_org["taux_absenteisme"] = by_org.apply(
        lambda row: (row["absence_hours"] / row["planned_hours"] * 100) if row["planned_hours"] else 0.0,
        axis=1,
    )
    by_event = (
        detail[detail["absence_hours"] > 0]
        .groupby("code_evenement", dropna=False)
        .agg(heures_absence=("absence_hours", "sum"), jours=("matricule", "count"))
        .reset_index()
        .sort_values("heures_absence", ascending=False)
    )
    top_absence = (
        detail.groupby(["matricule", "nom", "prenom"], dropna=False)
        .agg(absence_hours=("absence_hours", "sum"), planned_hours=("planned_hours", "sum"))
        .reset_index()
    )
    top_absence["taux_absenteisme"] = top_absence.apply(
        lambda row: (row["absence_hours"] / row["planned_hours"] * 100) if row["planned_hours"] else 0.0,
        axis=1,
    )
    top_absence = top_absence.sort_values(["absence_hours", "taux_absenteisme"], ascending=False).head(20)
    top_hs = (
        detail.groupby(["matricule", "nom", "prenom"], dropna=False)
        .agg(
            heures_sup=("overtime_hours", "sum"),
            hs_fete_50=("hs_fete_50", "sum"),
            hs_fete_100=("hs_fete_100", "sum"),
            hs_struct_25=("hs_struct_25", "sum"),
            hs_struct_50=("hs_struct_50", "sum"),
            hs_conjoncturelle=("hs_conjoncturelle", "sum"),
        )
        .reset_index()
        .sort_values("heures_sup", ascending=False)
        .head(20)
    )
    return {"detail": detail, "by_org": by_org, "by_event": by_event, "top_absence": top_absence, "top_hs": top_hs, "group_col": group_col}


def pointage_detail_ytd(
    selected_month_key: str,
    org_level: str = "Global",
    scope_value: str | None = None,
    locked_org_level: str | None = None,
    locked_scope_value: str | None = None,
) -> dict[str, Any]:
    keys = month_keys_ytd(selected_month_key)
    placeholders = ",".join(["?"] * len(keys))
    detail = load_table(
        f"""
        SELECT p.*, e.ent_affect, e.org_site, e.org_entite, e.org_division, e.org_service,
               e.category_family, e.categorie, e.type_agent, e.is_active
        FROM pointage_daily p
        LEFT JOIN employees_monthly e
          ON p.month_key = e.month_key AND p.matricule = e.matricule
        WHERE p.month_key IN ({placeholders})
        """,
        tuple(keys),
    )
    detail = apply_scope(detail, org_level, scope_value, locked_org_level, locked_scope_value)
    if not detail.empty:
        detail["planned_hours"] = planned_hours_from_profile(pd.Series(detail.get("profil_horaire")))
    else:
        detail["planned_hours"] = 0.0
    group_col = next_scope_column(org_level)
    by_org = (
        detail.groupby(group_col, dropna=False)
        .agg(
            absence_hours=("absence_hours", "sum"),
            planned_hours=("planned_hours", "sum"),
            worked_hours=("worked_hours", "sum"),
            heures_sup=("overtime_hours", "sum"),
            hs_fete_50=("hs_fete_50", "sum"),
            hs_fete_100=("hs_fete_100", "sum"),
            hs_struct_25=("hs_struct_25", "sum"),
            hs_struct_50=("hs_struct_50", "sum"),
            hs_conjoncturelle=("hs_conjoncturelle", "sum"),
            collaborateurs=("matricule", pd.Series.nunique),
        )
        .reset_index()
    )
    by_org["taux_absenteisme"] = by_org.apply(
        lambda row: (row["absence_hours"] / row["planned_hours"] * 100) if row["planned_hours"] else 0.0,
        axis=1,
    )
    by_event = (
        detail[detail["absence_hours"] > 0]
        .groupby("code_evenement", dropna=False)
        .agg(heures_absence=("absence_hours", "sum"), jours=("matricule", "count"))
        .reset_index()
        .sort_values("heures_absence", ascending=False)
    )
    top_absence = (
        detail.groupby(["matricule", "nom", "prenom"], dropna=False)
        .agg(absence_hours=("absence_hours", "sum"), planned_hours=("planned_hours", "sum"))
        .reset_index()
    )
    top_absence["taux_absenteisme"] = top_absence.apply(
        lambda row: (row["absence_hours"] / row["planned_hours"] * 100) if row["planned_hours"] else 0.0,
        axis=1,
    )
    top_absence = top_absence.sort_values(["absence_hours", "taux_absenteisme"], ascending=False).head(20)
    top_hs = (
        detail.groupby(["matricule", "nom", "prenom"], dropna=False)
        .agg(
            heures_sup=("overtime_hours", "sum"),
            hs_fete_50=("hs_fete_50", "sum"),
            hs_fete_100=("hs_fete_100", "sum"),
            hs_struct_25=("hs_struct_25", "sum"),
            hs_struct_50=("hs_struct_50", "sum"),
            hs_conjoncturelle=("hs_conjoncturelle", "sum"),
        )
        .reset_index()
        .sort_values("heures_sup", ascending=False)
        .head(20)
    )
    return {"detail": detail, "by_org": by_org, "by_event": by_event, "top_absence": top_absence, "top_hs": top_hs, "group_col": group_col}


def data_quality() -> pd.DataFrame:
    with connect() as connection:
        base = pd.read_sql_query(
            "SELECT month_key, COUNT(*) AS base_rows, SUM(is_active) AS active_rows, SUM(is_exit) AS exit_rows FROM employees_monthly GROUP BY month_key ORDER BY month_key",
            connection,
        )
        paie = pd.read_sql_query(
            "SELECT month_key, COUNT(*) AS payroll_rows, COUNT(DISTINCT matricule) AS payroll_matricules FROM payroll_lines GROUP BY month_key ORDER BY month_key",
            connection,
        )
        pntg = pd.read_sql_query(
            "SELECT month_key, COUNT(*) AS pointage_rows, COUNT(DISTINCT matricule) AS pointage_matricules FROM pointage_daily GROUP BY month_key ORDER BY month_key",
            connection,
        )
    df = base.merge(paie, on="month_key", how="outer").merge(pntg, on="month_key", how="outer")
    df["ecart_payroll_vs_base"] = df["payroll_matricules"] - df["active_rows"]
    df["ecart_pointage_vs_base"] = df["pointage_matricules"] - df["active_rows"]
    return df.sort_values("month_key")


def payroll_unmapped_summary(month_key: str) -> pd.DataFrame:
    """Top payroll elements not included in mass (in_mass=0) for a given month."""
    df = load_table(
        """
        SELECT month_key,
               COALESCE(payroll_category, '') AS payroll_category,
               COALESCE(in_mass, 0) AS in_mass,
               COALESCE(reporting_name, '') AS reporting_name,
               COALESCE(nom_element, '') AS nom_element,
               COALESCE(type_paie, '') AS type_paie,
               COALESCE(valeur, 0) AS valeur,
               COALESCE(matricule, '') AS matricule
        FROM payroll_lines
        WHERE month_key = ?
        """,
        (month_key,),
    )
    if df.empty:
        return pd.DataFrame(columns=["type_paie", "reporting_name", "nom_element", "montant_total", "lignes", "matricules"])

    # Backfill categorization for old rows.
    if "in_mass" not in df.columns or df["in_mass"].fillna(0).sum() == 0:
        def _cat(row):
            rn = normalize_key(row.get("reporting_name"))
            ne = normalize_key(row.get("nom_element"))
            cat = PAYROLL_ELEMENT_CATEGORY.get(rn) or PAYROLL_ELEMENT_CATEGORY.get(ne)
            return cat or ""

        df["payroll_category"] = df.apply(_cat, axis=1)
        df["in_mass"] = (df["payroll_category"] != "").astype(int)

    unmapped = df[df["in_mass"].fillna(0).astype(int) != 1].copy()
    if unmapped.empty:
        return pd.DataFrame(columns=["type_paie", "reporting_name", "nom_element", "montant_total", "lignes", "matricules"])

    out = (
        unmapped.groupby(["type_paie", "reporting_name", "nom_element"], dropna=False)
        .agg(montant_total=("valeur", "sum"), lignes=("valeur", "count"), matricules=("matricule", pd.Series.nunique))
        .reset_index()
    )
    out["abs_montant"] = out["montant_total"].abs()
    out = out.sort_values("abs_montant", ascending=False).drop(columns=["abs_montant"]).head(50)
    return pd.DataFrame(out)


def import_history() -> pd.DataFrame:
    df = load_table(
        """
        SELECT
            printf('%04d-%02d', year, month) AS month_key,
            year,
            month,
            source_type,
            file_name,
            row_count,
            imported_at
        FROM import_runs
        ORDER BY imported_at DESC, source_type
        """
    )
    if df.empty:
        return df
    df["periode"] = [f"{int(month):02d}/{int(year)}" for year, month in zip(df["year"], df["month"])]
    out = df.loc[:, ["imported_at", "periode", "source_type", "file_name", "row_count"]].copy()
    return pd.DataFrame(out)
