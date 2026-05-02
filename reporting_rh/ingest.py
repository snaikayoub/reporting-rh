from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Iterable, Sequence

from openpyxl import load_workbook
import csv

from reporting_rh.config import (
    ABSENCE_EVENT_CODES,
    BASE_PATTERN,
    GROSS_REPORTING_NAMES,
    MONTHLY_CATEGORIES,
    NET_REPORTING_NAMES,
    OVERTIME_ELEMENT_NAMES,
    OVERTIME_NUMBER_ELEMENTS,
    OVERTIME_REPORTING_NAMES,
    PAIE_PATTERN,
    PNTG_PATTERN,
    RAW_DIR,
    PAYROLL_ELEMENT_CATEGORY,
    normalize_key,
)
from reporting_rh.database import connect, initialize_database, reset_database


FILE_REGEX = re.compile(r"(?P<kind>Base oracle|Paie|pntg)\s+(?P<month>\d{2})\s+(?P<year>\d{4})", re.IGNORECASE)


BASE_REQUIRED_HEADERS = {
    "matricule",
    "categorie",
    "ent_affect",
}

PAIE_REQUIRED_HEADERS = {
    "matricule",
    "type_paie",
    "date_paie",
    "nom_element",
    "reporting_name",
    "valeur",
}

PAIE_TXT_REQUIRED_HEADERS = {
    "matricule",
    "statut",
    "entite gestion",
    "filiale",
    "division paie",
    "entite affectation",
    "poste",
    "type paie",
    "date paie",
    "nom element",
    "reporting name",
    "ordre affichage",
    "valeur",
}

PNTG_REQUIRED_HEADERS = {
    "matricule",
    "date pointage",
    "profil horaire",
    "heure validee (01)",
    "heure validee (02)",
}


def _normalized_headers(values: Sequence[object]) -> set[str]:
    out: set[str] = set()
    for value in values:
        if value is None:
            continue
        out.add(normalize_text(value).lower())
    return out


def validate_base_format(path: Path) -> str | None:
    try:
        wb = load_workbook(path, read_only=True, keep_vba=True, data_only=True)
    except Exception as exc:
        return f"Impossible d'ouvrir le fichier: {exc}"
    if "base" not in wb.sheetnames:
        return "Feuille 'base' introuvable."
    ws = wb["base"]
    try:
        headers = list(next(ws.iter_rows(min_row=1, max_row=1, values_only=True)))
    except StopIteration:
        return "Fichier vide."
    normalized = _normalized_headers(headers)
    missing = sorted([h for h in BASE_REQUIRED_HEADERS if h not in normalized])
    if missing:
        return "Entetes manquants (base): " + ", ".join(missing)
    return None


def validate_paie_format(path: Path) -> str | None:
    if path.suffix.lower() in {".txt", ".csv"}:
        try:
            raw = path.read_text(encoding="utf-8-sig")
        except UnicodeDecodeError:
            raw = path.read_text(encoding="cp1252", errors="replace")
        first_line = raw.splitlines()[0] if raw else ""
        headers = [h.strip() for h in first_line.split(";") if h.strip()]
        normalized = _normalized_headers(headers)
        missing = sorted([h for h in PAIE_TXT_REQUIRED_HEADERS if h not in normalized])
        if missing:
            return "Entetes manquants (paie txt): " + ", ".join(missing)
        return None
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:
        return f"Impossible d'ouvrir le fichier: {exc}"
    if "paie" not in wb.sheetnames:
        return "Feuille 'paie' introuvable."
    ws = wb["paie"]
    try:
        headers = list(next(ws.iter_rows(min_row=1, max_row=1, values_only=True)))
    except StopIteration:
        return "Fichier vide."
    normalized = _normalized_headers(headers)
    missing = sorted([h for h in PAIE_REQUIRED_HEADERS if h not in normalized])
    if missing:
        return "Entetes manquants (paie): " + ", ".join(missing)
    return None


def detect_paie_period_from_delimited_file(path: Path) -> tuple[int, int]:
    """Detect (year, month) from second line (first data row) using the Date Paie column."""
    try:
        raw = path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError:
        raw = path.read_text(encoding="cp1252", errors="replace")
    lines = [line for line in raw.splitlines() if line.strip()]
    if len(lines) < 2:
        raise ValueError("Fichier paie txt/csv: ligne de donnees manquante (2eme ligne).")
    reader = csv.DictReader(lines, delimiter=";")
    first = next(reader, None)
    if not first:
        raise ValueError("Fichier paie txt/csv: aucune donnee lisible.")
    date_text = first.get("Date Paie") or first.get("date paie")
    if not date_text:
        raise ValueError("Fichier paie txt/csv: colonne 'Date Paie' introuvable.")
    text = str(date_text).strip()
    for fmt in ("%Y/%m/%d %H:%M:%S", "%Y/%m/%d", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            dt = datetime.strptime(text, fmt)
            return (int(dt.year), int(dt.month))
        except ValueError:
            continue
    # fallback: try iso conversion then parse
    iso = to_iso_date(text)
    if iso:
        try:
            dt = datetime.fromisoformat(iso)
            return (int(dt.year), int(dt.month))
        except ValueError:
            pass
    raise ValueError(f"Date Paie non reconnue: {text}")


def validate_pntg_format(path: Path) -> str | None:
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:
        return f"Impossible d'ouvrir le fichier: {exc}"
    ws = wb[wb.sheetnames[0]]
    try:
        headers = list(next(ws.iter_rows(min_row=1, max_row=1, values_only=True)))
    except StopIteration:
        return "Fichier vide."
    normalized = _normalized_headers(headers)
    missing = sorted([h for h in PNTG_REQUIRED_HEADERS if h not in normalized])
    if missing:
        return "Entetes manquants (pntg): " + ", ".join(missing)
    return None


def detect_pntg_period_from_excel(path: Path) -> tuple[int, int]:
    """Detect (year, month) from first data row using the 'Date Pointage' column."""
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    try:
        header = list(next(ws.iter_rows(min_row=1, max_row=1, values_only=True)))
    except StopIteration as exc:
        raise ValueError("Fichier pntg vide.") from exc
    idx = {normalize_text(v).lower(): i for i, v in enumerate(header) if v}
    date_idx = idx.get(normalize_text("Date Pointage").lower())
    if date_idx is None:
        raise ValueError("Colonne 'Date Pointage' introuvable.")
    # find first non-empty date
    for row in ws.iter_rows(min_row=2, values_only=True):
        if date_idx >= len(row):
            continue
        value = row[date_idx]
        iso = to_iso_date(value)
        if not iso:
            continue
        try:
            dt = datetime.fromisoformat(iso)
            return (int(dt.year), int(dt.month))
        except ValueError:
            # iso might be already date
            try:
                dt = datetime.strptime(str(iso), "%Y-%m-%d")
                return (int(dt.year), int(dt.month))
            except ValueError:
                continue
    raise ValueError("Impossible de detecter la periode depuis 'Date Pointage'.")


def detect_pntg_periods_from_excel(path: Path) -> list[str]:
    """Detect all distinct month_keys present in a pntg file.

    Uses the 'Date Pointage' column and returns sorted unique month_keys (YYYY-MM).
    """
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    try:
        header = list(next(ws.iter_rows(min_row=1, max_row=1, values_only=True)))
    except StopIteration as exc:
        raise ValueError("Fichier pntg vide.") from exc
    idx = {normalize_text(v).lower(): i for i, v in enumerate(header) if v}
    date_idx = idx.get(normalize_text("Date Pointage").lower())
    if date_idx is None:
        raise ValueError("Colonne 'Date Pointage' introuvable.")
    months: set[str] = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        if date_idx >= len(row):
            continue
        iso = to_iso_date(row[date_idx])
        if not iso:
            continue
        try:
            dt = datetime.fromisoformat(iso)
        except ValueError:
            try:
                dt = datetime.strptime(str(iso), "%Y-%m-%d")
            except ValueError:
                continue
        months.add(f"{int(dt.year):04d}-{int(dt.month):02d}")
    if not months:
        raise ValueError("Impossible de detecter des periodes depuis 'Date Pointage'.")
    return sorted(months)


def import_base_file(path: Path) -> dict[str, object]:
    monthly_file = parse_monthly_file(path)
    if monthly_file is None or monthly_file.source_type != "base":
        raise ValueError("Nom fichier Base oracle invalide.")
    issue = validate_base_format(path)
    if issue:
        raise ValueError(issue)
    initialize_database()
    with connect() as connection:
        connection.execute("DELETE FROM employees_monthly WHERE month_key = ?", (monthly_file.month_key,))
        rows = load_base_rows(monthly_file)
        connection.executemany(
            """
            INSERT OR REPLACE INTO employees_monthly VALUES (
                ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
            )
            """,
            rows,
        )
        record_import(connection, monthly_file, len(rows))
    return {"month_key": monthly_file.month_key, "rows": len(rows)}


def import_paie_file(path: Path) -> dict[str, object]:
    if path.suffix.lower() in {".txt", ".csv"}:
        year, month = detect_paie_period_from_delimited_file(path)
        monthly_file = MonthlyFile(source_type="paie", year=year, month=month, path=path)
    else:
        monthly_file = parse_monthly_file(path)
        if monthly_file is None or monthly_file.source_type != "paie":
            raise ValueError("Nom fichier Paie invalide.")
    issue = validate_paie_format(path)
    if issue:
        raise ValueError(issue)
    initialize_database()
    if path.suffix.lower() in {".txt", ".csv"}:
        rows = load_payroll_rows_txt(monthly_file)
    else:
        rows = load_payroll_rows(monthly_file)
    # Determine deletion keys from file content
    keys = {(normalize_text(r[4]), normalize_text(r[5])) for r in rows}  # type_paie, date_paie
    with connect() as connection:
        for type_paie, date_paie in keys:
            connection.execute(
                "DELETE FROM payroll_lines WHERE month_key = ? AND type_paie = ? AND date_paie = ?",
                (monthly_file.month_key, type_paie, date_paie),
            )
        connection.executemany(
            """
            INSERT INTO payroll_lines (
                year, month, month_key, matricule, type_paie, date_paie, statut, entite_gestion,
                filiale, division_paie, entite_affectation, poste, nom_element, reporting_name,
                ordre_affichage, valeur, is_overtime_amount, is_overtime_hours, is_gross, is_net,
                payroll_category, in_mass
            ) VALUES (
                ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
            )
            """,
            rows,
        )
        record_import(connection, monthly_file, len(rows))
    return {"month_key": monthly_file.month_key, "rows": len(rows), "deleted_groups": len(keys)}


def load_payroll_rows_txt(monthly_file: MonthlyFile) -> list[tuple[object, ...]]:
    try:
        content = monthly_file.path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError:
        content = monthly_file.path.read_text(encoding="cp1252", errors="replace")
    reader = csv.DictReader(content.splitlines(), delimiter=";")
    rows: list[tuple[object, ...]] = []
    for item in reader:
        matricule = normalize_text(item.get("Matricule"))
        statut = normalize_text(item.get("Statut"))
        entite_gestion = normalize_text(item.get("Entite Gestion"))
        filiale = normalize_text(item.get("Filiale"))
        division_paie = normalize_text(item.get("Division Paie"))
        entite_affectation = normalize_text(item.get("Entite Affectation"))
        poste = normalize_text(item.get("Poste"))
        type_paie = normalize_text(item.get("Type Paie"))
        date_paie = to_iso_date(item.get("Date Paie"))
        nom_element = normalize_text(item.get("Nom Element"))
        reporting_name = normalize_text(item.get("Reporting Name"))
        ordre_affichage = to_float(item.get("Ordre Affichage"))
        valeur = to_float(item.get("Valeur"))

        cat = PAYROLL_ELEMENT_CATEGORY.get(normalize_key(reporting_name)) or PAYROLL_ELEMENT_CATEGORY.get(normalize_key(nom_element))
        in_mass = 1 if cat else 0
        rows.append(
            (
                monthly_file.year,
                monthly_file.month,
                monthly_file.month_key,
                matricule,
                type_paie,
                date_paie,
                statut,
                entite_gestion,
                filiale,
                division_paie,
                entite_affectation,
                poste,
                nom_element,
                reporting_name,
                ordre_affichage,
                valeur,
                1 if reporting_name in OVERTIME_REPORTING_NAMES or nom_element in OVERTIME_ELEMENT_NAMES else 0,
                1 if nom_element in OVERTIME_NUMBER_ELEMENTS else 0,
                1 if reporting_name in GROSS_REPORTING_NAMES else 0,
                1 if reporting_name in NET_REPORTING_NAMES else 0,
                cat or "",
                in_mass,
            )
        )
    return rows


def import_pntg_file(path: Path) -> dict[str, object]:
    monthly_file = parse_monthly_file(path)
    if monthly_file is None or monthly_file.source_type != "pntg":
        # allow any filename if format + period can be detected from content
        year, month = detect_pntg_period_from_excel(path)
        monthly_file = MonthlyFile(source_type="pntg", year=year, month=month, path=path)
    issue = validate_pntg_format(path)
    if issue:
        raise ValueError(issue)
    initialize_database()

    def load_pointage_rows_multi(file_path: Path) -> tuple[list[tuple[object, ...]], dict[str, int]]:
        wb = load_workbook(file_path, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        try:
            header = list(next(ws.iter_rows(min_row=1, max_row=1, values_only=True)))
        except StopIteration:
            return ([], {})
        idx = {normalize_text(v).lower(): i for i, v in enumerate(header) if v}

        def col(name: str) -> int | None:
            return idx.get(normalize_text(name).lower())

        date_idx = col("Date Pointage")
        if date_idx is None:
            raise ValueError("Colonne 'Date Pointage' introuvable.")

        jour_fete_idx = col("Jour Fete (Variation)")
        profil_idx = col("Profil Horaire")
        hv_idxs = [col(f"Heure Validee ({k:02d})") for k in range(1, 11)]
        hv1_idx = hv_idxs[0]
        hv2_idx = hv_idxs[1]

        rows: list[tuple[object, ...]] = []
        counts: dict[str, int] = {}
        for row_tuple in ws.iter_rows(min_row=2, values_only=True):
            row = list(row_tuple)

            def v(i: int | None) -> object:
                if i is None:
                    return None
                return row[i] if 0 <= i < len(row) else None

            iso = to_iso_date(v(date_idx))
            if not iso:
                continue
            try:
                dt = datetime.fromisoformat(iso)
            except ValueError:
                try:
                    dt = datetime.strptime(str(iso), "%Y-%m-%d")
                except ValueError:
                    continue
            year = int(dt.year)
            month = int(dt.month)
            month_key = f"{year:04d}-{month:02d}"
            counts[month_key] = counts.get(month_key, 0) + 1

            hs25 = to_float(v(15)) or 0.0
            hs50 = to_float(v(17)) or 0.0
            hs100 = to_float(v(19)) or 0.0
            heures_normales = to_float(v(13)) or 0.0
            heures_retenir = to_float(v(37)) or 0.0
            code_evenement = normalize_text(v(11))
            duree_evenement = to_float(v(12))
            overtime_hours = round(hs25 + hs50 + hs100, 2)
            worked_hours = round(heures_normales + hs25 + hs50 + hs100, 2)
            absence_hours = round(duree_evenement or 0.0, 2) if code_evenement in ABSENCE_EVENT_CODES else 0.0
            is_absence_day = 1 if absence_hours > 0 else 0
            is_overtime_day = 1 if overtime_hours > 0 else 0

            profil = normalize_text(v(profil_idx)) if profil_idx is not None else ""
            is_holiday = 0
            if jour_fete_idx is not None:
                is_holiday = 1 if (to_float(v(jour_fete_idx)) or 0.0) >= 1.0 else 0

            t1 = to_minutes(v(hv1_idx)) if hv1_idx is not None else None
            t2 = to_minutes(v(hv2_idx)) if hv2_idx is not None else None
            t1d = (t1 % 1440) if t1 is not None else None
            t2d = (t2 % 1440) if t2 is not None else None

            hs_struct_25 = 0.0
            hs_struct_50 = 0.0
            if not is_holiday and t1d is not None and t2d is not None:
                if profil == "S4" and t1d <= 375 and t2d >= 855:
                    hs_struct_25 = 0.5
                elif profil == "S5" and t1d <= 855 and t2d >= 1335:
                    hs_struct_50 = 0.5
                elif profil == "S7" and t1d <= 1335 and t2d >= 375:
                    hs_struct_25 = 0.5
                elif profil == "S43" and t1d <= 855 and t2d >= 375:
                    hs_struct_25 = 0.5
                elif profil == "S44" and t1d <= 1335 and t2d >= 855:
                    hs_struct_25 = 0.5

            hs_fete_50 = 0.0
            hs_fete_100 = 0.0
            if is_holiday and overtime_hours > 0:
                times = [to_minutes(v(i)) if i is not None else None for i in hv_idxs]
                intervals: list[tuple[int, int]] = []
                for j in range(0, 10, 2):
                    a = times[j]
                    b = times[j + 1] if j + 1 < len(times) else None
                    if a is None or b is None:
                        continue
                    intervals.append((a, b))

                total_min = 0
                day_min = 0
                for a, b in intervals:
                    total_min += interval_minutes(a, b)
                    day_min += overlap_day_minutes(a, b)

                if total_min > 0:
                    ratio = min(max(day_min / total_min, 0.0), 1.0)
                    hs_fete_50 = round(overtime_hours * ratio, 2)
                    hs_fete_100 = round(overtime_hours - hs_fete_50, 2)
                else:
                    hs_fete_50 = overtime_hours
                    hs_fete_100 = 0.0

            hs_conj = max(round(overtime_hours - hs_fete_50 - hs_fete_100 - hs_struct_25 - hs_struct_50, 2), 0.0)

            rows.append(
                (
                    year,
                    month,
                    month_key,
                    str(v(7) or ""),
                    v(8),
                    v(9),
                    normalize_text(v(6)),
                    iso,
                    normalize_text(v(0)),
                    normalize_text(v(1)),
                    normalize_text(v(2)),
                    normalize_text(v(3)),
                    normalize_text(v(4)),
                    normalize_text(v(5)),
                    code_evenement,
                    duree_evenement,
                    to_float(v(13)),
                    hs25,
                    hs50,
                    hs100,
                    to_float(v(27)),
                    heures_retenir,
                    to_float(v(39)),
                    to_float(v(41)),
                    to_float(v(43)),
                    to_float(v(45)),
                    to_float(v(47)),
                    normalize_text(v(49)),
                    to_float(v(50)),
                    normalize_text(v(51)),
                    normalize_text(v(52)),
                    hs_fete_50,
                    hs_fete_100,
                    hs_struct_25,
                    hs_struct_50,
                    hs_conj,
                    absence_hours,
                    worked_hours,
                    overtime_hours,
                    is_absence_day,
                    is_overtime_day,
                )
            )
        return (rows, counts)

    rows, rows_by_month = load_pointage_rows_multi(path)
    # Backward compatible return month_key for navigation
    if rows_by_month:
        latest_mk = sorted(rows_by_month.keys())[-1]
        monthly_file = MonthlyFile(source_type="pntg", year=int(latest_mk[:4]), month=int(latest_mk[5:7]), path=path)
    else:
        latest_mk = monthly_file.month_key

    with connect() as connection:
        # Replace existing daily rows by unique index (month_key, matricule, date_pointage)
        connection.executemany(
            """
            INSERT OR REPLACE INTO pointage_daily (
                year, month, month_key, matricule, nom, prenom, category_label, date_pointage,
                entite_gestion, direction, sous_direction, departement, service, groupe_gestion,
                code_evenement, duree_evenement,
                heures_normales_variation, hs25_variation, hs50_variation, hs100_variation,
                heures_a_payer_variation, heures_retenir_variation, retard_variation, jour_retraite_variation,
                jour_fete_variation, panier_poste1_variation, panier_poste3_variation, cycle, rang,
                profil_horaire, libelle_profil_horaire,
                hs_fete_50, hs_fete_100, hs_struct_25, hs_struct_50, hs_conjoncturelle,
                absence_hours, worked_hours, overtime_hours, is_absence_day, is_overtime_day
            ) VALUES (
                ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
            )
            """,
            rows,
        )
        if rows_by_month:
            for mk, count in sorted(rows_by_month.items()):
                mf = MonthlyFile(source_type="pntg", year=int(mk[:4]), month=int(mk[5:7]), path=path)
                record_import(connection, mf, int(count))
        else:
            record_import(connection, monthly_file, len(rows))
    return {
        "month_key": latest_mk,
        "rows": len(rows),
        "months": sorted(rows_by_month.keys()) if rows_by_month else [monthly_file.month_key],
    }


@dataclass(frozen=True)
class MonthlyFile:
    source_type: str
    year: int
    month: int
    path: Path

    @property
    def month_key(self) -> str:
        return f"{self.year:04d}-{self.month:02d}"


def parse_monthly_file(path: Path) -> MonthlyFile | None:
    if path.name.startswith("~$"):
        return None
    match = FILE_REGEX.search(path.name)
    if not match:
        return None
    kind = match.group("kind").lower()
    if kind.startswith("base"):
        source_type = "base"
    elif kind.startswith("paie"):
        source_type = "paie"
    else:
        source_type = "pntg"
    return MonthlyFile(source_type=source_type, year=int(match.group("year")), month=int(match.group("month")), path=path)


def discover_monthly_files(root: Path = RAW_DIR) -> dict[str, list[MonthlyFile]]:
    discovered: dict[str, list[MonthlyFile]] = {"base": [], "paie": [], "pntg": []}
    for path in root.iterdir():
        if not path.is_file():
            continue
        monthly_file = parse_monthly_file(path)
        if monthly_file is None:
            continue
        discovered[monthly_file.source_type].append(monthly_file)
    for source_type in discovered:
        discovered[source_type].sort(key=lambda item: (item.year, item.month))
    return discovered


def normalize_text(value: object) -> str:
    if value is None:
        return ""
    text = str(value).replace("�", "e").strip()
    normalized = unicodedata.normalize("NFKD", text)
    return "".join(char for char in normalized if not unicodedata.combining(char))


def to_iso_date(value: object) -> str | None:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    text = str(value).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%Y/%m/%d %H:%M:%S", "%Y/%m/%d"):
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            continue
    return text


def to_float(value: object) -> float | None:
    if value in (None, ""):
        return None
    try:
        text = str(value).strip().replace("\u00a0", " ")
        if "," in text and "." not in text:
            text = text.replace(" ", "")
            text = text.replace(",", ".")
        return float(text)
    except (TypeError, ValueError):
        return None


def to_minutes(value: object) -> int | None:
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return int(value.hour) * 60 + int(value.minute)
    try:
        import datetime as _dt

        if isinstance(value, _dt.time):
            return int(value.hour) * 60 + int(value.minute)
    except Exception:
        pass
    text = str(value).strip()
    if not text:
        return None
    parts = text.split(":")
    try:
        hour = int(parts[0])
        minute = int(parts[1]) if len(parts) > 1 else 0
        return hour * 60 + minute
    except Exception:
        return None


def interval_minutes(start_min: int, end_min: int) -> int:
    if end_min < start_min:
        end_min += 1440
    return max(end_min - start_min, 0)


def overlap_day_minutes(start_min: int, end_min: int) -> int:
    # Day window: 06:00-22:00
    day_start, day_end = 360, 1320
    if end_min < start_min:
        end_min += 1440
    total = 0
    a0 = max(start_min, day_start)
    b0 = min(end_min, day_end)
    if b0 > a0:
        total += b0 - a0
    if end_min > 1440:
        start2 = max(start_min - 1440, 0)
        end2 = end_min - 1440
        a1 = max(start2, day_start)
        b1 = min(end2, day_end)
        if b1 > a1:
            total += b1 - a1
    return total


def compute_age(birth_date: str | None, year: int, month: int) -> int | None:
    if not birth_date:
        return None
    try:
        born = datetime.fromisoformat(birth_date).date()
    except ValueError:
        return None
    reference = datetime(year, month, 1).date()
    years = reference.year - born.year
    if (reference.month, reference.day) < (born.month, born.day):
        years -= 1
    return years


def compute_seniority(hire_date: str | None, year: int, month: int) -> int | None:
    if not hire_date:
        return None
    try:
        hired = datetime.fromisoformat(hire_date).date()
    except ValueError:
        return None
    reference = datetime(year, month, 1).date()
    years = reference.year - hired.year
    if (reference.month, reference.day) < (hired.month, hired.day):
        years -= 1
    return max(years, 0)


def derive_org_hierarchy(ent_affect_value: object) -> tuple[str, str, str, str]:
    ent_affect = normalize_text(ent_affect_value)
    if not ent_affect:
        return ("Non renseigne", "Non renseigne", "Non renseigne", "Non renseigne")
    parts = [part for part in ent_affect.split("/") if part]
    if not parts:
        return ("Non renseigne", "Non renseigne", "Non renseigne", ent_affect)

    # Organization hierarchy is derived from the path itself.
    # Example: SITE/ENTITE/DIVISION/SERVICE...
    site = parts[0]
    entite = "/".join(parts[:2]) if len(parts) >= 2 else site
    division = "/".join(parts[:3]) if len(parts) >= 3 else entite
    service = ent_affect
    return (site, entite, division, service)


def load_base_rows(monthly_file: MonthlyFile) -> list[tuple[object, ...]]:
    workbook = load_workbook(monthly_file.path, read_only=True, keep_vba=True, data_only=True)
    sheet = workbook["base"]
    month_key = monthly_file.month_key
    rows: list[tuple[object, ...]] = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        type_agent = normalize_text(row[28])
        category = normalize_text(row[13])
        org_site, org_entite, org_division, org_service = derive_org_hierarchy(row[21])
        rows.append(
            (
                monthly_file.year,
                monthly_file.month,
                month_key,
                str(row[0]),
                row[1],
                row[2],
                row[5],
                to_iso_date(row[3]),
                to_iso_date(row[9]),
                compute_age(to_iso_date(row[3]), monthly_file.year, monthly_file.month),
                compute_seniority(to_iso_date(row[9]), monthly_file.year, monthly_file.month),
                category,
                "TAMCA" if category in MONTHLY_CATEGORIES else "OE",
                normalize_text(row[14]),
                type_agent,
                0 if type_agent == "Ex-employe" else 1,
                1 if type_agent == "Ex-employe" else 0,
                normalize_text(row[25]),
                normalize_text(row[21]),
                org_site,
                org_entite,
                org_division,
                org_service,
                normalize_text(row[23]),
                normalize_text(row[24]),
                normalize_text(row[11]),
                normalize_text(row[12]),
                normalize_text(row[27]),
                normalize_text(row[26]),
                normalize_text(row[50]),
                normalize_text(row[42]),
                to_iso_date(row[43]),
            )
        )
    return rows


def load_payroll_rows(monthly_file: MonthlyFile) -> list[tuple[object, ...]]:
    workbook = load_workbook(monthly_file.path, read_only=True, data_only=True)
    sheet = workbook["paie"]
    month_key = monthly_file.month_key
    rows: list[tuple[object, ...]] = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        nom_element = normalize_text(row[9])
        reporting_name = normalize_text(row[10])
        cat = PAYROLL_ELEMENT_CATEGORY.get(normalize_key(reporting_name)) or PAYROLL_ELEMENT_CATEGORY.get(normalize_key(nom_element))
        in_mass = 1 if cat else 0
        rows.append(
            (
                monthly_file.year,
                monthly_file.month,
                month_key,
                str(row[0]),
                normalize_text(row[7]),
                to_iso_date(row[8]),
                normalize_text(row[1]),
                normalize_text(row[2]),
                normalize_text(row[3]),
                normalize_text(row[4]),
                normalize_text(row[5]),
                normalize_text(row[6]),
                nom_element,
                reporting_name,
                to_float(row[11]),
                to_float(row[12]),
                1 if reporting_name in OVERTIME_REPORTING_NAMES or nom_element in OVERTIME_ELEMENT_NAMES else 0,
                1 if nom_element in OVERTIME_NUMBER_ELEMENTS else 0,
                1 if reporting_name in GROSS_REPORTING_NAMES else 0,
                1 if reporting_name in NET_REPORTING_NAMES else 0,
                cat or "",
                in_mass,
            )
        )
    return rows


def load_pointage_rows(monthly_file: MonthlyFile) -> list[tuple[object, ...]]:
    workbook = load_workbook(monthly_file.path, read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    month_key = monthly_file.month_key
    try:
        header = list(next(sheet.iter_rows(min_row=1, max_row=1, values_only=True)))
    except StopIteration:
        return []
    idx = {normalize_text(v).lower(): i for i, v in enumerate(header) if v}

    def col(name: str) -> int | None:
        return idx.get(normalize_text(name).lower())

    jour_fete_idx = col("Jour Fete (Variation)")
    profil_idx = col("Profil Horaire")
    hv_idxs = [col(f"Heure Validee ({k:02d})") for k in range(1, 11)]
    hv1_idx = hv_idxs[0]
    hv2_idx = hv_idxs[1]

    rows: list[tuple[object, ...]] = []
    for row_tuple in sheet.iter_rows(min_row=2, values_only=True):
        row = list(row_tuple)

        def v(i: int | None) -> object:
            if i is None:
                return None
            return row[i] if 0 <= i < len(row) else None

        hs25 = to_float(v(15)) or 0.0
        hs50 = to_float(v(17)) or 0.0
        hs100 = to_float(v(19)) or 0.0
        heures_normales = to_float(v(13)) or 0.0
        heures_retenir = to_float(v(37)) or 0.0
        code_evenement = normalize_text(v(11))
        duree_evenement = to_float(v(12))
        overtime_hours = round(hs25 + hs50 + hs100, 2)
        worked_hours = round(heures_normales + hs25 + hs50 + hs100, 2)
        absence_hours = round(duree_evenement or 0.0, 2) if code_evenement in ABSENCE_EVENT_CODES else 0.0
        is_absence_day = 1 if absence_hours > 0 else 0
        is_overtime_day = 1 if overtime_hours > 0 else 0

        profil = normalize_text(v(profil_idx)) if profil_idx is not None else ""
        is_holiday = 0
        if jour_fete_idx is not None:
            is_holiday = 1 if (to_float(v(jour_fete_idx)) or 0.0) >= 1.0 else 0

        # Structural overtime (fixed 0.5h) based on validated in/out #01/#02
        t1 = to_minutes(v(hv1_idx)) if hv1_idx is not None else None
        t2 = to_minutes(v(hv2_idx)) if hv2_idx is not None else None
        t1d = (t1 % 1440) if t1 is not None else None
        t2d = (t2 % 1440) if t2 is not None else None

        hs_struct_25 = 0.0
        hs_struct_50 = 0.0
        if not is_holiday and t1d is not None and t2d is not None:
            if profil == "S4" and t1d <= 375 and t2d >= 855:
                hs_struct_25 = 0.5
            elif profil == "S5" and t1d <= 855 and t2d >= 1335:
                hs_struct_50 = 0.5
            elif profil == "S7" and t1d <= 1335 and t2d >= 375:
                hs_struct_25 = 0.5
            elif profil == "S43" and t1d <= 855 and t2d >= 375:
                hs_struct_25 = 0.5
            elif profil == "S44" and t1d <= 1335 and t2d >= 855:
                hs_struct_25 = 0.5

        # Holiday overtime split (50% day 06-22, else 100%)
        hs_fete_50 = 0.0
        hs_fete_100 = 0.0
        if is_holiday and overtime_hours > 0:
            times = [to_minutes(v(i)) if i is not None else None for i in hv_idxs]
            intervals: list[tuple[int, int]] = []
            for j in range(0, 10, 2):
                a = times[j]
                b = times[j + 1] if j + 1 < len(times) else None
                if a is None or b is None:
                    continue
                intervals.append((a, b))

            total_min = 0
            day_min = 0
            for a, b in intervals:
                total_min += interval_minutes(a, b)
                day_min += overlap_day_minutes(a, b)

            if total_min > 0:
                ratio = min(max(day_min / total_min, 0.0), 1.0)
                hs_fete_50 = round(overtime_hours * ratio, 2)
                hs_fete_100 = round(overtime_hours - hs_fete_50, 2)
            else:
                hs_fete_50 = overtime_hours
                hs_fete_100 = 0.0

        # Conjoncturelle = remainder
        hs_conj = max(round(overtime_hours - hs_fete_50 - hs_fete_100 - hs_struct_25 - hs_struct_50, 2), 0.0)

        rows.append(
            (
                monthly_file.year,
                monthly_file.month,
                month_key,
                str(v(7) or ""),
                v(8),
                v(9),
                normalize_text(v(6)),
                to_iso_date(v(10)),
                normalize_text(v(0)),
                normalize_text(v(1)),
                normalize_text(v(2)),
                normalize_text(v(3)),
                normalize_text(v(4)),
                normalize_text(v(5)),
                code_evenement,
                duree_evenement,
                to_float(v(13)),
                hs25,
                hs50,
                hs100,
                to_float(v(27)),
                heures_retenir,
                to_float(v(39)),
                to_float(v(41)),
                to_float(v(43)),
                to_float(v(45)),
                to_float(v(47)),
                normalize_text(v(49)),
                to_float(v(50)),
                normalize_text(v(51)),
                normalize_text(v(52)),
                hs_fete_50,
                hs_fete_100,
                hs_struct_25,
                hs_struct_50,
                hs_conj,
                absence_hours,
                worked_hours,
                overtime_hours,
                is_absence_day,
                is_overtime_day,
            )
        )
    return rows


def record_import(connection, monthly_file: MonthlyFile, row_count: int) -> None:
    stat = monthly_file.path.stat()
    connection.execute(
        """
        INSERT INTO import_runs (
            source_type, year, month, file_name, file_path, file_mtime, file_size, row_count, imported_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            monthly_file.source_type,
            monthly_file.year,
            monthly_file.month,
            monthly_file.path.name,
            str(monthly_file.path),
            stat.st_mtime,
            stat.st_size,
            row_count,
            datetime.now().isoformat(timespec="seconds"),
        ),
    )


def import_all_months(root: Path = RAW_DIR) -> dict[str, int]:
    initialize_database()
    discovered = discover_monthly_files(root)
    totals = {"base": 0, "paie": 0, "pntg": 0}
    with connect() as connection:
        for monthly_file in discovered["base"]:
            rows = load_base_rows(monthly_file)
            connection.executemany(
                """
                INSERT OR REPLACE INTO employees_monthly VALUES (
                    ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
                )
                """,
                rows,
            )
            record_import(connection, monthly_file, len(rows))
            totals["base"] += len(rows)

        for monthly_file in discovered["paie"]:
            rows = load_payroll_rows(monthly_file)
            connection.executemany(
                """
                INSERT INTO payroll_lines (
                    year, month, month_key, matricule, type_paie, date_paie, statut, entite_gestion,
                    filiale, division_paie, entite_affectation, poste, nom_element, reporting_name,
                    ordre_affichage, valeur, is_overtime_amount, is_overtime_hours, is_gross, is_net,
                    payroll_category, in_mass
                ) VALUES (
                    ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
                )
                """,
                rows,
            )
            record_import(connection, monthly_file, len(rows))
            totals["paie"] += len(rows)

        for monthly_file in discovered["pntg"]:
            rows = load_pointage_rows(monthly_file)
            connection.executemany(
                """
                INSERT INTO pointage_daily (
                    year, month, month_key, matricule, nom, prenom, category_label, date_pointage,
                    entite_gestion, direction, sous_direction, departement, service, groupe_gestion,
                    code_evenement, duree_evenement,
                    heures_normales_variation, hs25_variation, hs50_variation, hs100_variation,
                    heures_a_payer_variation, heures_retenir_variation, retard_variation, jour_retraite_variation,
                    jour_fete_variation, panier_poste1_variation, panier_poste3_variation, cycle, rang,
                    profil_horaire, libelle_profil_horaire,
                    hs_fete_50, hs_fete_100, hs_struct_25, hs_struct_50, hs_conjoncturelle,
                    absence_hours, worked_hours, overtime_hours, is_absence_day, is_overtime_day
                ) VALUES (
                    ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
                )
                """,
                rows,
            )
            record_import(connection, monthly_file, len(rows))
            totals["pntg"] += len(rows)
    return totals


def rebuild_warehouse(root: Path = RAW_DIR) -> dict[str, int]:
    reset_database()
    return import_all_months(root)


def purge_uploads(root: Path, *, max_age_days: int = 30) -> int:
    if not root.exists():
        return 0
    cutoff = datetime.now().timestamp() - (max_age_days * 86400)
    deleted = 0
    for path in root.iterdir():
        if not path.is_file():
            continue
        try:
            if path.stat().st_mtime < cutoff:
                path.unlink(missing_ok=True)
                deleted += 1
        except OSError:
            continue
    return deleted


def validate_triplet_filenames(base_path: Path, paie_path: Path, pntg_path: Path) -> str | None:
    base_file = parse_monthly_file(base_path)
    paie_file = parse_monthly_file(paie_path)
    pntg_file = parse_monthly_file(pntg_path)
    if base_file is None or base_file.source_type != "base":
        return "Fichier Base oracle non reconnu (nom attendu: 'Base oracle MM YYYY')."
    if paie_file is None or paie_file.source_type != "paie":
        return "Fichier Paie non reconnu (nom attendu: 'Paie MM YYYY')."
    if pntg_file is None or pntg_file.source_type != "pntg":
        return "Fichier pntg non reconnu (nom attendu: 'pntg MM YYYY')."
    if base_file.month_key != paie_file.month_key or base_file.month_key != pntg_file.month_key:
        return f"Les 3 fichiers ne correspondent pas a la meme periode: {base_file.month_key}, {paie_file.month_key}, {pntg_file.month_key}."
    return None


def import_month_triplet(base_path: Path, paie_path: Path, pntg_path: Path, *, allow_replace: bool = False) -> dict[str, int | str]:
    """Import a single month using exactly 3 files (base, paie, pntg).

    This replaces any existing data for that month_key across all tables.
    """
    initialize_database()

    base_file = parse_monthly_file(base_path)
    paie_file = parse_monthly_file(paie_path)
    pntg_file = parse_monthly_file(pntg_path)

    if base_file is None:
        raise ValueError(f"Fichier base non reconnu: {base_path.name}")
    if paie_file is None:
        raise ValueError(f"Fichier paie non reconnu: {paie_path.name}")
    if pntg_file is None:
        raise ValueError(f"Fichier pntg non reconnu: {pntg_path.name}")

    if base_file.source_type != "base":
        raise ValueError(f"Le fichier base n'est pas de type 'Base oracle': {base_path.name}")
    if paie_file.source_type != "paie":
        raise ValueError(f"Le fichier paie n'est pas de type 'Paie': {paie_path.name}")
    if pntg_file.source_type != "pntg":
        raise ValueError(f"Le fichier pointage n'est pas de type 'pntg': {pntg_path.name}")

    month_key = base_file.month_key
    if paie_file.month_key != month_key or pntg_file.month_key != month_key:
        raise ValueError(
            "Les 3 fichiers ne correspondent pas a la meme periode: "
            f"base={base_file.month_key}, paie={paie_file.month_key}, pntg={pntg_file.month_key}"
        )

    totals: dict[str, int | str] = {"base": 0, "paie": 0, "pntg": 0, "month_key": month_key}
    with connect() as connection:
        if not allow_replace:
            exists = connection.execute(
                "SELECT 1 FROM employees_monthly WHERE month_key = ? LIMIT 1",
                (month_key,),
            ).fetchone()
            exists = exists or connection.execute(
                "SELECT 1 FROM payroll_lines WHERE month_key = ? LIMIT 1",
                (month_key,),
            ).fetchone()
            exists = exists or connection.execute(
                "SELECT 1 FROM pointage_daily WHERE month_key = ? LIMIT 1",
                (month_key,),
            ).fetchone()
            if exists:
                raise ValueError(f"La periode {month_key} existe deja dans la base. Suppression requise avant re-import.")
        else:
            # Replace the month atomically: wipe then insert.
            connection.execute("DELETE FROM employees_monthly WHERE month_key = ?", (month_key,))
            connection.execute("DELETE FROM payroll_lines WHERE month_key = ?", (month_key,))
            connection.execute("DELETE FROM pointage_daily WHERE month_key = ?", (month_key,))

        base_rows = load_base_rows(base_file)
        connection.executemany(
            """
            INSERT OR REPLACE INTO employees_monthly VALUES (
                ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
            )
            """,
            base_rows,
        )
        record_import(connection, base_file, len(base_rows))
        totals["base"] = len(base_rows)

        paie_rows = load_payroll_rows(paie_file)
        connection.executemany(
            """
            INSERT INTO payroll_lines (
                year, month, month_key, matricule, type_paie, date_paie, statut, entite_gestion,
                filiale, division_paie, entite_affectation, poste, nom_element, reporting_name,
                ordre_affichage, valeur, is_overtime_amount, is_overtime_hours, is_gross, is_net,
                payroll_category, in_mass
            ) VALUES (
                ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
            )
            """,
            paie_rows,
        )
        record_import(connection, paie_file, len(paie_rows))
        totals["paie"] = len(paie_rows)

        pntg_rows = load_pointage_rows(pntg_file)
        connection.executemany(
            """
            INSERT INTO pointage_daily (
                year, month, month_key, matricule, nom, prenom, category_label, date_pointage,
                entite_gestion, direction, sous_direction, departement, service, groupe_gestion,
                code_evenement, duree_evenement,
                heures_normales_variation, hs25_variation, hs50_variation, hs100_variation,
                heures_a_payer_variation, heures_retenir_variation, retard_variation, jour_retraite_variation,
                jour_fete_variation, panier_poste1_variation, panier_poste3_variation, cycle, rang,
                profil_horaire, libelle_profil_horaire,
                hs_fete_50, hs_fete_100, hs_struct_25, hs_struct_50, hs_conjoncturelle,
                absence_hours, worked_hours, overtime_hours, is_absence_day, is_overtime_day
            ) VALUES (
                ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
            )
            """,
            pntg_rows,
        )
        record_import(connection, pntg_file, len(pntg_rows))
        totals["pntg"] = len(pntg_rows)

    return totals  # includes month_key


def delete_period(month_key: str) -> dict[str, int]:
    """Delete all data for a given month_key across all tables."""
    initialize_database()
    try:
        year = int(month_key[:4])
        month = int(month_key[5:7])
    except Exception as exc:  # noqa: BLE001
        raise ValueError(f"Periode invalide: {month_key}") from exc

    with connect() as connection:
        cur = connection.execute("DELETE FROM employees_monthly WHERE month_key = ?", (month_key,))
        base_deleted = int(cur.rowcount or 0)
        cur = connection.execute("DELETE FROM payroll_lines WHERE month_key = ?", (month_key,))
        paie_deleted = int(cur.rowcount or 0)
        cur = connection.execute("DELETE FROM pointage_daily WHERE month_key = ?", (month_key,))
        pntg_deleted = int(cur.rowcount or 0)

        # Import history is tracked by year/month.
        cur = connection.execute("DELETE FROM import_runs WHERE year = ? AND month = ?", (year, month))
        history_deleted = int(cur.rowcount or 0)

    return {
        "employees_monthly": base_deleted,
        "payroll_lines": paie_deleted,
        "pointage_daily": pntg_deleted,
        "import_runs": history_deleted,
    }


def inventory_snapshot(root: Path = RAW_DIR) -> list[dict[str, object]]:
    inventory: list[dict[str, object]] = []
    for source_type, monthly_files in discover_monthly_files(root).items():
        for monthly_file in monthly_files:
            stat = monthly_file.path.stat()
            inventory.append(
                {
                    "source_type": source_type,
                    "period": monthly_file.month_key,
                    "file_name": monthly_file.path.name,
                    "size_mb": round(stat.st_size / (1024 * 1024), 2),
                    "modified_at": datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
                }
            )
    return inventory
