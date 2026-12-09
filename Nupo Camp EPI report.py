"""Nupo Camp EPI report.

Builds the same report sheets as "PRF EPI report.py" from the Nupo Camp workbook.
Each sheet is one vaccination session named d.m.yy (yy = Buddhist year, e.g. 8.1.69
= 8 Jan 2026); the sheet name provides the vaccine/visit date.
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font
from openpyxl.styles import PatternFill


TARGET_YEAR = 2026

ORGANIZATION = "Nupo Camp"
PROJECT_NAME = ""
DISTRICT_EHO = ""
TOWNSHIP_EHO = ""
TWP_MIMU = ""
CLINIC_NAME = "Nupo Camp"

SHEET_NAME_PATTERN = re.compile(r"^\s*(\d{1,2})\.(\d{1,2})\.(\d{2})\s*$")
BE_DATE_PATTERN = re.compile(r"(\d{4})-(\d{2})-(\d{2})")

MALE_TITLES = {"ด.ช.", "เด็กชาย", "นาย"}
FEMALE_TITLES = {"ด.ญ.", "เด็กหญิง", "นาง", "นางสาว", "น.ส."}

THAI_COLUMNS = {
    "HN": "hn",
    "คำนำหน้าชื่อ": "title",
    "ชื่อ": "child_name",
    "สกุล": "mother_name",
    "ว/ด/ป เกิด": "birth_date",
    "วัคซีนที่ได้รับ": "vaccine",
}

SUMMARY_COLUMNS = [
    "Year",
    "period",
    "Organization",
    "Project Name",
    "District (EHO)",
    "Township_EHO",
    "Twp_MIMU",
    "Clinic Name",
    "ALOD_U1",
    "ALOD_U5",
    "ALOD_>5",
    "BCG_U1",
    "BCG_U5",
    "BCG_>5",
    "OPV1_U1",
    "OPV1_U5",
    "OPV1_>5",
    "OPV2_U1",
    "OPV2_U5",
    "OPV2_>5",
    "OPV3_U1",
    "OPV3_U5",
    "OPV3_>5",
    "Penta1_U1",
    "Penta1_U5",
    "Penta1_>5",
    "Penta2_U1",
    "Penta2_U5",
    "Penta2_>5",
    "Penta3_U1",
    "Penta3_U5",
    "Penta3_>5",
    "MMR1_U1",
    "MMR1_U5",
    "MMR1_>5",
    "MMR2_U1",
    "MMR2_U5",
    "MMR2_>5",
    "JE_U1",
    "JE_U5",
    "JE_>5",
    "IPV_U1",
    "IPV_U5",
    "IPV_>5",
    "CD_U1",
    "CD_U5",
    "CD_>5",
    "Td1",
    "Td2",
    "Td At least one dose",
]

YEARLY_CUMMU_SUMMARY_COLUMNS = [
    "Year",
    "Organization",
    "Project Name",
    "District (EHO)",
    "Township_EHO",
    "Twp_MIMU",
    "Clinic Name",
    "ALOD_U1",
    "ALOD_U5",
    "ALOD_>5",
]

INDICATOR_COLUMNS = [
    "Period",
    "Organization",
    "Project Name",
    "indicator",
    "Q1 Target",
    "Q1 U1 Male",
    "Q1 U1 Female",
    "Q1 1-5 Male",
    "Q1 1-5 Female",
    "Q1 Total",
    "Q2 Target",
    "Q2 U1 Male",
    "Q2 U1 Female",
    "Q2 1-5 Male",
    "Q2 1-5 Female",
    "Q2 Total",
    "Q3 Target",
    "Q3 U1 Male",
    "Q3 U1 Female",
    "Q3 1-5 Male",
    "Q3 1-5 Female",
    "Q3 Total",
    "Q4 Target",
    "Q4 U1 Male",
    "Q4 U1 Female",
    "Q4 1-5 Male",
    "Q4 1-5 Female",
    "Q4 Total",
]

ALOD_CUMMU_INDICATOR_COLUMNS = [
    "Period",
    "Organization",
    "Project Name",
    "indicator",
    "Annual U1 Male",
    "Annual U1 Female",
    "Annual 1-5 Male",
    "Annual 1-5 Female",
    "Annual Total",
    "S1 U1 Male",
    "S1 U1 Female",
    "S1 1-5 Male",
    "S1 1-5 Female",
    "S1 Total",
    "uptoQ3 U1 Male",
    "uptoQ3 U1 Female",
    "uptoQ3 1-5 Male",
    "uptoQ3 1-5 Female",
    "uptoQ3 Total",
    "S2 U1 Male",
    "S2 U1 Female",
    "S2 1-5 Male",
    "S2 1-5 Female",
    "S2 Total",
]

INDICATOR_NAMES = [
    "Penta3 under 1-yr-old",
    "MMR1 under 1-yr-old",
    "Penta1 under 5-yr-old",
    "Penta3 under 5-yr-old",
    "MMR1 under 5-yr-old",
    "MMR2 under 5-yr-old",
    "Full dose under 5-yr-old",
    "At least one dose under 5-yr-old",
    "Td ALOD",
    "Td Two Doses",
]

UNPIVOT_EXCLUDED_VACCINES = {
    "rv2-1",
    "rv2-2",
    "rv3-1",
    "rv3-2",
    "rv3-3",
    "rabies vaccine 1",
    "rabies vaccine 2",
    "rabies vaccine 3",
    "rabies vaccine 4",
    "tt1",
    "ap",
    "dt1",
    "dt2",
    "dt3",
    "dt5",
}


def convert_thai_buddhist_dates(frame: pd.DataFrame) -> pd.DataFrame:
    date_pattern = r"^\d{4}-\d{2}-\d{2}(?:[ T]\d{2}:\d{2}:\d{2}(?:\.\d+)?)?$"
    converted_cells = 0
    converted_columns: list[str] = []

    for column in frame.columns:
        if not (
            pd.api.types.is_object_dtype(frame[column])
            or pd.api.types.is_string_dtype(frame[column])
            or pd.api.types.is_datetime64_any_dtype(frame[column])
        ):
            continue

        values = frame[column].astype("string").str.strip()
        non_empty_mask = values.notna() & values.ne("")
        if not non_empty_mask.any():
            continue

        date_like_mask = values.str.match(date_pattern, na=False)
        date_like_ratio = float(date_like_mask.sum()) / float(non_empty_mask.sum())

        normalized_name = str(column).strip().lower()
        likely_date_column = "date" in normalized_name or "วันที่" in normalized_name
        if not likely_date_column and date_like_ratio < 0.7:
            continue

        years = pd.to_numeric(values.str.slice(0, 4), errors="coerce")
        thai_mask = date_like_mask & years.ge(2400)
        if not thai_mask.any():
            continue

        new_years = (years - 543).astype("Int64").astype("string").str.zfill(4)
        values.loc[thai_mask] = (
            new_years.loc[thai_mask]
            + "-"
            + values.str.slice(5, 7).loc[thai_mask]
            + "-"
            + values.str.slice(8).loc[thai_mask]
        )

        frame[column] = values
        converted_cells += int(thai_mask.sum())
        converted_columns.append(str(column))

    if converted_cells > 0:
        print(
            "INFO: Converted "
            f"{converted_cells} Thai Buddhist date value(s) to Gregorian in column(s): "
            f"{', '.join(converted_columns)}"
        )
    else:
        print("INFO: No Thai Buddhist calendar dates found to convert.")

    return frame


def normalize_sex_column(frame: pd.DataFrame) -> pd.DataFrame:
    normalized_columns = {str(col).strip().lower(): col for col in frame.columns}
    sex_column = normalized_columns.get("sex") or normalized_columns.get("เพศ")

    if not sex_column:
        print("WARNING: Sex column not found, skipping sex normalization.")
        return frame

    values = frame[sex_column].astype("string").str.strip().str.lower()
    mapping = {
        "ชาย": "M",
        "หญิง": "F",
        "m": "M",
        "male": "M",
        "f": "F",
        "female": "F",
    }

    normalized = values.map(mapping)
    normalized = normalized.where(values.notna() & values.ne(""), "NA")
    normalized = normalized.fillna("NA")
    frame[sex_column] = normalized

    print(f"INFO: Normalized sex values in column '{sex_column}' to M/F/NA")
    return frame


def standardize_vaccine_names(frame: pd.DataFrame) -> pd.DataFrame:
    normalized_columns = {str(col).strip().lower(): col for col in frame.columns}
    vaccine_column = normalized_columns.get("vaccine")

    if not vaccine_column:
        print("WARNING: Vaccine column not found, skipping vaccine name standardization.")
        return frame

    def map_vaccine_name(value: object) -> str:
        text = str(value).strip()
        compact = " ".join(text.lower().split())

        if compact.startswith("dtp-hb-hib"):
            suffix = compact.removeprefix("dtp-hb-hib").strip().replace(" ", "")
            return f"Penta{suffix}" if suffix else "Penta"

        if compact.startswith("dtp-ipv-hb-hib"):
            suffix = compact.removeprefix("dtp-ipv-hb-hib").strip().replace(" ", "")
            return f"hexa{suffix}" if suffix else "hexa"

        if compact in {"measles/mmr", "mmrv1", "mmrs"}:
            return "MMR1"

        if compact == "mmrv2":
            return "MMR2"

        return text

    frame[vaccine_column] = frame[vaccine_column].map(map_vaccine_name)
    print("INFO: Standardized vaccine names in Combined sheet for requested mappings")
    return frame


def add_age_at_dose_column(frame: pd.DataFrame) -> pd.DataFrame:
    normalized_columns = {str(col).strip().lower().replace(" ", "_"): col for col in frame.columns}
    birth_column = normalized_columns.get("birth_date")
    vaccine_column = normalized_columns.get("vaccine_date")
    visit_column = normalized_columns.get("visit_number") or normalized_columns.get("visited_number")

    if not birth_column or not vaccine_column:
        print("WARNING: age_at_dose not added because birth_date or vaccine_date column is missing.")
        return frame

    birth_dates = pd.to_datetime(frame[birth_column], errors="coerce")
    vaccine_dates = pd.to_datetime(frame[vaccine_column], errors="coerce")

    month_diff = (vaccine_dates.dt.year - birth_dates.dt.year) * 12 + (vaccine_dates.dt.month - birth_dates.dt.month)
    month_diff = month_diff - (vaccine_dates.dt.day < birth_dates.dt.day).astype("Int64")

    earlier_than_birth_mask = vaccine_dates < birth_dates
    if earlier_than_birth_mask.any():
        if visit_column:
            visit_values = frame.loc[earlier_than_birth_mask, visit_column].dropna().astype(str).str.strip()
            unique_visits = sorted({value for value in visit_values if value})
            if unique_visits:
                preview_limit = 30
                preview_visits = unique_visits[:preview_limit]
                preview_text = ", ".join(preview_visits)
                if len(unique_visits) > preview_limit:
                    preview_text = f"{preview_text}, ..."
                print(
                    "WARNING: visited_number "
                    f"{preview_text} were vaccination date is earlier than birth date"
                )
            else:
                print("WARNING: Found rows where vaccination date is earlier than birth date")
        else:
            print("WARNING: Found rows where vaccination date is earlier than birth date")

    invalid_mask = birth_dates.isna() | vaccine_dates.isna() | earlier_than_birth_mask | (month_diff < 0)
    month_diff = month_diff.mask(invalid_mask, 99999)

    frame["age_at_dose"] = month_diff.astype("Int64")
    print("INFO: Added age_at_dose column in completed months using vaccine_date - birth_date (errors set to 99999)")
    return frame


def add_visit_age_column(frame: pd.DataFrame) -> pd.DataFrame:
    normalized_columns = {str(col).strip().lower().replace(" ", "_"): col for col in frame.columns}
    birth_column = normalized_columns.get("birth_date")
    visit_date_column = normalized_columns.get("visit_date")
    visit_column = normalized_columns.get("visit_number") or normalized_columns.get("visited_number")

    if not birth_column or not visit_date_column:
        print("WARNING: visit_age not added because birth_date or visit_date column is missing.")
        return frame

    birth_dates = pd.to_datetime(frame[birth_column], errors="coerce")
    visit_dates = pd.to_datetime(frame[visit_date_column], errors="coerce")

    month_diff = (visit_dates.dt.year - birth_dates.dt.year) * 12 + (visit_dates.dt.month - birth_dates.dt.month)
    month_diff = month_diff - (visit_dates.dt.day < birth_dates.dt.day).astype("Int64")

    earlier_than_birth_mask = visit_dates < birth_dates
    if earlier_than_birth_mask.any():
        if visit_column:
            visit_values = frame.loc[earlier_than_birth_mask, visit_column].dropna().astype(str).str.strip()
            unique_visits = sorted({value for value in visit_values if value})
            if unique_visits:
                preview_limit = 30
                preview_visits = unique_visits[:preview_limit]
                preview_text = ", ".join(preview_visits)
                if len(unique_visits) > preview_limit:
                    preview_text = f"{preview_text}, ..."
                print(
                    "WARNING: visited_number "
                    f"{preview_text} were visit date is earlier than birth date"
                )
            else:
                print("WARNING: Found rows where visit date is earlier than birth date")
        else:
            print("WARNING: Found rows where visit date is earlier than birth date")

    invalid_mask = birth_dates.isna() | visit_dates.isna() | earlier_than_birth_mask | (month_diff < 0)
    month_diff = month_diff.mask(invalid_mask, 99999)

    frame["visit_age"] = month_diff.astype("Int64")
    print("INFO: Added visit_age column in completed months using visit_date - birth_date (errors set to 99999)")
    return frame


def map_vaccine_group(vaccine_value: object) -> str | None:
    vaccine = str(vaccine_value).strip().lower()
    vaccine_compact = " ".join(vaccine.split())

    if vaccine_compact == "bcg":
        return "BCG"
    if vaccine_compact == "opv1":
        return "OPV1"
    if vaccine_compact == "opv2":
        return "OPV2"
    if vaccine_compact == "opv3":
        return "OPV3"
    if vaccine_compact in {"dtp-hb-hib 1", "hbv1"}:
        return "Penta1"
    if vaccine_compact in {"dtp-hb-hib 2", "dtp-ipv-hb-hib2", "hbv2"}:
        return "Penta2"
    if vaccine_compact == "dtp-hb-hib 3":
        return "Penta3"
    if vaccine_compact == "penta1":
        return "Penta1"
    if vaccine_compact in {"penta2", "hexa2"}:
        return "Penta2"
    if vaccine_compact == "penta3":
        return "Penta3"
    if vaccine_compact in {"measles/mmr", "mmrv1", "mmrs"}:
        return "MMR1"
    if vaccine_compact in {"mmr2", "mmrv2"}:
        return "MMR2"
    if vaccine_compact == "mmr1":
        return "MMR1"
    if vaccine_compact.startswith("je"):
        return "JE"
    if vaccine_compact == "ipv1":
        return "IPV"
    if vaccine_compact in {"dt1", "tt1"}:
        return "Td1"
    if vaccine_compact == "dt2":
        return "Td2"
    if vaccine_compact.startswith("dt") or vaccine_compact.startswith("tt"):
        return "TdAny"
    return None


def session_date_from_sheet_name(sheet_name: str) -> pd.Timestamp | None:
    """Return the Gregorian session date for names like '8.1.69', else None."""
    match = SHEET_NAME_PATTERN.match(sheet_name)
    if not match:
        return None
    day, month, be_short = (int(part) for part in match.groups())
    year = 2500 + be_short - 543
    try:
        return pd.Timestamp(year=year, month=month, day=day)
    except ValueError:
        return None


def parse_buddhist_date(value: object) -> pd.Timestamp:
    match = BE_DATE_PATTERN.search(str(value))
    if not match:
        return pd.NaT
    year, month, day = (int(part) for part in match.groups())
    if year >= 2400:
        year -= 543
    try:
        return pd.Timestamp(year=year, month=month, day=day)
    except ValueError:
        return pd.NaT


def standardize_vaccine(value: object) -> str:
    """Map Nupo vaccine labels to the names used by the PRF report logic.

    Doses the PRF report does not count (boosters, rotavirus, HepB, DTP4/5) get
    names that the PRF vaccine grouping ignores.
    """
    text = " ".join(str(value).split())
    upper = text.upper()

    def dose(prefix: str) -> str:
        return re.sub(r"\D.*", "", upper.removeprefix(prefix).strip())

    if upper.startswith("BCG"):
        return "BCG"
    if upper.startswith("DTP-HB+HIB"):
        return "Penta" + dose("DTP-HB+HIB")
    if upper.startswith("DTP"):
        return "Penta" + dose("DTP")
    if upper.startswith("OPV"):
        return "OPV" + dose("OPV")
    if upper.startswith("IPV"):
        return "IPV" + dose("IPV")
    if upper.startswith("MMR"):
        return "MMR" + dose("MMR")
    if upper.startswith("LAJE"):
        return "JE" + dose("LAJE")
    if upper.startswith("DT"):
        return "dT" + dose("DT")
    if upper.startswith("HBV"):
        return "HepB" + dose("HBV")
    return text


def sex_from_title(value: object) -> str:
    title = str(value).strip()
    if title in MALE_TITLES:
        return "M"
    if title in FEMALE_TITLES:
        return "F"
    return "NA"


def load_session_sheets(input_path: Path) -> pd.DataFrame:
    workbook = pd.ExcelFile(input_path)
    frames: list[pd.DataFrame] = []

    for sheet in workbook.sheet_names:
        session_date = session_date_from_sheet_name(sheet)
        if session_date is None or session_date.year != TARGET_YEAR:
            print(f"INFO: Skipped sheet '{sheet.strip()}' (not a {TARGET_YEAR} session sheet)")
            continue

        frame = pd.read_excel(input_path, sheet_name=sheet, header=1)
        frame.columns = [str(col).strip() for col in frame.columns]
        missing = [col for col in ("HN", "วัคซีนที่ได้รับ") if col not in frame.columns]
        if missing:
            print(f"WARNING: Sheet '{sheet.strip()}' skipped, missing column(s): {', '.join(missing)}")
            continue

        frame = frame.rename(columns=THAI_COLUMNS)
        frame = frame.dropna(subset=["hn", "vaccine"])
        frame["session_sheet"] = sheet.strip()
        frame["visit_date"] = session_date
        frame["vaccine_date"] = session_date
        frames.append(frame)
        print(f"INFO: Loaded sheet '{sheet.strip()}' ({session_date.date()}) with {len(frame)} row(s)")

    if not frames:
        raise ValueError(f"No {TARGET_YEAR} session sheets (names like 8.1.69) were found.")

    return pd.concat(frames, ignore_index=True)


def prepare_frame(raw: pd.DataFrame) -> pd.DataFrame:
    frame = raw.copy()
    frame["hn"] = frame["hn"].astype(str).str.strip().str.lstrip("0")

    if "birth_date" in frame.columns:
        frame["birth_date"] = frame["birth_date"].map(parse_buddhist_date)
        print("INFO: Converted birth_date (ว/ด/ป เกิด) from Buddhist to Gregorian year")
    else:
        frame["birth_date"] = pd.NaT
        print("WARNING: birth_date column (ว/ด/ป เกิด) not found")

    frame["sex"] = frame["title"].map(sex_from_title) if "title" in frame.columns else "NA"
    frame["vaccine"] = frame["vaccine"].map(standardize_vaccine)

    frame = frame.sort_values(["hn", "visit_date"], kind="stable")
    frame["visit_number"] = frame.groupby("hn")["visit_date"].rank(method="dense").astype(int)

    duplicate_mask = frame.duplicated(subset=["hn", "vaccine"], keep="first")
    if duplicate_mask.any():
        print(
            f"WARNING: {int(duplicate_mask.sum())} duplicate row(s) found based on 'hn' + 'vaccine'. "
            "Keeping first occurrence and deleting the rest."
        )
        frame = frame.loc[~duplicate_mask]
    else:
        print("INFO: No duplicates found based on 'hn' + 'vaccine'.")

    frame = frame.sort_values(["vaccine_date", "hn"], kind="stable").reset_index(drop=True)
    ordered = [
        "session_sheet", "visit_date", "vaccine_date", "hn", "title", "sex",
        "child_name", "mother_name", "birth_date", "visit_number", "vaccine",
    ]
    ordered = [col for col in ordered if col in frame.columns]
    return frame[ordered + [col for col in frame.columns if col not in ordered]]


def apply_site_labels(frame: pd.DataFrame) -> pd.DataFrame:
    labels = {
        "Organization": ORGANIZATION,
        "Project Name": PROJECT_NAME,
        "District (EHO)": DISTRICT_EHO,
        "Township_EHO": TOWNSHIP_EHO,
        "Twp_MIMU": TWP_MIMU,
        "Clinic Name": CLINIC_NAME,
    }
    for column, value in labels.items():
        if column in frame.columns:
            frame[column] = value
    return frame


def create_summary_sheet(frame: pd.DataFrame) -> pd.DataFrame:
    normalized_columns = {str(col).strip().lower().replace(" ", "_"): col for col in frame.columns}
    vaccine_date_column = normalized_columns.get("vaccine_date")
    vaccine_column = normalized_columns.get("vaccine")
    beneficiary_column = normalized_columns.get("beneficiary_code") or normalized_columns.get("hn")

    if not vaccine_date_column or not vaccine_column:
        print("WARNING: Summary sheet could not be generated because vaccine_date or vaccine column is missing.")
        return pd.DataFrame(columns=SUMMARY_COLUMNS)

    if beneficiary_column != normalized_columns.get("beneficiary_code"):
        print("WARNING: beneficiary_code column not found. Using 'hn' as unique beneficiary identifier.")

    work = frame.copy()
    work[vaccine_date_column] = pd.to_datetime(work[vaccine_date_column], errors="coerce")
    work = work.dropna(subset=[vaccine_date_column, beneficiary_column])

    if work.empty:
        print("WARNING: Summary sheet generated with no rows because required values are missing.")
        return pd.DataFrame(columns=SUMMARY_COLUMNS)

    work["beneficiary_id"] = work[beneficiary_column].astype(str).str.strip()
    work = work[work["beneficiary_id"] != ""]
    work["Year"] = work[vaccine_date_column].dt.year.astype("Int64")
    work["period"] = (
        "Q" + work[vaccine_date_column].dt.quarter.astype("Int64").astype(str) + "_" + work["Year"].astype(str)
    )

    work["vaccine_group"] = work[vaccine_column].map(map_vaccine_group)
    work["age_months"] = pd.to_numeric(work.get("age_at_dose"), errors="coerce")
    summary_rows: list[dict[str, object]] = []

    u1_rules: dict[str, tuple[int, int]] = {
        "BCG": (0, 11),
        "Penta1": (2, 11),
        "Penta2": (3, 11),
        "Penta3": (4, 11),
        "MMR1": (9, 11),
    }
    default_u1_rule = (0, 11)
    u5_rule = (12, 59)

    for period_value in sorted(work["period"].dropna().unique()):
        period_frame = work[work["period"] == period_value]
        year_value = int(period_frame["Year"].dropna().iloc[0])

        row: dict[str, object] = {
            "Year": year_value,
            "period": period_value,
            "Organization": "PRF",
            "Project Name": "REACH-KK",
            "District (EHO)": "",
            "Township_EHO": "",
            "Twp_MIMU": "Phop Phra",
            "Clinic Name": "Umpium Camp",
        }

        def unique_count_by_age(min_age: int, max_age: int, vaccine_group: str | None = None) -> int:
            subset = period_frame[period_frame["age_months"].between(min_age, max_age, inclusive="both")]
            if vaccine_group is not None:
                subset = subset[subset["vaccine_group"] == vaccine_group]
            return int(subset["beneficiary_id"].nunique())

        def unique_count_over_5(vaccine_group: str | None = None) -> int:
            subset = period_frame[period_frame["age_months"] >= 60]
            if vaccine_group is not None:
                subset = subset[subset["vaccine_group"] == vaccine_group]
            return int(subset["beneficiary_id"].nunique())

        row["ALOD_U1"] = unique_count_by_age(0, 11)
        row["ALOD_U5"] = unique_count_by_age(11, 59)
        row["ALOD_>5"] = unique_count_over_5()

        for antigen in ["BCG", "OPV1", "OPV2", "OPV3", "Penta1", "Penta2", "Penta3", "MMR1", "MMR2", "JE", "IPV", "CD"]:
            u1_min, u1_max = u1_rules.get(antigen, default_u1_rule)
         
