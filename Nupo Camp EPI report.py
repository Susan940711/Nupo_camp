"""Nupo Camp EPI report.

Builds the same report sheets as "PRF EPI report.py" from the Nupo Camp workbook.
Each sheet is one vaccination session named d.m.yy (yy = Buddhist year, e.g. 8.1.69
= 8 Jan 2026); the sheet name provides the vaccine/visit date.
"""
from __future__ import annotations

import argparse
import importlib.util
import re
import sys
from pathlib import Path

import pandas as pd

PRF_SCRIPT = Path(__file__).resolve().parent.parent / "PRF EPI report.py"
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


def load_prf_module():
    spec = importlib.util.spec_from_file_location("prf_epi_pipeline", str(PRF_SCRIPT))
    if spec is None or spec.loader is None:
        raise ImportError(f"Could not import {PRF_SCRIPT}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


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


def combine_sheets(input_path: Path, output_path: Path, sheet_name: str = "Combined") -> None:
    prf = load_prf_module()

    raw = load_session_sheets(Path(input_path))
    combined = prepare_frame(raw)
    print(f"INFO: Combined {combined['session_sheet'].nunique()} session sheet(s) into {len(combined)} row(s)")

    combined = prf.add_age_at_dose_column(combined)
    combined = prf.add_visit_age_column(combined)

    summary = apply_site_labels(prf.create_summary_sheet(combined))
    yearly = apply_site_labels(prf.create_yearly_cummu_summary_sheet(combined))
    indicator = apply_site_labels(prf.create_indicator_sheet(combined))
    alod = apply_site_labels(prf.create_alod_cummu_indicator_sheet(combined))
    unpivot = prf.create_unpivot_sheet(combined)

    with pd.ExcelWriter(
        output_path, engine="openpyxl", date_format="yyyy-mm-dd", datetime_format="yyyy-mm-dd"
    ) as writer:
        combined.to_excel(writer, index=False, sheet_name=sheet_name)
        summary.to_excel(writer, index=False, sheet_name="Summary")
        yearly.to_excel(writer, index=False, sheet_name="yearly_cummu_summary")
        indicator.to_excel(writer, index=False, sheet_name="Indicator")
        alod.to_excel(writer, index=False, sheet_name="alod_cummu_indicator")
        unpivot.to_excel(writer, index=False, sheet_name="Unpivot")
        prf.highlight_invalid_age_hn_cells(writer, combined, sheet_name)


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")

    parser = argparse.ArgumentParser(description="Nupo Camp EPI report (2026 session sheets).")
    parser.add_argument("input_path", type=Path, help="Nupo Camp source workbook")
    parser.add_argument("output_path", type=Path, nargs="?", default=Path("Nupo_Camp_EPI_report.xlsx"))
    args = parser.parse_args()
    combine_sheets(args.input_path, args.output_path)
    print(f"Created {args.output_path} from {args.input_path}")


if __name__ == "__main__":
    main()
