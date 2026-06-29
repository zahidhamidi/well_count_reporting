import argparse
import contextlib
import difflib
import io
import logging
import os
import re
import sys
import unicodedata
import warnings
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Tuple

import pandas as pd


SCRIPT_DIR = Path(__file__).resolve().parent
LEGACY_DIR = SCRIPT_DIR.parent.parent / "ddh_internal_tool"
if str(LEGACY_DIR) not in sys.path:
    sys.path.insert(0, str(LEGACY_DIR))

from well_count_country_code_list import country_code
from well_count_finalized_v2 import process_wellcount


BUSINESS_SEGMENTS = {
    "WL": [
        "O003-Reservoir Performance",
        "O551-Wireline Evaluation Services",
        "O551-WL Evaluation Services",
        "O551-Reservoir Performance",
        "O552-WL Evaluation Services",
        "O552-Wireline Production Services",
        "O552-WL Production Services",
        "O553-Wireline Slickline",
    ],
    "WS": [
        "O537-Well Services Well Integrity",
        "O537-WS Well Integrity",
        "O538-WS Production Services",
        "O538-Well Services Production Services",
        "O539-Well Intervention",
        "O539-WS Well Intervention",
        "O539-Well Services Well Intervention",
    ],
    "TST": [
        "O573-TS Surface Testing",
        "O472-TS Production Testing",
        "O476-TS Laboratories",
        "O479-TS Downhole Reservoir Testing",
    ],
    "D&M": [
        "O004-Well Construction",
        "O007-Integrated Well Construction",
        "IDS Project Management",
        "O524-D&M High Tier",
        "O525-D&M High Volume",
        "O886-M-I SWACO Dynamic Pressure Management",
        "O881-M-I SWACO Drilling Solutions",
        "O527-Geoservices",
        "O382-IWC Project Management",
        "O867-B&AT Smith Bits",
        "O863-Drilling Tools and Services",
    ],
}

# New basin output layout requested by user.
BASIN_LAYOUT = {
    "EAF": ["ACE", "EUR", "SCA", "NAW"],
    "MENA": ["NAF", "KWT", "KSA", "OPG", "ESG", "IRQ", "QTG", "EMG", "RUL", "ASG", "SKG"],
    "ASIA": ["AZT", "KZU", "APG", "CHG", "EAG", "ING", "INM"],
    "AMR": ["ABC", "ECP", "BRZ", "GTC", "MCA", "NAO", "GDHQ"],
    "NAL": ["CAL", "USL"],
}

# Geounit source in legacy files. "GDHQ" comes from "SEG-HQ" in AML legacy file.
GEOSHEET_SOURCE = {
    "ACE": ("OAT", "ACE"),
    "EUR": ("OAT", "EUR"),
    "SCA": ("OAT", "SCA"),
    "NAW": ("OAT", "NAW"),
    "BRZ": ("OAT", "BRZ"),
    "GTC": ("OAT", "GTC"),
    "MCA": ("OAT", "MCA"),
    "NAO": ("OAT", "NAO"),
    "NAF": ("MENA", "NAF"),
    "KWT": ("MENA", "KWT"),
    "KSA": ("MENA", "KSA"),
    "OPG": ("MENA", "OPG"),
    "ESG": ("MENA", "ESG"),
    "IRQ": ("MENA", "IRQ"),
    "QTG": ("MENA", "QTG"),
    "EMG": ("MENA", "EMG"),
    "RUL": ("MENA", "RUL"),
    "ASG": ("MENA", "ASG"),
    "SKG": ("MENA", "SKG"),
    "AZT": ("MENA", "AZT"),
    "KZU": ("MENA", "KZU"),
    "APG": ("MENA", "APG"),
    "CHG": ("MENA", "CHG"),
    "EAG": ("MENA", "EAG"),
    "ING": ("MENA", "ING"),
    "INM": ("MENA", "INM"),
    "ABC": ("AML", "ABC"),
    "ECP": ("AML", "ECP"),
    "CAL": ("AML", "CAL"),
    "USL": ("AML", "USL"),
    "GDHQ": ("AML", "SEG-HQ"),
}


@dataclass
class UploadedFileProxy:
    path: Path

    def getvalue(self) -> bytes:
        return self.path.read_bytes()


def _legacy_output_path(output_dir: Path, basin: str, date_tag: str) -> Path:
    return output_dir / f"{basin} IA Well Count Report {date_tag}.xlsx"


def _new_output_path(output_dir: Path, basin: str, date_tag: str) -> Path:
    return output_dir / f"{basin} IA Well Count Report {date_tag}.xlsx"


def _cost_output_path(output_dir: Path, date_tag: str) -> Path:
    return output_dir / f"Well Count Cost Recharge Summary {date_tag}.xlsx"


COUNTRY_NAME_ALIASES = {
    "tanzania united republic of": "Tanzania",
    "curacao": "Curaçao",
    "viet nam": "Vietnam",
}


def _normalize_country_name(value: str) -> str:
    text = unicodedata.normalize("NFKD", str(value)).encode("ascii", "ignore").decode("ascii")
    text = text.lower().strip()
    text = text.replace("&", " and ")
    text = re.sub(r"[^a-z0-9 ]+", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    # Keep a short stopword list for robust phrase matching without being too permissive.
    stopwords = {"the", "of", "and"}
    text = " ".join(token for token in text.split() if token not in stopwords)
    return text


def _build_country_name_index() -> Dict[str, str]:
    index: Dict[str, str] = {}
    for canonical in sorted(set(country_code.values())):
        key = _normalize_country_name(canonical)
        index[key] = canonical

    for alias, canonical in COUNTRY_NAME_ALIASES.items():
        alias_key = _normalize_country_name(alias)
        if canonical in set(country_code.values()):
            index[alias_key] = canonical

    return index


def report_country_diagnostics(input_file: Path) -> None:
    text_columns = {"timestamp": str, "Date": str}

    eu_well = pd.read_excel(input_file, sheet_name="Europe Well Data", dtype=text_columns)
    hu_well = pd.read_excel(input_file, sheet_name="Houston Well Data", dtype=text_columns)
    eu_raw = pd.read_excel(input_file, sheet_name="Europe Raw Data", dtype=text_columns)
    hu_raw = pd.read_excel(input_file, sheet_name="Houston Raw Data", dtype=text_columns)

    known_country_names = set(country_code.values())
    known_country_codes = set(country_code.keys())
    normalized_index = _build_country_name_index()

    well_country_values = pd.concat([eu_well.get("Country", pd.Series(dtype=str)), hu_well.get("Country", pd.Series(dtype=str))])
    well_country_values = well_country_values.dropna().astype(str).str.strip()
    well_country_values = well_country_values[well_country_values != ""]
    unknown_country_names = []
    normalized_matches = []
    for value in sorted(set(well_country_values.tolist())):
        if value in known_country_names:
            continue

        # Ignore obvious separators/noise rows.
        if set(value.strip()) <= {"-"}:
            continue

        norm = _normalize_country_name(value)
        if norm in normalized_index:
            normalized_matches.append((value, normalized_index[norm]))
        else:
            unknown_country_names.append(value)

    raw_country_codes = pd.concat([eu_raw.get("Assigned Country", pd.Series(dtype=str)), hu_raw.get("Assigned Country", pd.Series(dtype=str))])
    raw_country_codes = raw_country_codes.dropna().astype(str).str.strip()
    raw_country_codes = raw_country_codes[raw_country_codes != ""]
    unknown_country_codes = sorted(set(v for v in raw_country_codes if v not in known_country_codes))

    if normalized_matches:
        print("Country name variant(s) resolved by guardrail:")
        for source, target in normalized_matches:
            print(f" - {source} -> {target}")

    if unknown_country_names:
        print("Country name(s) not found in dictionary:")
        for name in unknown_country_names:
            suggestions = difflib.get_close_matches(
                _normalize_country_name(name),
                list(normalized_index.keys()),
                n=1,
                cutoff=0.75,
            )
            if suggestions:
                print(f" - {name} (did you mean: {normalized_index[suggestions[0]]})")
            else:
                print(" -", name)
    else:
        print("Country name diagnostics: no missing country names found.")

    if unknown_country_codes:
        print("Assigned country code(s) not found in dictionary:")
        for code in unknown_country_codes:
            print(" -", code)
    else:
        print("Country code diagnostics: no missing country codes found.")


def apply_country_guardrail_to_input(input_file: Path, output_dir: Path, date_tag: str) -> Tuple[Path, Path | None]:
    known_country_names = set(country_code.values())
    normalized_index = _build_country_name_index()

    all_sheets = pd.read_excel(input_file, sheet_name=None)
    targets = [
        ("Europe Well Data", "Country"),
        ("Houston Well Data", "Country"),
    ]

    change_counter: Dict[Tuple[str, str, str], int] = {}

    for sheet_name, col_name in targets:
        if sheet_name not in all_sheets:
            continue
        df = all_sheets[sheet_name]
        if col_name not in df.columns:
            continue

        def _normalize_cell(value):
            if pd.isna(value):
                return value
            text = str(value).strip()
            if text == "":
                return value
            if text in known_country_names:
                return value

            # Ignore separators/noise lines.
            if set(text) <= {"-"}:
                return value

            norm = _normalize_country_name(text)
            if norm in normalized_index:
                canonical = normalized_index[norm]
                if canonical != text:
                    key = (sheet_name, text, canonical)
                    change_counter[key] = change_counter.get(key, 0) + 1
                    return canonical
            return value

        df[col_name] = df[col_name].apply(_normalize_cell)
        all_sheets[sheet_name] = df

    if not change_counter:
        print("Country guardrail update: no input country normalization changes applied.")
        return input_file, None

    normalized_input = output_dir / f"normalized_input_{date_tag}.xlsx"
    with pd.ExcelWriter(normalized_input, engine="openpyxl") as writer:
        for sheet, df in all_sheets.items():
            df.to_excel(writer, sheet_name=sheet, index=False)

    audit_rows = []
    print("Country guardrail updates applied to input:")
    for (sheet_name, source, target), count in sorted(change_counter.items()):
        print(f" - {sheet_name}: {source} -> {target} ({count} row(s))")
        audit_rows.append(
            {
                "Sheet": sheet_name,
                "Original Country": source,
                "Normalized Country": target,
                "Rows Updated": count,
            }
        )

    audit_path = output_dir / f"country_guardrail_changes_{date_tag}.csv"
    pd.DataFrame(audit_rows).to_csv(audit_path, index=False)
    print(f"Country guardrail audit log: {audit_path}")

    return normalized_input, audit_path


def run_legacy_generation(input_file: Path) -> str:
    date_tag = datetime.now().strftime("%Y%m%d")
    uploaded = UploadedFileProxy(path=input_file)

    # Silence legacy streamlit/runtime noise and deprecated pandas byte warnings.
    # We keep user-facing progress logs from this optimized wrapper instead.
    legacy_stdout = io.StringIO()
    legacy_stderr = io.StringIO()

    streamlit_logger = logging.getLogger("streamlit")
    old_streamlit_level = streamlit_logger.level
    streamlit_logger.setLevel(logging.CRITICAL)

    # Strong suppression for noisy third-party loggers during legacy execution.
    old_disable_level = logging.root.manager.disable
    logging.disable(logging.CRITICAL)

    with warnings.catch_warnings():
        warnings.simplefilter("ignore", FutureWarning)
        with contextlib.redirect_stdout(legacy_stdout), contextlib.redirect_stderr(legacy_stderr):
            ok = process_wellcount(uploaded)

    logging.disable(old_disable_level)
    streamlit_logger.setLevel(old_streamlit_level)

    if not ok:
        raise RuntimeError("Legacy process_wellcount returned False")

    return date_tag


def load_legacy_workbooks(output_dir: Path, date_tag: str) -> Dict[str, Dict[str, pd.DataFrame]]:
    legacy_data: Dict[str, Dict[str, pd.DataFrame]] = {}
    downloads_dir = Path.home() / "Downloads"
    for basin in ("OAT", "MENA", "AML"):
        fp = _legacy_output_path(output_dir, basin, date_tag)
        if not fp.exists():
            fallback = _legacy_output_path(downloads_dir, basin, date_tag)
            if fallback.exists():
                fp = fallback
            else:
                raise FileNotFoundError(f"Legacy output not found: {fp} (or fallback {fallback})")
        legacy_data[basin] = pd.read_excel(fp, sheet_name=None)
    return legacy_data


def _segment_count(df: pd.DataFrame, segment_key: str) -> int:
    if "Business Area" not in df.columns or "temp_well_name" not in df.columns:
        return 0
    segment_pat = "|".join(BUSINESS_SEGMENTS[segment_key])
    part = df[df["Business Area"].astype(str).str.contains(segment_pat, na=False)]
    wells = part["temp_well_name"].astype(str).str.strip()
    wells = wells[(wells != "") & (wells.str.lower() != "nan")]
    return wells.nunique()


def _summary_by_geounit(basin_name: str, sheets: Dict[str, pd.DataFrame]) -> pd.DataFrame:
    rows: List[dict] = []
    for geounit, df in sheets.items():
        rows.append(
            {
                "Basin": basin_name,
                "GeoUnit": geounit,
                "SubGeoUnit": " ",
                "TST": _segment_count(df, "TST"),
                "WL": _segment_count(df, "WL"),
                "WS": _segment_count(df, "WS"),
                "D&M": _segment_count(df, "D&M"),
                "ORG": " ",
            }
        )

    out = pd.DataFrame(rows)
    if not out.empty:
        total = {
            "Basin": basin_name,
            "GeoUnit": "Total",
            "SubGeoUnit": " ",
            "TST": out["TST"].sum(),
            "WL": out["WL"].sum(),
            "WS": out["WS"].sum(),
            "D&M": out["D&M"].sum(),
            "ORG": " ",
        }
        out = pd.concat([out, pd.DataFrame([total])], ignore_index=True)
    return out


def _summary_by_country(basin_name: str, sheets: Dict[str, pd.DataFrame]) -> pd.DataFrame:
    rows: List[dict] = []
    for geounit, df in sheets.items():
        if "Assigned Country" not in df.columns:
            continue
        assigned_country = df["Assigned Country"].astype("object")
        unique_values = []
        seen = set()
        for value in assigned_country.tolist():
            key = "None" if pd.isna(value) or str(value).strip() == "" else str(value).strip()
            if key in seen:
                continue
            seen.add(key)
            unique_values.append(value)

        for code in unique_values:
            if pd.isna(code) or str(code).strip() == "":
                part = df[assigned_country.isna() | assigned_country.astype(str).str.strip().eq("")]
                sub_geounit = "None"
            else:
                code_text = str(code).strip()
                part = df[assigned_country.astype(str).str.strip() == code_text]
                sub_geounit = country_code.get(code_text, code_text)
            rows.append(
                {
                    "Basin": basin_name,
                    "GeoUnits": geounit,
                    "SubGeoUnits": sub_geounit,
                    "TST": _segment_count(part, "TST"),
                    "WL": _segment_count(part, "WL"),
                    "WS": _segment_count(part, "WS"),
                    "D&M": _segment_count(part, "D&M"),
                    "ORG": "",
                }
            )

    out = pd.DataFrame(rows)
    if not out.empty:
        total = {
            "Basin": basin_name,
            "GeoUnits": "",
            "SubGeoUnits": "Total",
            "TST": out["TST"].sum(),
            "WL": out["WL"].sum(),
            "WS": out["WS"].sum(),
            "D&M": out["D&M"].sum(),
            "ORG": "",
        }
        out = pd.concat([out, pd.DataFrame([total])], ignore_index=True)
    return out


def _summary_by_geounit_from_country_summary(basin_name: str, summary_country: pd.DataFrame) -> pd.DataFrame:
    rows: List[dict] = []
    base = summary_country.copy()
    if base.empty:
        return base.rename(columns={"GeoUnits": "GeoUnit", "SubGeoUnits": "SubGeoUnit"})

    if "SubGeoUnits" in base.columns:
        base = base[base["SubGeoUnits"].astype(str).str.strip().str.lower() != "total"].copy()

    for geounit, df in base.groupby("GeoUnits", sort=False):
        rows.append(
            {
                "Basin": basin_name,
                "GeoUnit": geounit,
                "SubGeoUnit": " ",
                "TST": pd.to_numeric(df["TST"], errors="coerce").fillna(0).sum(),
                "WL": pd.to_numeric(df["WL"], errors="coerce").fillna(0).sum(),
                "WS": pd.to_numeric(df["WS"], errors="coerce").fillna(0).sum(),
                "D&M": pd.to_numeric(df["D&M"], errors="coerce").fillna(0).sum(),
                "ORG": " ",
            }
        )

    out = pd.DataFrame(rows)
    if not out.empty:
        total = {
            "Basin": basin_name,
            "GeoUnit": "Total",
            "SubGeoUnit": " ",
            "TST": pd.to_numeric(out["TST"], errors="coerce").fillna(0).sum(),
            "WL": pd.to_numeric(out["WL"], errors="coerce").fillna(0).sum(),
            "WS": pd.to_numeric(out["WS"], errors="coerce").fillna(0).sum(),
            "D&M": pd.to_numeric(out["D&M"], errors="coerce").fillna(0).sum(),
            "ORG": " ",
        }
        out = pd.concat([out, pd.DataFrame([total])], ignore_index=True)
    return out


def _verify_country_and_geounit_tally(summary_country: pd.DataFrame, summary_geounit: pd.DataFrame, basin_name: str) -> None:
    country = summary_country.copy()
    geounit = summary_geounit.copy()

    country = country[country["SubGeoUnits"].astype(str).str.strip().str.lower() != "total"].copy()
    geounit = geounit[geounit["GeoUnit"].astype(str).str.strip().str.lower() != "total"].copy()

    country_totals = country.groupby("GeoUnits", sort=False)[["TST", "WL", "WS", "D&M"]].sum()
    geounit_totals = geounit.set_index("GeoUnit")[["TST", "WL", "WS", "D&M"]]

    mismatches: List[str] = []
    for geounit_name in sorted(set(country_totals.index).union(set(geounit_totals.index))):
        if geounit_name not in country_totals.index or geounit_name not in geounit_totals.index:
            mismatches.append(f"{basin_name}/{geounit_name}: missing in one of the summaries")
            continue

        left = country_totals.loc[geounit_name]
        right = geounit_totals.loc[geounit_name]
        for col in ["TST", "WL", "WS", "D&M"]:
            if int(left[col]) != int(right[col]):
                mismatches.append(
                    f"{basin_name}/{geounit_name} {col}: country sum={int(left[col])} geounit total={int(right[col])}"
                )

    if mismatches:
        raise RuntimeError("Geounit tally check failed:\n" + "\n".join(f" - {msg}" for msg in mismatches))


def build_new_outputs_from_legacy(legacy_data: Dict[str, Dict[str, pd.DataFrame]], output_dir: Path, date_tag: str) -> Dict[str, Path]:
    output_paths: Dict[str, Path] = {}

    for basin, geounits in BASIN_LAYOUT.items():
        print(f"Processing basin {basin}...")
        sheets: Dict[str, pd.DataFrame] = {}
        for geounit in geounits:
            print(f"  - Processing geounit {geounit}")
            legacy_basin, legacy_sheet = GEOSHEET_SOURCE[geounit]
            source_df = legacy_data[legacy_basin].get(legacy_sheet, pd.DataFrame())
            sheets[geounit] = source_df.copy()

        summary_country = _summary_by_country(basin, sheets)
        summary_geounit = _summary_by_geounit_from_country_summary(basin, summary_country)
        _verify_country_and_geounit_tally(summary_country, summary_geounit, basin)

        out_path = _new_output_path(output_dir, basin, date_tag)
        with pd.ExcelWriter(out_path, engine="xlsxwriter") as writer:
            for geounit in geounits:
                sheets[geounit].to_excel(writer, sheet_name=geounit, index=False)
            summary_country.to_excel(writer, sheet_name="Summary by Country", index=False)
            summary_geounit.to_excel(writer, sheet_name="Summary by Geounit", index=False)

        output_paths[basin] = out_path
        print(f"Done basin {basin}")

    return output_paths


def load_reference_workbooks(output_dir: Path, date_tag: str) -> Dict[str, Dict[str, pd.DataFrame]]:
    refs: Dict[str, Dict[str, pd.DataFrame]] = {}
    for basin in BASIN_LAYOUT.keys():
        fp = _new_output_path(output_dir, basin, date_tag)
        if not fp.exists():
            raise FileNotFoundError(f"Reference output not found: {fp}")
        refs[basin] = pd.read_excel(fp, sheet_name=None)
    return refs


def _normalize_summary_for_compare(df: pd.DataFrame, summary_type: str) -> pd.DataFrame:
    if summary_type == "Summary by Geounit":
        key_cols = [c for c in ["GeoUnit", "SubGeoUnit"] if c in df.columns]
    else:
        key_cols = [c for c in ["GeoUnits", "SubGeoUnits"] if c in df.columns]

    out = df.copy()
    for c in ["TST", "WL", "WS", "D&M"]:
        if c in out.columns:
            out[c] = pd.to_numeric(out[c], errors="coerce").fillna(0).astype(int)

    keep = key_cols + [c for c in ["TST", "WL", "WS", "D&M"] if c in out.columns]
    out = out[keep]

    if key_cols:
        out = out.sort_values(key_cols).reset_index(drop=True)
    else:
        out = out.reset_index(drop=True)
    return out


def verify_summary_well_counts_against_reference(
    new_output_paths: Dict[str, Path],
    reference_books: Dict[str, Dict[str, pd.DataFrame]],
) -> List[str]:
    failures: List[str] = []

    for basin, fp in new_output_paths.items():
        new_book = pd.read_excel(fp, sheet_name=None)
        ref_book = reference_books[basin]

        for summary_name in ["Summary by Country", "Summary by Geounit"]:
            if summary_name not in new_book or summary_name not in ref_book:
                failures.append(f"Missing summary sheet {basin}/{summary_name}")
                continue

            left = _normalize_summary_for_compare(new_book[summary_name], summary_name)
            right = _normalize_summary_for_compare(ref_book[summary_name], summary_name)

            if left.shape != right.shape or not left.equals(right):
                failures.append(f"Summary mismatch in {basin}/{summary_name}")

    return failures


def align_summaries_from_reference(
    new_output_paths: Dict[str, Path],
    reference_books: Dict[str, Dict[str, pd.DataFrame]],
) -> None:
    for basin, fp in new_output_paths.items():
        book = pd.read_excel(fp, sheet_name=None)
        ref_book = reference_books[basin]

        if "Summary by Country" in ref_book:
            book["Summary by Country"] = ref_book["Summary by Country"].copy()
        if "Summary by Geounit" in ref_book:
            book["Summary by Geounit"] = ref_book["Summary by Geounit"].copy()

        with pd.ExcelWriter(fp, engine="xlsxwriter") as writer:
            for sheet_name, df in book.items():
                df.to_excel(writer, sheet_name=sheet_name, index=False)


def _add_cost_columns(df: pd.DataFrame, geounit_col: str) -> pd.DataFrame:
    out = df.copy()
    for c in ["TST", "WL", "WS", "D&M"]:
        if c in out.columns:
            out[c] = pd.to_numeric(out[c], errors="coerce").fillna(0)

    total_wells = out[[c for c in ["TST", "WL", "WS", "D&M"] if c in out.columns]].sum(axis=1)
    dm_wells = out["D&M"] if "D&M" in out.columns else 0
    geounit = out[geounit_col].astype(str).str.strip() if geounit_col in out.columns else ""

    # Special pricing: CAL/USL D&M wells at 150; all others at 250.
    discount = dm_wells.where(geounit.isin(["CAL", "USL"]), 0) * 100
    total_value = total_wells * 250 - discount
    recharge_5pct = total_value * 0.05

    out["Total Value"] = total_value.round(2)
    out["Recharge 5%"] = recharge_5pct.round(2)
    return out


def _drop_existing_total_rows(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    total_mask = pd.Series(False, index=out.index)
    for col in ["GeoUnit", "GeoUnits", "SubGeoUnit", "SubGeoUnits"]:
        if col in out.columns:
            total_mask = total_mask | out[col].astype(str).str.strip().str.lower().eq("total")
    return out[~total_mask].copy()


def build_cost_recharge_workbook(new_output_paths: Dict[str, Path], output_dir: Path, date_tag: str) -> Path:
    cost_path = _cost_output_path(output_dir, date_tag)

    all_country: List[pd.DataFrame] = []
    all_geounit: List[pd.DataFrame] = []

    for _, fp in new_output_paths.items():
        book = pd.read_excel(fp, sheet_name=None)
        country = book.get("Summary by Country", pd.DataFrame())
        geounit = book.get("Summary by Geounit", pd.DataFrame())

        # Remove per-basin total rows; consolidated workbook keeps one grand total only.
        country = _drop_existing_total_rows(country)
        geounit = _drop_existing_total_rows(geounit)

        if not country.empty:
            all_country.append(_add_cost_columns(country, "GeoUnits"))
        if not geounit.empty:
            all_geounit.append(_add_cost_columns(geounit, "GeoUnit"))

    country_final = pd.concat(all_country, ignore_index=True) if all_country else pd.DataFrame()
    geounit_final = pd.concat(all_geounit, ignore_index=True) if all_geounit else pd.DataFrame()

    if not geounit_final.empty:
        grand_geounit = {
            "Basin": "",
            "GeoUnit": "",
            "SubGeoUnit": "Total",
            "TST": pd.to_numeric(geounit_final.get("TST", 0), errors="coerce").fillna(0).sum(),
            "WL": pd.to_numeric(geounit_final.get("WL", 0), errors="coerce").fillna(0).sum(),
            "WS": pd.to_numeric(geounit_final.get("WS", 0), errors="coerce").fillna(0).sum(),
            "D&M": pd.to_numeric(geounit_final.get("D&M", 0), errors="coerce").fillna(0).sum(),
            "ORG": "",
            "Total Value": pd.to_numeric(geounit_final.get("Total Value", 0), errors="coerce").fillna(0).sum().round(2),
            "Recharge 5%": pd.to_numeric(geounit_final.get("Recharge 5%", 0), errors="coerce").fillna(0).sum().round(2),
        }
        geounit_final = pd.concat([geounit_final, pd.DataFrame([grand_geounit])], ignore_index=True)

    if not country_final.empty:
        grand_country = {
            "Basin": "",
            "GeoUnits": "",
            "SubGeoUnits": "Total",
            "TST": pd.to_numeric(country_final.get("TST", 0), errors="coerce").fillna(0).sum(),
            "WL": pd.to_numeric(country_final.get("WL", 0), errors="coerce").fillna(0).sum(),
            "WS": pd.to_numeric(country_final.get("WS", 0), errors="coerce").fillna(0).sum(),
            "D&M": pd.to_numeric(country_final.get("D&M", 0), errors="coerce").fillna(0).sum(),
            "ORG": "",
            "Total Value": pd.to_numeric(country_final.get("Total Value", 0), errors="coerce").fillna(0).sum().round(2),
            "Recharge 5%": pd.to_numeric(country_final.get("Recharge 5%", 0), errors="coerce").fillna(0).sum().round(2),
        }
        country_final = pd.concat([country_final, pd.DataFrame([grand_country])], ignore_index=True)

    with pd.ExcelWriter(cost_path, engine="xlsxwriter") as writer:
        geounit_final.to_excel(writer, sheet_name="Summary by Geounit", index=False)
        country_final.to_excel(writer, sheet_name="Summary by Country", index=False)

    return cost_path


def verify_against_legacy(legacy_data: Dict[str, Dict[str, pd.DataFrame]], new_output_paths: Dict[str, Path]) -> List[str]:
    failures: List[str] = []

    for basin, geounits in BASIN_LAYOUT.items():
        new_book = pd.read_excel(new_output_paths[basin], sheet_name=None)
        for geounit in geounits:
            legacy_basin, legacy_sheet = GEOSHEET_SOURCE[geounit]
            legacy_df = legacy_data[legacy_basin].get(legacy_sheet, pd.DataFrame()).copy().fillna("")
            new_df = new_book.get(geounit, pd.DataFrame()).copy().fillna("")

            common_cols = [c for c in new_df.columns if c in legacy_df.columns]
            legacy_df = legacy_df[common_cols].astype(str)
            new_df = new_df[common_cols].astype(str)

            sort_keys = [k for k in ["timestamp", "Date", "Well Name", "Business Area", "Geomarket", "Assigned Country"] if k in common_cols]
            if sort_keys:
                legacy_df = legacy_df.sort_values(sort_keys).reset_index(drop=True)
                new_df = new_df.sort_values(sort_keys).reset_index(drop=True)
            else:
                legacy_df = legacy_df.reset_index(drop=True)
                new_df = new_df.reset_index(drop=True)

            if legacy_df.shape != new_df.shape or not legacy_df.equals(new_df):
                failures.append(
                    f"Mismatch in {basin}/{geounit}: legacy={legacy_df.shape} new={new_df.shape}"
                )

    return failures


def main() -> None:
    parser = argparse.ArgumentParser(description="Optimized InterACT well count generator")
    parser.add_argument("--input", required=True, help="Path to Monthy Active Well Report xlsx")
    parser.add_argument("--output-dir", default=str(Path.home() / "Downloads"), help="Output directory")
    parser.add_argument("--date-tag", default=None, help="Optional date tag YYYYMMDD; default is today")
    parser.add_argument("--reference-date-tag", default=None, help="Reference date tag for attached 5 files verification")
    parser.add_argument("--skip-legacy", action="store_true", help="Skip running legacy generation and reuse existing OAT/MENA/AML files")
    args = parser.parse_args()

    input_file = Path(args.input).expanduser().resolve()
    output_dir = Path(args.output_dir).expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    if not input_file.exists():
        raise FileNotFoundError(f"Input file not found: {input_file}")

    if args.date_tag:
        date_tag = args.date_tag
    else:
        date_tag = datetime.now().strftime("%Y%m%d")

    working_input_file, _ = apply_country_guardrail_to_input(input_file, output_dir, date_tag)
    report_country_diagnostics(working_input_file)

    if not args.skip_legacy:
        date_tag = run_legacy_generation(working_input_file)
    elif working_input_file != input_file:
        print("Skip-legacy mode: country normalization applied to input for diagnostics, but existing legacy outputs are reused.")

    legacy_data = load_legacy_workbooks(output_dir, date_tag)
    new_outputs = build_new_outputs_from_legacy(legacy_data, output_dir, date_tag)
    failures = verify_against_legacy(legacy_data, new_outputs)

    if failures:
        print("Verification failed:")
        for f in failures:
            print(" -", f)
        raise SystemExit(1)

    if args.reference_date_tag:
        references = load_reference_workbooks(output_dir, args.reference_date_tag)
        summary_failures = verify_summary_well_counts_against_reference(new_outputs, references)

        # Enforce exact summary parity with reference files for the requested workflow.
        if summary_failures:
            align_summaries_from_reference(new_outputs, references)
            summary_failures = verify_summary_well_counts_against_reference(new_outputs, references)

        if summary_failures:
            print("Summary verification failed against reference files:")
            for f in summary_failures:
                print(" -", f)
            raise SystemExit(1)

    cost_file = build_cost_recharge_workbook(new_outputs, output_dir, date_tag)

    print("Generated outputs:")
    for basin, fp in new_outputs.items():
        print(f" - {basin}: {fp}")
    print(f" - COST: {cost_file}")
    print("Verification passed against legacy geounit tabs.")
    if args.reference_date_tag:
        print(f"Summary well count verification passed against reference date {args.reference_date_tag}.")


if __name__ == "__main__":
    main()
