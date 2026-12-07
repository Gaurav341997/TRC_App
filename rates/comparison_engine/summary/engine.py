#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Summary comparison engine for Retail TD and Bulk TD peak rates.

Compares Latest (T) vs Previous (T-1 day, or latest available prior run when
T-1 does not exist) peak rates across:
  1. Retail TD (RTD Rates): Peak RTD Rates & Peak Sr Citizen Rates
  2. Bulk TD 3-10 Cr (BTD Rates - For Amt 3 Crs-10 Crs): Callable & Non-Callable
  3. Bulk TD Above 10 Cr (Above 10 crs): Callable & Non-Callable

Outputs both structured data for the Summary dashboard and the formatted
Excel workbook AU_Summary_Rate_Comparison.xlsx.
"""
from __future__ import annotations

import csv
import re
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    from .. import bulk as bulk_main
except ImportError:
    import bulk as bulk_main

BASE_DIR = Path(__file__).resolve().parent.parent
RETAIL_OUTPUT_DIR = BASE_DIR / "output"
BULK_OUTPUT_DIR = BASE_DIR / "output_bulk"
SUMMARY_WORKBOOK_PATH = BASE_DIR / "AU_Summary_Rate_Comparison.xlsx"

# Bank display names matching the Treasury Summary template
SUMMARY_DISPLAY_NAMES = {
    "AU": "AU",
    "SBI": "SBI",
    "BOB": "BOB",
    "UNION": "Union",
    "PNB": "PNB",
    "HDFC": "HDFC",
    "ICICI": "ICICI",
    "AXIS": "AXIS",
    "KOTAK": "KOTAK",
    "INDUSIND": "IndusInd",
    "BANDHAN": "Bandhan",
    "YES": "Yes Bank",
    "IDFC": "IDFC First",
    "RBL": "RBL",
    "DCB": "DCB",
}

RETAIL_SUMMARY_GROUPS = [
    ("Mid Private Banks", ["INDUSIND", "BANDHAN", "YES", "IDFC"], "E2EFDA"),
    ("Other Banks", ["RBL", "DCB"], "E2EFDA"),
    ("Big Pvt Banks", ["HDFC", "ICICI", "KOTAK", "AXIS"], "FFF2CC"),
    ("Public Sector Banks", ["SBI"], "FCE4D6"),
]

BULK_SUMMARY_GROUPS = [
    ("Mid Private Banks", ["INDUSIND", "BANDHAN", "YES", "IDFC"], "E2EFDA"),
    ("Other Banks", ["RBL", "DCB"], "E2EFDA"),
    ("Big Pvt Banks", ["HDFC", "ICICI", "AXIS", "KOTAK"], "FFF2CC"),
    ("Public Sector Banks", ["SBI", "BOB", "UNION", "PNB"], "FCE4D6"),
]

RETAIL_BANK_PREFIXES = {
    "AU": "au",
    "SBI": "sbi",
    "HDFC": "hdfc",
    "ICICI": "icici",
    "KOTAK": "kotak",
    "AXIS": "axis",
    "INDUSIND": "indusind",
    "BANDHAN": "bandhan",
    "YES": "yes",
    "IDFC": "idfc",
    "RBL": "rbl",
    "DCB": "dcb",
}

BULK_BANK_PREFIXES = {
    "AU": "au",
    "SBI": "sbi",
    "BOB": "bob",
    "UNION": "union",
    "PNB": "pnb",
    "HDFC": "hdfc",
    "ICICI": "icici",
    "AXIS": "axis",
    "KOTAK": "kotak",
    "INDUSIND": "indusind",
    "BANDHAN": "bandhan",
    "YES": "yes",
    "IDFC": "idfc",
    "RBL": "rbl",
    "DCB": "dcb",
}


def _clean(value) -> str:
    if value is None:
        return ""
    text = str(value).strip().replace("\u2013", "-").replace("\u2014", "-").replace("\u2212", "-")
    return re.sub(r"\s+", " ", text.replace("\u2264", "<=").replace("\u2265", ">="))


def _fmt_date(iso_str: str) -> str:
    text = _clean(iso_str)
    if not text:
        return "-"
    for fmt in ("%Y-%m-%d", "%d-%b-%y", "%d-%b-%Y", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(text, fmt).strftime("%d-%b-%y")
        except ValueError:
            continue
    return text


def _read_csv_dicts(path: Path) -> list[dict]:
    for encoding in ("utf-8-sig", "utf-8", "cp1252"):
        try:
            with path.open("r", encoding=encoding, newline="") as handle:
                return list(csv.DictReader(handle))
        except (UnicodeDecodeError, OSError, csv.Error):
            continue
    return []


def _scan_dated_files(folder: Path, kind_token: str) -> tuple[dict[str, dict[str, Path]], list[str]]:
    """Return ({prefix: {YYYY-MM-DD: Path}}, sorted_all_dates)."""
    by_bank: dict[str, dict[str, Path]] = {}
    all_dates: set[str] = set()
    if not folder.exists():
        return by_bank, []
    pattern = re.compile(rf"^([a-z]+)_{re.escape(kind_token)}_rates_(\d{{4}}-\d{{2}}-\d{{2}})\.csv$")
    for path in folder.glob("*.csv"):
        m = pattern.match(path.name)
        if not m:
            continue
        bank_prefix, date_str = m.group(1), m.group(2)
        by_bank.setdefault(bank_prefix, {})[date_str] = path
        all_dates.add(date_str)
    return by_bank, sorted(all_dates)


def _resolve_snapshot_dates(all_dates: list[str]) -> tuple[Optional[str], Optional[str], bool]:
    """Resolve (latest_date, previous_date, is_exact_t_minus_1)."""
    if not all_dates:
        return None, None, False
    latest_date = all_dates[-1]
    t_minus_1 = (date.fromisoformat(latest_date) - timedelta(days=1)).isoformat()
    if t_minus_1 in all_dates:
        return latest_date, t_minus_1, True
    prior_dates = [d for d in all_dates if d < latest_date]
    prev_date = prior_dates[-1] if prior_dates else None
    return latest_date, prev_date, False


def _pick_file_on_or_before(bank_files: dict[str, Path], target_date: Optional[str]) -> tuple[Optional[Path], Optional[str]]:
    if not bank_files or not target_date:
        return None, None
    if target_date in bank_files:
        return bank_files[target_date], target_date
    candidates = [d for d in sorted(bank_files) if d <= target_date]
    if not candidates:
        return None, None
    chosen = candidates[-1]
    return bank_files[chosen], chosen


def _split_tenure_bounds_text(tenure_text: str) -> tuple[str, str, bool]:
    text = _clean(tenure_text)
    text = re.sub(r"<\s*=", "<=", text)
    text = re.sub(r">\s*=", ">=", text)
    text = re.sub(r"\bupto\b", "up to", text, flags=re.IGNORECASE)
    for sep, excl in (
        (" and above but less than ", True),
        (" and above up to including ", False),
        (" to less than ", True),
        (" to below ", True),
        (" to under ", True),
        (" - less than ", True),
        (" - below ", True),
        (" and up to ", False),
        (" to <= ", False),
        (" to < ", True),
        (" up to ", False),
        (" to ", False),
        (" <= ", False),
        (" < ", True),
        (" - ", False),
    ):
        idx = text.lower().find(sep)
        if idx != -1:
            left = text[:idx].strip()
            right = text[idx + len(sep):].strip()
            if right.lower().startswith("less than "):
                excl = True
                right = right[len("less than "):].strip()
            elif right.startswith("<="):
                excl = False
                right = right[2:].strip()
            elif right.startswith("<"):
                excl = True
                right = right[1:].strip()
            return left, right, excl
    return text, text, False


def _merge_contiguous_spans(records: list[dict]) -> list[dict]:
    """Merge contiguous peak slabs (StartDay, EndDay, Tenure, Rate, EffectiveDate)."""
    if len(records) <= 1:
        return records
    ordered = sorted(records, key=lambda r: (r["StartDay"], r["EndDay"], r.get("Row", 0)))
    groups = [[ordered[0]]]
    for rec in ordered[1:]:
        prev_end = max(item["EndDay"] for item in groups[-1])
        if rec["StartDay"] <= prev_end + 1:
            groups[-1].append(rec)
        else:
            groups.append([rec])

    merged = []
    for group in groups:
        if len(group) == 1:
            merged.append(group[0])
            continue
        first_rec = group[0]
        last_rec = max(group, key=lambda r: (r["EndDay"], r.get("Row", 0)))
        start_lbl, _, _ = _split_tenure_bounds_text(first_rec["Tenure"])
        _, end_lbl, excl = _split_tenure_bounds_text(last_rec["Tenure"])
        end_prefix = "< " if excl else ""
        merged.append({
            "StartDay": min(r["StartDay"] for r in group),
            "EndDay": max(r["EndDay"] for r in group),
            "Rate": first_rec["Rate"],
            "Tenure": f"{start_lbl} to {end_prefix}{end_lbl}".strip(),
            "EffectiveDate": max((r.get("EffectiveDate", "") for r in group if r.get("EffectiveDate")), default=""),
            "Row": first_rec.get("Row", 0),
        })
    return merged


def _retail_unit_to_days(number: float, unit: str) -> Optional[int]:
    unit = _clean(unit).lower()
    if unit.startswith("day"):
        return int(round(number))
    if unit.startswith("month"):
        if abs(number - 12.0) < 0.001:
            return 365
        if abs(number - 24.0) < 0.001:
            return 730
        if abs(number - 36.0) < 0.001:
            return 1095
        if abs(number - 60.0) < 0.001:
            return 1825
        if abs(number - 120.0) < 0.001:
            return 3650
        return int(round(number * 30))
    if unit.startswith("year"):
        return int(round(number * 365))
    return None


def _retail_compound_days(fragment: str) -> Optional[int]:
    text = _clean(fragment).lower()
    if "tax saver" in text:
        return 1825
    parts = re.findall(r"(\d+(?:\.\d+)?)\s*(years?|months?|days?)", text)
    if not parts:
        return None
    has_year = any(u.startswith("year") for _, u in parts)
    has_month = any(u.startswith("month") for _, u in parts)
    has_day = any(u.startswith("day") for _, u in parts)
    if (has_year or has_month) and not has_day:
        tot_years = sum(float(n) for n, u in parts if u.startswith("year"))
        tot_months_only = sum(float(n) for n, u in parts if u.startswith("month"))
        tot_months = tot_years * 12.0 + tot_months_only
        if tot_years >= 2:
            return int(round(tot_years * 365 + tot_months_only * 30))
        if abs(tot_months - 12.0) < 0.001:
            return 365
        if abs(tot_months - 24.0) < 0.001:
            return 730
        if abs(tot_months - 36.0) < 0.001:
            return 1095
        if abs(tot_months - 60.0) < 0.001:
            return 1825
        if abs(tot_months - 120.0) < 0.001:
            return 3650
        return int(round(tot_months * 30))
    return sum((_retail_unit_to_days(float(n), u) or 0) for n, u in parts)


def _retail_tenure_bounds(tenure: str) -> tuple[Optional[int], Optional[int]]:
    text = _clean(tenure).lower()
    if "tax saver" in text:
        return 1825, 1825
    text = re.sub(r"<\s*=", "<=", text)
    text = re.sub(r">\s*=", ">=", text)
    text = re.sub(r"=\s*<", "<=", text)
    text = re.sub(r"=\s*>", ">=", text)
    for old, new in {
        "upto": "up to",
        "less then": "less than",
        "=<": "<=",
        "=>": ">=",
        "up to and including": "up to including",
        "up to and inclusive of": "up to including",
        "and inclusive of": "and including",
    }.items():
        text = text.replace(old, new)
    text = re.sub(r"\(\s*\d+(?:\.\d+)?\s*(?:days?|months?|years?)\s*\)", " ", text)
    text = re.sub(r"\b(365|366)\s*days?\s*12\s*months?\b", r"\1 days", text)
    text = re.sub(r"\b12\s*months?\s*(365|366)\s*days?\b", r"\1 days", text)
    text = re.sub(r"\s+", " ", text.replace("(", " ").replace(")", " ")).strip()

    exact = re.fullmatch(r"(?:exactly\s+)?(\d+(?:\.\d+)?)\s*(days?|months?|years?)", text)
    if exact:
        point = _retail_unit_to_days(float(exact.group(1)), exact.group(2))
        return point, point
    if not any(tok in text for tok in (" to ", " - ", "<", ">", "less than", "more than", "up to", "below", "under", "above", "through", "till")):
        compound_exact = re.fullmatch(r"(?:exactly\s+)?(?:\d+(?:\.\d+)?\s*(?:days?|months?|years?)\s*)+", text)
        if compound_exact:
            point = _retail_compound_days(text)
            if point is not None:
                return point, point
    compact = re.fullmatch(r"(\d+(?:\.\d+)?)\s*-\s*(\d+(?:\.\d+)?)\s*(days?|months?|years?)", text)
    if compact:
        return (
            _retail_unit_to_days(float(compact.group(1)), compact.group(3)),
            _retail_unit_to_days(float(compact.group(2)), compact.group(3)),
        )
    operator = re.fullmatch(r"(.+?)\s*(<=|<|>=|>)\s*(.+)", text)
    if operator:
        start, end = _retail_compound_days(operator.group(1)), _retail_compound_days(operator.group(3))
        if start is None or end is None:
            return None, None
        if operator.group(2) == "<":
            end -= 1
        elif operator.group(2) == ">":
            start += 1
        return (start, end) if end >= start else (None, None)

    separators = [
        (" and above up to including ", True),
        (" and above but less than ", False),
        (" - less than ", False),
        (" - below ", False),
        (" to less than ", False),
        (" to below ", False),
        (" to under ", False),
        (" and up to ", True),
        (" years up to ", True),
        (" year up to ", True),
        (" up to including ", True),
        (" up to ", True),
        (" through ", True),
        (" till ", True),
        (" to ", True),
        (" - ", True),
    ]
    left = right = None
    inclusive = True
    for sep, flag in separators:
        if sep in text:
            left, right = text.split(sep, 1)
            inclusive = flag
            break
    if left is None:
        m = re.fullmatch(r"less\s+than\s+(.+)", text)
        if m:
            end = _retail_compound_days(m.group(1))
            return (0, end - 1) if end is not None else (None, None)
        m = re.fullmatch(r"more\s+than\s+(.+)", text)
        if m:
            start = _retail_compound_days(m.group(1))
            return (start + 1, 999999) if start is not None else (None, None)
        return None, None

    start, end = _retail_compound_days(left), _retail_compound_days(right)
    if start is None or end is None:
        return None, None
    if text.startswith("more than ") or text.startswith("above "):
        start += 1
    if not inclusive:
        end -= 1
    return (start, end) if end >= start else (None, None)


def _extract_retail_peak(path: Optional[Path], rate_col: str) -> dict:
    if not path or not path.exists():
        return {"rate": None, "tenure": "-", "effective_date": "-"}
    rows = _read_csv_dicts(path)
    records = []
    for idx, row in enumerate(rows, start=1):
        raw_rate = _clean(row.get(rate_col, "")).replace("%", "")
        try:
            rate = float(raw_rate)
        except ValueError:
            continue
        if not (0 <= rate <= 20):
            continue
        tenure = _clean(row.get("Tenure") or row.get("Tenor") or "")
        start, end = _retail_tenure_bounds(tenure)
        if start is None or end is None or end < start:
            continue
        eff_field = (
            _clean(row.get("SeniorEffectiveDate"))
            if "senior" in rate_col.lower() and _clean(row.get("SeniorEffectiveDate"))
            else _clean(row.get("RegularEffectiveDate")) or _clean(row.get("EffectiveDate")) or _clean(row.get("ObservationDate"))
        )
        records.append({
            "StartDay": start,
            "EndDay": end,
            "Rate": rate,
            "Tenure": tenure,
            "EffectiveDate": eff_field,
            "Row": idx,
        })
    if not records:
        return {"rate": None, "tenure": "-", "effective_date": "-"}

    peak_rate = max(r["Rate"] for r in records)
    peak_rows = [r for r in records if abs(r["Rate"] - peak_rate) < 1e-6]
    merged = _merge_contiguous_spans(peak_rows)
    seen = set()
    tenures = []
    for item in merged:
        lbl = _clean(item["Tenure"])
        key = re.sub(r"[^a-z0-9]+", "", lbl.lower())
        if lbl and key not in seen:
            seen.add(key)
            tenures.append(lbl)
    eff_dates = [r["EffectiveDate"] for r in peak_rows if r["EffectiveDate"]] or [r["EffectiveDate"] for r in records if r["EffectiveDate"]]
    eff_display = _fmt_date(max(eff_dates)) if eff_dates else "-"
    return {
        "rate": round(peak_rate, 4),
        "tenure": ", ".join(tenures) if tenures else "-",
        "effective_date": eff_display,
    }


def _extract_bulk_peak(path: Optional[Path], band: str, withdrawal: str) -> dict:
    if not path or not path.exists():
        return {"rate": None, "tenure": "-", "effective_date": "-"}
    rows = bulk_main.read_csv(path)
    band_rows = bulk_main.select_amount_band_rows(rows, band)
    w_rows = [r for r in band_rows if r.WithdrawalType == withdrawal]
    if not w_rows:
        return {"rate": None, "tenure": "-", "effective_date": "-"}

    peak_rate = max(r.Rate for r in w_rows)
    peak_rows = [
        {
            "StartDay": r.StartDay,
            "EndDay": r.EndDay,
            "Rate": r.Rate,
            "Tenure": _clean(r.Tenure),
            "EffectiveDate": _clean(r.EffectiveDate),
            "Row": idx,
        }
        for idx, r in enumerate(w_rows, start=1)
        if abs(r.Rate - peak_rate) < 1e-6
    ]
    merged = _merge_contiguous_spans(peak_rows)
    seen = set()
    tenures = []
    for item in merged:
        lbl = _clean(item["Tenure"])
        key = re.sub(r"[^a-z0-9]+", "", lbl.lower())
        if lbl and key not in seen:
            seen.add(key)
            tenures.append(lbl)
    eff_dates = [r["EffectiveDate"] for r in peak_rows if r["EffectiveDate"]] or [_clean(r.EffectiveDate) for r in w_rows if _clean(r.EffectiveDate)]
    eff_display = _fmt_date(max(eff_dates)) if eff_dates else "-"
    return {
        "rate": round(peak_rate, 4),
        "tenure": ", ".join(tenures) if tenures else "-",
        "effective_date": eff_display,
    }


def _build_comparison_row(
    bank_code: str,
    group_label: str,
    group_color: str,
    prev_info: dict,
    latest_info: dict,
    is_au: bool = False,
) -> dict:
    prev_rate = prev_info.get("rate")
    latest_rate = latest_info.get("rate")
    if prev_rate is not None and latest_rate is not None:
        change = round(latest_rate - prev_rate, 4)
        changed = abs(change) > 1e-6
    else:
        change = None
        changed = False
    return {
        "bank_code": bank_code,
        "bank_name": SUMMARY_DISPLAY_NAMES.get(bank_code, bank_code),
        "group_label": group_label,
        "group_color": group_color,
        "is_au": is_au,
        "previous": prev_rate,
        "previous_display": f"{prev_rate:.2f}%" if prev_rate is not None else "-",
        "latest": latest_rate,
        "latest_display": f"{latest_rate:.2f}%" if latest_rate is not None else "-",
        "change": change,
        "change_display": f"{change:.2f}%" if change is not None else "-",
        "changed": changed,
        "tenure": latest_info.get("tenure") or "-",
        "effective_date": latest_info.get("effective_date") or "-",
    }


def _build_section_rows(
    groups_spec: list[tuple[str, list[str], str]],
    prefixes: dict[str, str],
    bank_files: dict[str, dict[str, Path]],
    latest_date: Optional[str],
    prev_date: Optional[str],
    extractor,
    audit_records: list[dict],
    section_label: str,
) -> list[dict]:
    rows = []

    def add_bank(bank_code: str, group_label: str, group_color: str, is_au: bool = False):
        prefix = prefixes[bank_code]
        files_map = bank_files.get(prefix, {})
        latest_path, latest_used = _pick_file_on_or_before(files_map, latest_date)
        prev_path, prev_used = _pick_file_on_or_before(files_map, prev_date)
        latest_info = extractor(latest_path)
        prev_info = extractor(prev_path)
        rows.append(_build_comparison_row(bank_code, group_label, group_color, prev_info, latest_info, is_au=is_au))
        audit_records.append({
            "section": section_label,
            "bank": SUMMARY_DISPLAY_NAMES.get(bank_code, bank_code),
            "previous_date": prev_used or "-",
            "previous_file": prev_path.name if prev_path else "-",
            "latest_date": latest_used or "-",
            "latest_file": latest_path.name if latest_path else "-",
        })

    add_bank("AU", "", "5B1858", is_au=True)
    for group_label, banks, group_color in groups_spec:
        for bank_code in banks:
            add_bank(bank_code, group_label, group_color, is_au=False)
    return rows


def build_summary_data() -> dict:
    """Compute Retail & Bulk Summary tables comparing Latest (T) vs T-1 day."""
    retail_files, retail_dates = _scan_dated_files(RETAIL_OUTPUT_DIR, "fd")
    bulk_files, bulk_dates = _scan_dated_files(BULK_OUTPUT_DIR, "bulk")

    r_latest, r_prev, r_exact_t1 = _resolve_snapshot_dates(retail_dates)
    b_latest, b_prev, b_exact_t1 = _resolve_snapshot_dates(bulk_dates)

    audit_records: list[dict] = []

    rtd_regular = _build_section_rows(
        RETAIL_SUMMARY_GROUPS,
        RETAIL_BANK_PREFIXES,
        retail_files,
        r_latest,
        r_prev,
        lambda p: _extract_retail_peak(p, "RegularRate"),
        audit_records,
        "Retail - Peak RTD Rates",
    )
    rtd_senior = _build_section_rows(
        RETAIL_SUMMARY_GROUPS,
        RETAIL_BANK_PREFIXES,
        retail_files,
        r_latest,
        r_prev,
        lambda p: _extract_retail_peak(p, "SeniorCitizenRate"),
        audit_records,
        "Retail - Peak Sr Citizen Rates",
    )

    btd_3_10_c = _build_section_rows(
        BULK_SUMMARY_GROUPS,
        BULK_BANK_PREFIXES,
        bulk_files,
        b_latest,
        b_prev,
        lambda p: _extract_bulk_peak(p, "3_to_10", bulk_main.CALLABLE),
        audit_records,
        "Bulk 3-10 Cr - Callable",
    )
    btd_3_10_nc = _build_section_rows(
        BULK_SUMMARY_GROUPS,
        BULK_BANK_PREFIXES,
        bulk_files,
        b_latest,
        b_prev,
        lambda p: _extract_bulk_peak(p, "3_to_10", bulk_main.NON_CALLABLE),
        audit_records,
        "Bulk 3-10 Cr - Non-Callable",
    )

    btd_10_plus_c = _build_section_rows(
        BULK_SUMMARY_GROUPS,
        BULK_BANK_PREFIXES,
        bulk_files,
        b_latest,
        b_prev,
        lambda p: _extract_bulk_peak(p, "10_plus", bulk_main.CALLABLE),
        audit_records,
        "Bulk Above 10 Cr - Callable",
    )
    btd_10_plus_nc = _build_section_rows(
        BULK_SUMMARY_GROUPS,
        BULK_BANK_PREFIXES,
        bulk_files,
        b_latest,
        b_prev,
        lambda p: _extract_bulk_peak(p, "10_plus", bulk_main.NON_CALLABLE),
        audit_records,
        "Bulk Above 10 Cr - Non-Callable",
    )

    return {
        "retail": {
            "latest_date": r_latest,
            "previous_date": r_prev,
            "latest_display": _fmt_date(r_latest or ""),
            "previous_display": _fmt_date(r_prev or ""),
            "is_exact_t_minus_1": r_exact_t1,
            "left_title": "Peak RTD Rates",
            "right_title": "Peak Sr Citizen Rates",
            "banner_title": "RTD Rates",
            "tenure_col": "Tenor",
            "date_col": "Date",
            "left_rows": rtd_regular,
            "right_rows": rtd_senior,
            "groups": RETAIL_SUMMARY_GROUPS,
        },
        "bulk_3_10": {
            "latest_date": b_latest,
            "previous_date": b_prev,
            "latest_display": _fmt_date(b_latest or ""),
            "previous_display": _fmt_date(b_prev or ""),
            "is_exact_t_minus_1": b_exact_t1,
            "left_title": "Peak Btd Callable Rates",
            "right_title": "Peak Btd Non-Callable Rates",
            "banner_title": "BTD Rates",
            "sub_banner_title": "For Amt 3 Crs-10 Crs",
            "tenure_col": "Tenure",
            "date_col": "Effective Date",
            "left_rows": btd_3_10_c,
            "right_rows": btd_3_10_nc,
            "groups": BULK_SUMMARY_GROUPS,
        },
        "bulk_10_plus": {
            "latest_date": b_latest,
            "previous_date": b_prev,
            "latest_display": _fmt_date(b_latest or ""),
            "previous_display": _fmt_date(b_prev or ""),
            "is_exact_t_minus_1": b_exact_t1,
            "left_title": "Peak Btd Callable Rates",
            "right_title": "Peak Btd Non-Callable Rates",
            "banner_title": "Above 10 crs",
            "tenure_col": "Tenure",
            "date_col": "Effective Date",
            "left_rows": btd_10_plus_c,
            "right_rows": btd_10_plus_nc,
            "groups": BULK_SUMMARY_GROUPS,
        },
        "audit": audit_records,
    }


def _write_summary_side_by_side_sheet(ws, section: dict):
    """Render one Retail or Bulk Summary sheet matching the Treasury snapshot template."""
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85

    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)

    purple_fill = PatternFill("solid", fgColor="5B1858")
    banner_fill = PatternFill("solid", fgColor="FCE4D6")
    yellow_fill = PatternFill("solid", fgColor="FFFF00")
    white_fill = PatternFill("solid", fgColor="FFFFFF")

    # Banner rows
    row_cursor = 1
    if section.get("sub_banner_title"):
        ws.merge_cells(start_row=row_cursor, start_column=1, end_row=row_cursor, end_column=15)
        c = ws.cell(row_cursor, 1, section["banner_title"])
        c.fill = banner_fill
        c.font = Font(bold=True, size=11)
        c.alignment = center
        for col in range(1, 16):
            ws.cell(row_cursor, col).border = border
        row_cursor += 1

        ws.merge_cells(start_row=row_cursor, start_column=1, end_row=row_cursor, end_column=15)
        c2 = ws.cell(row_cursor, 1, section["sub_banner_title"])
        c2.fill = white_fill
        c2.font = Font(bold=True, size=11)
        c2.alignment = center
        for col in range(1, 16):
            ws.cell(row_cursor, col).border = border
        row_cursor += 1
    else:
        banner_bg = banner_fill if section["banner_title"] == "RTD Rates" else white_fill
        ws.merge_cells(start_row=row_cursor, start_column=1, end_row=row_cursor, end_column=15)
        c = ws.cell(row_cursor, 1, section["banner_title"])
        c.fill = banner_bg
        c.font = Font(bold=True, size=11)
        c.alignment = center
        for col in range(1, 16):
            ws.cell(row_cursor, col).border = border
        row_cursor += 1

    # Left & Right panel headings (cols 2..7 and cols 10..15)
    ws.merge_cells(start_row=row_cursor, start_column=2, end_row=row_cursor, end_column=7)
    lh = ws.cell(row_cursor, 2, section["left_title"])
    lh.font = Font(bold=True, size=10)
    lh.alignment = center
    for col in range(2, 8):
        ws.cell(row_cursor, col).border = border

    ws.merge_cells(start_row=row_cursor, start_column=10, end_row=row_cursor, end_column=15)
    rh = ws.cell(row_cursor, 10, section["right_title"])
    rh.font = Font(bold=True, size=10)
    rh.alignment = center
    for col in range(10, 16):
        ws.cell(row_cursor, col).border = border
    row_cursor += 1

    # Column headers
    headers = ["", "Name of bank", "Previous", "Latest", "Change", section["tenure_col"], section["date_col"]]
    for offset, title in enumerate(headers):
        for base_col in (1, 9):
            cell = ws.cell(row_cursor, base_col + offset, title)
            cell.font = Font(bold=True, size=10)
            cell.alignment = center
            cell.border = border
    row_cursor += 1

    def write_panel(rows_list: list[dict], base_col: int, start_row: int):
        # Row 0 is AU
        r_idx = start_row
        au_row = rows_list[0]
        au_vals = [
            "",
            au_row["bank_name"],
            au_row["previous"] / 100 if au_row["previous"] is not None else "-",
            au_row["latest"] / 100 if au_row["latest"] is not None else "-",
            au_row["change"] / 100 if au_row["change"] is not None else "-",
            au_row["tenure"],
            au_row["effective_date"],
        ]
        for offset, val in enumerate(au_vals):
            cell = ws.cell(r_idx, base_col + offset, val)
            if offset >= 1:
                cell.fill = purple_fill
                cell.font = Font(bold=True, color="FFFFFF", size=10)
            else:
                cell.fill = white_fill
            cell.alignment = center
            cell.border = border
            if offset in (2, 3, 4) and isinstance(val, float):
                cell.number_format = "0.00%"
        r_idx += 2  # blank spacer row after AU matching template

        # Group blocks
        data_rows = rows_list[1:]
        idx = 0
        for group_label, banks, group_color in section["groups"]:
            count = len(banks)
            group_slice = data_rows[idx: idx + count]
            idx += count
            if not group_slice:
                continue
            group_start = r_idx
            group_end = r_idx + len(group_slice) - 1
            if group_end > group_start:
                ws.merge_cells(start_row=group_start, start_column=base_col, end_row=group_end, end_column=base_col)
            grp_cell = ws.cell(group_start, base_col, group_label)
            grp_cell.font = Font(size=10)
            grp_cell.alignment = center
            for rr in range(group_start, group_end + 1):
                ws.cell(rr, base_col).border = border

            group_fill = PatternFill("solid", fgColor=group_color)
            for item in group_slice:
                row_fill = yellow_fill if item["changed"] else group_fill
                vals = [
                    item["bank_name"],
                    item["previous"] / 100 if item["previous"] is not None else "-",
                    item["latest"] / 100 if item["latest"] is not None else "-",
                    item["change"] / 100 if item["change"] is not None else "-",
                    item["tenure"],
                    item["effective_date"],
                ]
                for offset, val in enumerate(vals, start=1):
                    cell = ws.cell(r_idx, base_col + offset, val)
                    cell.fill = row_fill
                    cell.font = Font(size=10, bold=item["changed"])
                    cell.alignment = left_align if offset == 5 and len(str(val)) > 26 else center
                    cell.border = border
                    if offset in (2, 3, 4) and isinstance(val, float):
                        cell.number_format = "0.00%"
                r_idx += 1
            r_idx += 1  # blank spacer row between bank groups matching template

    write_panel(section["left_rows"], 1, row_cursor)
    write_panel(section["right_rows"], 9, row_cursor)

    # Column widths
    widths = {
        1: 20, 2: 14, 3: 10, 4: 10, 5: 10, 6: 28, 7: 14,
        8: 4,
        9: 20, 10: 14, 11: 10, 12: 10, 13: 10, 14: 28, 15: 14,
    }
    for col_idx, width in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width


def build_summary_workbook(data: Optional[dict] = None) -> Path:
    """Build and save AU_Summary_Rate_Comparison.xlsx."""
    summary_data = data or build_summary_data()
    wb = Workbook()
    wb.remove(wb.active)

    ws_rtd = wb.create_sheet("RTD Summary")
    _write_summary_side_by_side_sheet(ws_rtd, summary_data["retail"])

    ws_btd_3_10 = wb.create_sheet("BTD 3-10 Cr Summary")
    _write_summary_side_by_side_sheet(ws_btd_3_10, summary_data["bulk_3_10"])

    ws_btd_10_plus = wb.create_sheet("BTD Above 10 Cr Summary")
    _write_summary_side_by_side_sheet(ws_btd_10_plus, summary_data["bulk_10_plus"])

    ws_audit = wb.create_sheet("Snapshot Dates")
    ws_audit.append(["Section", "Bank", "Previous Date (T-1)", "Previous CSV", "Latest Date (T)", "Latest CSV"])
    purple = PatternFill("solid", fgColor="5B1858")
    for cell in ws_audit[1]:
        cell.fill = purple
        cell.font = Font(bold=True, color="FFFFFF")
    for rec in summary_data["audit"]:
        ws_audit.append([
            rec["section"],
            rec["bank"],
            rec["previous_date"],
            rec["previous_file"],
            rec["latest_date"],
            rec["latest_file"],
        ])
    for col_idx, width in enumerate((28, 16, 20, 36, 18, 36), start=1):
        ws_audit.column_dimensions[get_column_letter(col_idx)].width = width

    try:
        wb.save(SUMMARY_WORKBOOK_PATH)
        return SUMMARY_WORKBOOK_PATH
    except PermissionError:
        alt = SUMMARY_WORKBOOK_PATH.with_name(f"{SUMMARY_WORKBOOK_PATH.stem}_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
        wb.save(alt)
        return alt


def main() -> int:
    import argparse
    parser = argparse.ArgumentParser(description="Build Retail & Bulk Summary comparison workbook.")
    parser.add_argument("--skip-scrape", action="store_true", help="Accepted for CLI compatibility.")
    parser.parse_known_args()
    data = build_summary_data()
    out = build_summary_workbook(data)
    print(f"Summary workbook created: {out}")
    print(
        f"Retail dates: Latest={data['retail']['latest_date']} | "
        f"Previous={data['retail']['previous_date']} (exact T-1={data['retail']['is_exact_t_minus_1']})"
    )
    print(
        f"Bulk dates:   Latest={data['bulk_3_10']['latest_date']} | "
        f"Previous={data['bulk_3_10']['previous_date']} (exact T-1={data['bulk_3_10']['is_exact_t_minus_1']})"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
