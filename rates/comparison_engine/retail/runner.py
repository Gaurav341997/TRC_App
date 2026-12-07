from __future__ import annotations

import argparse
import traceback
from datetime import datetime
from pathlib import Path

from .builder import run_builder_source
from .scrapers import (
    run_au_scraper_source,
    run_axis_scraper_source,
    run_bandhan_scraper_source,
    run_dcb_scraper_source,
    run_hdfc_scraper_source,
    run_icici_scraper_source,
    run_idfc_scraper_source,
    run_indusind_scraper_source,
    run_kotak_scraper_source,
    run_rbl_scraper_source,
    run_sbi_scraper_source,
    run_yes_scraper_source,
)

ROOT = Path(__file__).resolve().parent.parent

SCRAPER_RUNNERS = [
    ('Axis Bank', 'axis_scraper.py', run_axis_scraper_source),
    ('AU Small Finance Bank', 'au_scraper.py', run_au_scraper_source),
    ('Bandhan Bank', 'bandhan_scraper.py', run_bandhan_scraper_source),
    ('DCB Bank', 'dcb_scraper.py', run_dcb_scraper_source),
    ('HDFC Bank', 'hdfc_scraper.py', run_hdfc_scraper_source),
    ('ICICI Bank', 'icici_scraper.py', run_icici_scraper_source),
    ('IDFC FIRST Bank', 'idfc_scraper.py', run_idfc_scraper_source),
    ('IndusInd Bank', 'indusind_scraper.py', run_indusind_scraper_source),
    ('Kotak Mahindra Bank', 'kotak_scraper.py', run_kotak_scraper_source),
    ('RBL Bank', 'rbl_scraper.py', run_rbl_scraper_source),
    ('State Bank of India', 'sbi_scraper.py', run_sbi_scraper_source),
    ('YES Bank', 'yes_scraper.py', run_yes_scraper_source),
]


def _run_one(label: str, original_name: str, runner):
    print("\n" + "=" * 78)
    print(f"Running {label} using readable source from {original_name}")
    print("=" * 78)
    started = datetime.now()
    try:
        result = runner()
        elapsed = datetime.now() - started
        print(f"[SUCCESS] {label} completed in {elapsed}")
        return {"Bank": label, "Script": original_name, "Status": "SUCCESS", "Error": ""}, result
    except SystemExit as exc:
        code = exc.code if isinstance(exc.code, int) else 1
        if code == 0:
            elapsed = datetime.now() - started
            print(f"[SUCCESS] {label} completed in {elapsed}")
            return {"Bank": label, "Script": original_name, "Status": "SUCCESS", "Error": ""}, None
        error = f"SystemExit({exc.code})"
        print(f"[FAILED] {label}: {error}")
        return {"Bank": label, "Script": original_name, "Status": "FAILED", "Error": error}, None
    except Exception as exc:
        print(f"[FAILED] {label}: {type(exc).__name__}: {exc}")
        traceback.print_exc()
        return {
            "Bank": label,
            "Script": original_name,
            "Status": "FAILED",
            "Error": f"{type(exc).__name__}: {exc}",
        }, None


def _run_builder():
    print("\n" + "=" * 78)
    print("Generating final workbook using readable build_td.py source")
    print("=" * 78)
    return run_builder_source()


def main():
    parser = argparse.ArgumentParser(
        description="Run the readable single-file 11-bank retail FD workflow."
    )
    parser.add_argument(
        "--skip-scrape",
        action="store_true",
        help="Do not scrape banks; rebuild the workbook from existing output CSVs.",
    )
    parser.add_argument(
        "--only",
        default="",
        help="Comma-separated bank/script keywords to run, e.g. sbi,axis,au.",
    )
    parser.add_argument(
        "--skip-build",
        action="store_true",
        help="Run bank scrapers but do not generate the final workbook.",
    )
    args = parser.parse_args()

    selected = {item.strip().lower() for item in args.only.split(",") if item.strip()}
    summaries = []

    if not args.skip_scrape:
        for label, original_name, runner in SCRAPER_RUNNERS:
            searchable = f"{label} {original_name}".lower()
            if selected and not any(keyword in searchable for keyword in selected):
                continue
            summary, _ = _run_one(label, original_name, runner)
            summaries.append(summary)

    if not args.skip_build:
        try:
            _run_builder()
            build_status = "SUCCESS"
            build_error = ""
        except Exception as exc:
            build_status = "FAILED"
            build_error = f"{type(exc).__name__}: {exc}"
            print(f"[FAILED] comparison builder: {build_error}")
            traceback.print_exc()
    else:
        build_status = "SKIPPED"
        build_error = ""

    print("\n" + "=" * 78)
    print("READABLE SINGLE-FILE RETAIL WORKFLOW SUMMARY")
    print("=" * 78)
    if summaries:
        for item in summaries:
            suffix = f" | {item['Error']}" if item["Error"] else ""
            print(f"{item['Bank']:<28} {item['Status']}{suffix}")
    else:
        print("Bank scraping skipped.")
    print(f"Comparison Builder           {build_status}" + (f" | {build_error}" if build_error else ""))
    print(f"Output folder: {ROOT / 'output'}")
    print(f"Final workbook: {ROOT / 'AU_FD_Rate_Comparison.xlsx'}")

    failures = [item for item in summaries if item["Status"] == "FAILED"]
    return 1 if failures or build_status == "FAILED" else 0


if __name__ == "__main__":
    raise SystemExit(main())
