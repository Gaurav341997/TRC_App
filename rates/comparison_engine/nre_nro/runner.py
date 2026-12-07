from __future__ import annotations

import argparse
import traceback
from datetime import datetime
from pathlib import Path

from .builder import run_comparison_builder
from .scrapers import (
    run_au_nre_nro,
    run_axis_nre_nro,
    run_bandhan_nre_nro,
    run_dcb_nre_nro,
    run_hdfc_nre_nro,
    run_icici_nre_nro,
    run_idfc_nre_nro,
    run_indusind_nre_nro,
    run_kotak_nre_nro,
    run_rbl_nre_nro,
    run_sbi_nre_nro,
    run_yes_nre_nro,
)

ROOT = Path(__file__).resolve().parent.parent

SCRAPER_RUNNERS = [
    ('AU', 'au_nre_nro.py', run_au_nre_nro),
    ('Axis', 'axis_nre_nro.py', run_axis_nre_nro),
    ('Bandhan', 'bandhan_nre_nro.py', run_bandhan_nre_nro),
    ('DCB', 'dcb_nre_nro.py', run_dcb_nre_nro),
    ('HDFC', 'hdfc_nre_nro.py', run_hdfc_nre_nro),
    ('ICICI', 'icici_nre_nro.py', run_icici_nre_nro),
    ('IDFC', 'idfc_nre_nro.py', run_idfc_nre_nro),
    ('IndusInd', 'indusind_nre_nro.py', run_indusind_nre_nro),
    ('Kotak', 'kotak_nre_nro.py', run_kotak_nre_nro),
    ('RBL', 'rbl_nre_nro.py', run_rbl_nre_nro),
    ('SBI', 'sbi_nre_nro.py', run_sbi_nre_nro),
    ('YES', 'yes_nre_nro.py', run_yes_nre_nro),
]


def _run_one(label, filename, runner):
    print("\n" + "=" * 78)
    print(f"Running {label} using readable source from {filename}")
    print("=" * 78)
    started = datetime.now()
    try:
        result = runner()
        print(f"[SUCCESS] {label} completed in {datetime.now() - started}")
        return {"Bank": label, "Status": "SUCCESS", "Error": ""}, result
    except SystemExit as exc:
        code = exc.code if isinstance(exc.code, int) else 1
        if code == 0:
            print(f"[SUCCESS] {label} completed in {datetime.now() - started}")
            return {"Bank": label, "Status": "SUCCESS", "Error": ""}, None
        error = f"SystemExit({exc.code})"
        print(f"[FAILED] {label}: {error}")
        return {"Bank": label, "Status": "FAILED", "Error": error}, None
    except Exception as exc:
        error = f"{type(exc).__name__}: {exc}"
        print(f"[FAILED] {label}: {error}")
        traceback.print_exc()
        return {"Bank": label, "Status": "FAILED", "Error": error}, None


def main():
    parser = argparse.ArgumentParser(
        description="Run NRE/NRO bank scrapers and generate the comparison workbook."
    )
    parser.add_argument(
        "--only", default="",
        help="Comma-separated bank keywords, for example: hdfc,sbi,axis",
    )
    parser.add_argument(
        "--skip-scrape", action="store_true",
        help="Skip scrapers and build from existing output_nre/output_nro CSVs.",
    )
    parser.add_argument(
        "--skip-build", action="store_true",
        help="Run selected scrapers but do not generate the workbook.",
    )
    args = parser.parse_args()

    selected = {x.strip().lower() for x in args.only.split(',') if x.strip()}
    summaries = []

    if not args.skip_scrape:
        for label, filename, runner in SCRAPER_RUNNERS:
            searchable = f"{label} {filename}".lower()
            if selected and not any(keyword in searchable for keyword in selected):
                continue
            summary, _ = _run_one(label, filename, runner)
            summaries.append(summary)

    if args.skip_build:
        build_status, build_error = "SKIPPED", ""
    else:
        try:
            print("\n" + "=" * 78)
            print("Generating AU_NRE_NRO_Rate_Comparison.xlsx")
            print("=" * 78)
            run_comparison_builder()
            build_status, build_error = "SUCCESS", ""
        except Exception as exc:
            build_status = "FAILED"
            build_error = f"{type(exc).__name__}: {exc}"
            print(f"[FAILED] comparison builder: {build_error}")
            traceback.print_exc()

    print("\n" + "=" * 78)
    print("COMPLETE NRE/NRO WORKFLOW SUMMARY")
    print("=" * 78)
    if summaries:
        for item in summaries:
            suffix = f" | {item['Error']}" if item['Error'] else ""
            print(f"{item['Bank']:<20} {item['Status']}{suffix}")
    else:
        print("Bank scraping skipped.")
    suffix = f" | {build_error}" if build_error else ""
    print(f"Comparison Builder   {build_status}{suffix}")
    print(f"NRE output: {ROOT / 'output_nre'}")
    print(f"NRO output: {ROOT / 'output_nro'}")
    print(f"Workbook: {ROOT / 'AU_NRE_NRO_Rate_Comparison.xlsx'}")

    failures = [x for x in summaries if x['Status'] == 'FAILED']
    return 1 if failures or build_status == 'FAILED' else 0


if __name__ == '__main__':
    raise SystemExit(main())
