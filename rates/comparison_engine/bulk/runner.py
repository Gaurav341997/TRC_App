from __future__ import annotations

import argparse
import os
import time
import traceback

from .builder import bucket_max, build_workbook, coverage_report
from .engine import (
    AMOUNT_MODE,
    AU_TENURES,
    BANK_ORDER,
    CALLABLE,
    DISPLAY_NAMES,
    LOG,
    NON_CALLABLE,
    OUTPUT_DIR,
    PARSERS,
    RESULT_FILE,
    WITHDRAWAL_TYPES,
    RateRow,
    read_latest_csv,
    read_today_csv,
    scrape_bank,
    select_amount_rows,
)

def main() -> int:
    ap = argparse.ArgumentParser(description="Scrape bulk TD rates and compare max overlapping rates against AU tenures")
    ap.add_argument("--only", default="", help="Comma-separated banks to scrape, e.g. AU,HDFC,BOI")
    ap.add_argument("--skip-scrape", action="store_true", help="Build the workbook from the latest CSVs")
    ap.add_argument("--skip-build", action="store_true", help="Scrape only")
    ap.add_argument("--amount-mode", choices=["max", "slab"], default=AMOUNT_MODE,
                    help="max = best rate across all slabs above 3 cr (default); slab = only the slab holding 3 cr")
    args = ap.parse_args()
    env_only = os.getenv("BULK_ONLY_BANK", "").strip().upper()
    cli_only = [b.strip().upper() for b in args.only.split(",") if b.strip()]
    selected = cli_only or ([env_only] if env_only else BANK_ORDER)
    if "BOI" in selected and not cli_only:
        selected = [b for b in selected if b != "BOI"]
        LOG.info("Skipping BOI as requested (security issue)")
    unknown = [b for b in selected if b not in PARSERS]
    if unknown:
        ap.error(f"Unknown bank(s): {', '.join(unknown)}. Choose from {', '.join(BANK_ORDER)}")

    data: dict[str, list[RateRow]] = {}
    status: dict[str, dict] = {}
    failures = []
    bank_times: dict[str, float] = {}
    bank_reasons: dict[str, str] = {}
    bank_sources: dict[str, str] = {}
    start_total = time.time()

    if not args.skip_scrape:
        for bank in selected:
            t0 = time.time()
            try:
                rows, bank_mode = scrape_bank(bank)
                elapsed = time.time() - t0
                bank_times[bank] = elapsed
                if bank_mode == "SKIPPED":
                    status[bank] = {"status": "SKIPPED"}
                    continue
                data[bank] = rows
                status[bank] = {"status": "SUCCESS"}
                bank_sources[bank] = bank_mode
                bank_reasons[bank] = ""
            except Exception as exc:
                elapsed = time.time() - t0
                bank_times[bank] = elapsed
                failures.append((bank, str(exc)))
                status[bank] = {"status": "FAILED", "note": str(exc)[:300]}
                bank_reasons[bank] = str(exc)[:120]
                bank_sources[bank] = "none"
                LOG.error("%s failed: %s", bank, exc)
                LOG.debug(traceback.format_exc())
    # Any banks not in data (e.g. when using --only or if a bank failed) fall back to today's or latest CSV
    for bank in BANK_ORDER:
        if bank == "BOI":
            continue
        if bank not in data:
            path, rows = read_today_csv(bank)
            if not rows:
                path, rows = read_latest_csv(bank)
            if rows:
                data[bank] = rows
                if bank not in status:
                    status[bank] = {"status": "SUCCESS"}
                    bank_sources[bank] = f"csv_{path.name}" if path else "csv"
            else:
                if bank not in status:
                    status[bank] = {"status": "MISSING"}
                    bank_sources[bank] = "none"

    workbook = RESULT_FILE
    if not args.skip_build:
        try:
            workbook = build_workbook(data, status, args.amount_mode)
        except Exception as exc:
            failures.append(("BUILDER", str(exc)))
            LOG.error("Builder failed: %s", exc)
            traceback.print_exc()

    total_time = time.time() - start_total
    overall_status = "SUCCESS" if not failures else ("PARTIAL_FAILED" if data else "FAILED")

    print(f"\nBULK TD SUMMARY (amount mode: {args.amount_mode})")
    selected_rows = {bank: select_amount_rows(rows, args.amount_mode) for bank, rows in data.items()}
    for bank in BANK_ORDER:
        rows = selected_rows.get(bank, [])
        filled = {w: sum(bucket_max(rows, s, e, w)[0] is not None for _, s, e in AU_TENURES) for w in WITHDRAWAL_TYPES}
        print(f"  {DISPLAY_NAMES[bank]:<9} {status.get(bank, {}).get('status', 'MISSING'):<24} "
              f"C buckets {filled[CALLABLE]:>2}/{len(AU_TENURES)}  NC buckets {filled[NON_CALLABLE]:>2}/{len(AU_TENURES)}")
    gaps = coverage_report(selected_rows)
    if gaps:
        print("\nTENURES WITHOUT A PUBLISHED RATE (left blank in the matrix)")
        for line in gaps:
            print("  " + line)
    if failures:
        print("\nFAILURES")
        for bank, error in failures:
            print(f"  {bank}: {error}")

    print("\nBULK SCRAPER SUMMARY")
    for bank in BANK_ORDER:
        st_info = status.get(bank, {})
        st_name = st_info.get("status", "SKIPPED")
        rows = data.get(bank, [])
        c_count = sum(r.WithdrawalType == CALLABLE for r in rows)
        nc_count = sum(r.WithdrawalType == NON_CALLABLE for r in rows)
        elapsed_s = f"{bank_times.get(bank, 0.0):.1f}s"
        if st_name == "SUCCESS":
            src = bank_sources.get(bank, "live-request")
            print(f"{bank:<9} SUCCESS Callable={c_count:<3} Non-Callable={nc_count:<3} Source={src} Time={elapsed_s}")
        elif st_name == "FAILED":
            reason = bank_reasons.get(bank, "no valid live source")
            print(f"{bank:<9} FAILED  Callable=0   Non-Callable=0   Reason={reason} Time={elapsed_s}")
        else:
            print(f"{bank:<9} SKIPPED Callable=0   Non-Callable=0   Time=0.0s")

    success_count = sum(status.get(b, {}).get('status') == 'SUCCESS' for b in BANK_ORDER)
    failed_count = sum(status.get(b, {}).get('status') == 'FAILED' for b in BANK_ORDER)
    skipped_count = sum(status.get(b, {}).get('status') not in ('SUCCESS', 'FAILED') for b in BANK_ORDER)
    print(f"TOTAL BANKS={len(BANK_ORDER)}")
    print(f"SUCCESS={success_count}")
    print(f"FAILED={failed_count}")
    print(f"SKIPPED={skipped_count}")
    print(f"TOTAL TIME={total_time:.1f}s")
    print(f"OVERALL STATUS={overall_status}")
    LOG.info("BULK SCRAPER SUMMARY: TOTAL=%s SUCCESS=%s FAILED=%s TOTAL_TIME=%.1fs OVERALL=%s",
             len(BANK_ORDER), success_count, failed_count, total_time, overall_status)

    print(f"\nCSV folder: {OUTPUT_DIR}\nWorkbook:   {workbook}")
    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
