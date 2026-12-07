from __future__ import annotations

import argparse
import os
import time
import traceback

from .builder import build_workbook
from .engine import (
    BANK_ORDER,
    DISPLAY_NAMES,
    LOG,
    OUTPUT_DIR,
    PARSERS,
    RESULT_FILE,
    SAVINGS_SLABS,
    SavingsRateRow,
    read_latest_csv,
    scrape_bank,
)


def main() -> int:
    ap = argparse.ArgumentParser(description="Scrape Savings Account rates and compare against AU BANK slabs.")
    ap.add_argument("--only", default="", help="Comma-separated banks to scrape, e.g. AU,SBI,EQUITAS")
    ap.add_argument("--skip-scrape", action="store_true", help="Build workbook from latest CSVs without scraping")
    ap.add_argument("--skip-build", action="store_true", help="Scrape only without building workbook")
    args = ap.parse_args()

    env_only = os.getenv("SAVINGS_ONLY_BANK", "").strip().upper()
    cli_only = [b.strip().upper() for b in args.only.split(",") if b.strip()]
    selected = cli_only or ([env_only] if env_only else BANK_ORDER)
    unknown = [b for b in selected if b not in PARSERS]
    if unknown:
        ap.error(f"Unknown bank(s): {', '.join(unknown)}. Choose from {', '.join(BANK_ORDER)}")

    data: dict[str, list[SavingsRateRow]] = {}
    status: dict[str, dict] = {}
    failures: list[tuple[str, str]] = []
    start_total = time.time()

    if not args.skip_scrape:
        for bank in selected:
            try:
                rows, mode = scrape_bank(bank)
                data[bank] = rows
                status[bank] = {"status": "SUCCESS", "mode": mode}
            except Exception as exc:
                failures.append((bank, str(exc)))
                status[bank] = {"status": "FAILED", "note": str(exc)[:300]}
                LOG.error("%s failed: %s", bank, exc)

    for bank in BANK_ORDER:
        if bank not in data:
            path, rows = read_latest_csv(bank)
            if rows:
                data[bank] = rows
                if bank not in status:
                    status[bank] = {"status": "SUCCESS", "mode": f"csv_{path.name}" if path else "csv"}
            elif bank not in status:
                status[bank] = {"status": "MISSING"}

    workbook = RESULT_FILE
    if not args.skip_build:
        try:
            workbook = build_workbook(data, status)
        except Exception as exc:
            failures.append(("BUILDER", str(exc)))
            LOG.error("Savings builder failed: %s", exc)
            traceback.print_exc()

    elapsed = time.time() - start_total
    print(f"\nSAVINGS ACCOUNT RATE SUMMARY ({len(SAVINGS_SLABS)} slabs, {elapsed:.1f}s)")
    for bank in BANK_ORDER:
        rows = data.get(bank, [])
        st = status.get(bank, {}).get("status", "MISSING")
        eff = rows[0].EffectiveDate if rows else "-"
        print(f"  {DISPLAY_NAMES[bank]:<10} {st:<10} rows={len(rows):>2}/{len(SAVINGS_SLABS)} eff={eff}")

    if failures:
        print("\nFAILURES")
        for b, err in failures:
            print(f"  {b}: {err}")

    print(f"\nCSV folder: {OUTPUT_DIR}\nWorkbook:   {workbook}")
    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())

