#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Backward-compatible entry point wrapper for rates.comparison_engine.bulk."""

import sys
from pathlib import Path

if __package__:
    from .bulk.builder import (
        bucket_max,
        build_workbook,
        check_au_alignment,
        coverage_report,
        fmt_date,
        overlapping,
    )
    from .bulk.engine import (
        CALLABLE,
        NON_CALLABLE,
        OUTPUT_DIR,
        PARSERS,
        RESULT_FILE,
        ROOT,
        RateRow,
        read_csv,
        read_latest_csv,
        read_today_csv,
        scrape_bank,
        select_amount_band_rows,
        select_amount_rows,
    )
    from .bulk.runner import main
else:
    _ENGINE_DIR = str(Path(__file__).resolve().parent)
    if _ENGINE_DIR not in sys.path:
        sys.path.insert(0, _ENGINE_DIR)
    from bulk.builder import (
        bucket_max,
        build_workbook,
        check_au_alignment,
        coverage_report,
        fmt_date,
        overlapping,
    )
    from bulk.engine import (
        CALLABLE,
        NON_CALLABLE,
        OUTPUT_DIR,
        PARSERS,
        RESULT_FILE,
        ROOT,
        RateRow,
        read_csv,
        read_latest_csv,
        read_today_csv,
        scrape_bank,
        select_amount_band_rows,
        select_amount_rows,
    )
    from bulk.runner import main

__all__ = [
    "CALLABLE",
    "NON_CALLABLE",
    "OUTPUT_DIR",
    "PARSERS",
    "RESULT_FILE",
    "ROOT",
    "RateRow",
    "bucket_max",
    "build_workbook",
    "check_au_alignment",
    "coverage_report",
    "fmt_date",
    "main",
    "overlapping",
    "read_csv",
    "read_latest_csv",
    "read_today_csv",
    "scrape_bank",
    "select_amount_band_rows",
    "select_amount_rows",
]

if __name__ == "__main__":
    raise SystemExit(main())
