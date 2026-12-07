#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Backward-compatible entry point wrapper for rates.comparison_engine.savings."""

import sys
from pathlib import Path

if __package__:
    from .savings.builder import build_workbook
    from .savings.engine import (
        BANK_GROUPS,
        BANK_ORDER,
        DISPLAY_NAMES,
        OUTPUT_DIR,
        PARSERS,
        RESULT_FILE,
        SAVINGS_SLABS,
        SavingsRateRow,
        read_latest_csv,
        read_today_csv,
        scrape_bank,
    )
    from .savings.runner import main
else:
    _ENGINE_DIR = str(Path(__file__).resolve().parent)
    if _ENGINE_DIR not in sys.path:
        sys.path.insert(0, _ENGINE_DIR)
    from savings.builder import build_workbook
    from savings.engine import (
        BANK_GROUPS,
        BANK_ORDER,
        DISPLAY_NAMES,
        OUTPUT_DIR,
        PARSERS,
        RESULT_FILE,
        SAVINGS_SLABS,
        SavingsRateRow,
        read_latest_csv,
        read_today_csv,
        scrape_bank,
    )
    from savings.runner import main

__all__ = [
    "BANK_GROUPS",
    "BANK_ORDER",
    "DISPLAY_NAMES",
    "OUTPUT_DIR",
    "PARSERS",
    "RESULT_FILE",
    "SAVINGS_SLABS",
    "SavingsRateRow",
    "build_workbook",
    "main",
    "read_latest_csv",
    "read_today_csv",
    "scrape_bank",
]

if __name__ == "__main__":
    raise SystemExit(main())

