#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Backward-compatible entry point wrapper for rates.comparison_engine.summary."""

import sys
from pathlib import Path

if __package__:
    from .summary.engine import (
        BASE_DIR,
        BULK_OUTPUT_DIR,
        RETAIL_OUTPUT_DIR,
        SUMMARY_WORKBOOK_PATH,
        build_summary_data,
        build_summary_workbook,
        main,
    )
else:
    _ENGINE_DIR = str(Path(__file__).resolve().parent)
    if _ENGINE_DIR not in sys.path:
        sys.path.insert(0, _ENGINE_DIR)
    from summary.engine import (
        BASE_DIR,
        BULK_OUTPUT_DIR,
        RETAIL_OUTPUT_DIR,
        SUMMARY_WORKBOOK_PATH,
        build_summary_data,
        build_summary_workbook,
        main,
    )

__all__ = [
    "BASE_DIR",
    "BULK_OUTPUT_DIR",
    "RETAIL_OUTPUT_DIR",
    "SUMMARY_WORKBOOK_PATH",
    "build_summary_data",
    "build_summary_workbook",
    "main",
]

if __name__ == "__main__":
    raise SystemExit(main())
