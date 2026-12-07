#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Backward-compatible entry point wrapper for rates.comparison_engine.retail."""

import sys
from pathlib import Path

if __package__:
    from .retail.builder import run_builder_source
    from .retail.runner import ROOT, SCRAPER_RUNNERS, _run_builder, _run_one, main
else:
    _ENGINE_DIR = str(Path(__file__).resolve().parent)
    if _ENGINE_DIR not in sys.path:
        sys.path.insert(0, _ENGINE_DIR)
    from retail.builder import run_builder_source
    from retail.runner import ROOT, SCRAPER_RUNNERS, _run_builder, _run_one, main

__all__ = [
    "ROOT",
    "SCRAPER_RUNNERS",
    "_run_builder",
    "_run_one",
    "main",
    "run_builder_source",
]

if __name__ == "__main__":
    raise SystemExit(main())
