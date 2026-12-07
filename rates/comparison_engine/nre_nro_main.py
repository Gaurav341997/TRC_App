#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Backward-compatible entry point wrapper for rates.comparison_engine.nre_nro."""

import sys
from pathlib import Path

if __package__:
    from .nre_nro.builder import run_comparison_builder
    from .nre_nro.runner import ROOT, SCRAPER_RUNNERS, _run_one, main
else:
    _ENGINE_DIR = str(Path(__file__).resolve().parent)
    if _ENGINE_DIR not in sys.path:
        sys.path.insert(0, _ENGINE_DIR)
    from nre_nro.builder import run_comparison_builder
    from nre_nro.runner import ROOT, SCRAPER_RUNNERS, _run_one, main

__all__ = [
    "ROOT",
    "SCRAPER_RUNNERS",
    "_run_one",
    "main",
    "run_comparison_builder",
]

if __name__ == "__main__":
    raise SystemExit(main())
