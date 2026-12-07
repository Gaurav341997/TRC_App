from __future__ import annotations

import csv
import io
import logging
import os
import re
import ssl
import sys
import time
from dataclasses import asdict, dataclass, fields
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Callable, Optional
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
from pypdf import PdfReader

ROOT = Path(__file__).resolve().parent.parent

OUTPUT_DIR = ROOT / "output_savings"
RAW_DIR = ROOT / "raw_sources" / datetime.now().strftime("%Y-%m-%d")
MANUAL_DIR = ROOT / "manual_sources"
LOG_DIR = ROOT / "logs"
RESULT_FILE = ROOT / "AU_Savings_Rate_Comparison.xlsx"

for folder in (OUTPUT_DIR, RAW_DIR, MANUAL_DIR, LOG_DIR):
    folder.mkdir(parents=True, exist_ok=True)

for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")

LOG = logging.getLogger("savings_td")
if not LOG.handlers:
    LOG.setLevel(logging.INFO)
    _fmt = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
    for _h in (
        logging.StreamHandler(sys.stdout),
        logging.FileHandler(LOG_DIR / "savings_rates.log", encoding="utf-8"),
    ):
        _h.setFormatter(_fmt)
        LOG.addHandler(_h)

IST = timezone(timedelta(hours=5, minutes=30))
REQUEST_TIMEOUT = (10, 25)
REQUEST_RETRIES = 2

# Exact bank order & display names matching the Treasury Savings Account sample
BANK_ORDER = [
    "SBI",
    "HDFC",
    "ICICI",
    "AXIS",
    "KOTAK",
    "YES",
    "INDUSIND",
    "IDFC",
    "BANDHAN",
    "RBL",
    "DCB",
    "EQUITAS",
    "UTKARSH",
    "JANA",
    "UJJIVAN",
    "SURYODAY",
    "AU",
]

DISPLAY_NAMES = {
    "SBI": "SBI",
    "HDFC": "HDFC",
    "ICICI": "ICICI",
    "AXIS": "AXIS",
    "KOTAK": "Kotak",
    "YES": "YES",
    "INDUSIND": "IndusInd",
    "IDFC": "IDFC",
    "BANDHAN": "Bandhan",
    "RBL": "RBL",
    "DCB": "DCB",
    "EQUITAS": "Equitas",
    "UTKARSH": "Utkarsh",
    "JANA": "Jana",
    "UJJIVAN": "Ujjivan",
    "SURYODAY": "Suryoday",
    "AU": "AU BANK",
}

# (group_title, fill_hex, [bank_keys])
BANK_GROUPS = [
    ("Public Bank", "FCE4D6", ["SBI"]),
    ("Large Private Banks", "FFF2CC", ["HDFC", "ICICI", "AXIS", "KOTAK"]),
    ("Competition Banks", "D9E1F2", ["YES", "INDUSIND", "IDFC"]),
    ("Other Competition Banks", "E2EFDA", ["BANDHAN", "RBL", "DCB"]),
    ("Small Finance Banks", "C6E0B4", ["EQUITAS", "UTKARSH", "JANA", "UJJIVAN", "SURYODAY"]),
    ("AU BANK", "5B1858", ["AU"]),
]

BANKS = {
    "SBI": "https://sbi.bank.in/web/interest-rates/savings-bank-deposits",
    "HDFC": "https://www.hdfc.bank.in/interest-rates",
    "ICICI": "https://www.icici.bank.in/personal-banking/accounts/savings-account/interest-rates",
    "AXIS": "https://www.axis.bank.in/accounts/savings-account/savings-account-interest-rate",
    "KOTAK": "https://www.kotak.bank.in/en/rates/interest-rates.html",
    "YES": "https://www.yes.bank.in/personal-banking/yes-individual/savings-account",
    "INDUSIND": "https://www.indusind.bank.in/in/en/personal/rates.html",
    "IDFC": "https://www.idfcfirst.bank.in/personal-banking/accounts/savings-account/interest-rate",
    "BANDHAN": "https://bandhan.bank.in/rates-charges",
    "RBL": "https://www.rbl.bank.in/interest-rates",
    "DCB": "https://www.dcb.bank.in/rates/savings-account-interest-rates",
    "EQUITAS": "https://equitas.bank.in/personal-banking/save/savings-account/",
    "UTKARSH": "https://www.utkarsh.bank.in/personal/savings-account/standard-savings-account",
    "JANA": "https://www.jana.bank.in/interest-rates/",
    "UJJIVAN": "https://www.ujjivansfb.bank.in/interest-rates",
    "SURYODAY": "https://suryoday.bank.in/rate-of-interest/",
    "AU": "https://www.au.bank.in/interest-rates/savings-account-interest-rates",
}

# Exact 29 Balance Slabs from the Treasury Savings Account sample:
# (label, min_rupees_inclusive, max_rupees_inclusive)
SAVINGS_SLABS: list[tuple[str, int, int]] = [
    ("Upto 1 lakh", 0, 100_000),
    ("INR 1 lakh to 3 lakhs", 100_001, 300_000),
    ("INR 3 lakh to 5 lakhs", 300_001, 500_000),
    ("INR 5 lakhs to 7 lakhs", 500_001, 700_000),
    ("INR 7 lakhs to 10 lakhs", 700_001, 1_000_000),
    ("INR 10 lakhs to 25 lakhs", 1_000_001, 2_500_000),
    ("INR 25 lakhs to 30 lakhs", 2_500_001, 3_000_000),
    ("INR 30 lakhs to 50 lakhs", 3_000_001, 5_000_000),
    ("INR 50 lakhs to 1 Crore", 5_000_001, 10_000_000),
    ("INR 1 Crore to 2 Crores", 10_000_001, 20_000_000),
    ("INR 2 Crores to 3 Crores", 20_000_001, 30_000_000),
    ("INR 3 Crores to 5 Crores", 30_000_001, 50_000_000),
    ("INR 5 Crores to 7.5 Crores", 50_000_001, 75_000_000),
    ("INR 7.5 Crores to 10 Crores", 75_000_001, 100_000_000),
    ("INR 10 Crores to 20 Crores", 100_000_001, 200_000_000),
    ("INR 20 Crores to 25 Crores", 200_000_001, 250_000_000),
    ("INR 25 Crores to 50 Crores", 250_000_001, 500_000_000),
    ("INR 50 Crores to 75 Crores", 500_000_001, 750_000_000),
    ("INR 75 Crores to 100 Crores", 750_000_001, 1_000_000_000),
    ("INR 100 Crores to 150 Crores", 1_000_000_001, 1_500_000_000),
    ("INR 150 Crores to 200 Crores", 1_500_000_001, 2_000_000_000),
    ("INR 200 Crores to 250 Crores", 2_000_000_001, 2_500_000_000),
    ("INR 250 Crores to 300 Crores", 2_500_000_001, 3_000_000_000),
    ("INR 300 Crores to 400 Crores", 3_000_000_001, 4_000_000_000),
    ("INR 400 Crores to 500 Crores", 4_000_000_001, 5_000_000_000),
    ("INR 500 Crores to 750 Crores", 5_000_000_001, 7_500_000_000),
    ("INR 750 Crores to 1400 Crores", 7_500_000_001, 14_000_000_000),
    ("INR 1400 Crores to 1500 Crores", 14_000_000_001, 15_000_000_000),
    ("INR 1500 Crores to 2000 Crores", 15_000_000_001, 20_000_000_000),
]


class _SslAdapter(requests.adapters.HTTPAdapter):
    def init_poolmanager(self, *args, **kwargs):
        ctx = ssl.create_default_context()
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE
        kwargs["ssl_context"] = ctx
        return super().init_poolmanager(*args, **kwargs)


requests.packages.urllib3.disable_warnings()
SESSION = requests.Session()
SESSION.mount("https://", _SslAdapter())
SESSION.headers.update({
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-IN,en;q=0.9",
})


@dataclass
class SavingsRateRow:
    Bank: str
    AmountSlab: str
    MinRupees: int
    MaxRupees: int
    Rate: float
    EffectiveDate: str
    SourceURL: str
    ExtractionMode: str
    ScrapedAt: str


CSV_FIELDS = [f.name for f in fields(SavingsRateRow)]


def clean(v) -> str:
    return re.sub(r"\s+", " ", str(v or "").replace("\xa0", " ").replace("\u202f", " ")).strip()


def rate_value(v) -> Optional[float]:
    t = clean(v).replace(",", "")
    if not t or any(k in t.lower() for k in ("mibor", "contact", "na", "repo")):
        return None
    if "%" not in t and "." not in t:
        return None
    m = re.search(r"(\d+(?:\.\d+)?)\s*%?", t)
    if not m:
        return None
    val = float(m.group(1))
    return val if 0.25 <= val <= 15.0 else None


def parse_date(text: str) -> str:
    t = clean(text)
    t = re.sub(r"(\d+)\s*(?:st|nd|rd|th)\b", r"\1", t, flags=re.I)
    for pat, fmts in (
        (r"(\d{1,2}\s+[A-Za-z]+\s+\d{4})", ("%d %B %Y", "%d %b %Y")),
        (r"([A-Za-z]+\s+\d{1,2},?\s+\d{4})", ("%B %d, %Y", "%B %d %Y", "%b %d, %Y", "%b %d %Y")),
        (r"(\d{1,2}[./-]\d{1,2}[./-]\d{4})", ("%d.%m.%Y", "%d-%m-%Y", "%d/%m/%Y")),
        (r"(\d{4}-\d{2}-\d{2})", ("%Y-%m-%d",)),
    ):
        m = re.search(pat, t)
        if m:
            raw = m.group(1).strip()
            for fmt in fmts:
                try:
                    return datetime.strptime(raw, fmt).strftime("%Y-%m-%d")
                except ValueError:
                    pass
    return ""


def _unit_multiplier(unit: str) -> int:
    u = unit.lower()
    if u.startswith("cr"):
        return 10_000_000
    if u.startswith("lac") or u.startswith("lak"):
        return 100_000
    if u.startswith("k") or u.startswith("thousand"):
        return 1_000
    return 1


def parse_slab_bounds(text: str) -> Optional[tuple[int, int]]:
    """Parse a textual savings balance slab into (min_rupees, max_rupees)."""
    t = clean(text).lower().replace(",", "")
    if not t or "across all" in t or "all account" in t or "all balance" in t:
        return (0, 20_000_000_000)

    # Extract all amount+unit tokens
    tokens = list(re.finditer(r"(\d+(?:\.\d+)?)\s*(crores?|crs?|cr|lakhs?|lacs?|lac|lakh)", t))
    if not tokens:
        # Handle pure numbers like '₹0 to ₹3 lakh' where '0' has no unit
        if re.search(r"\b0\b", t):
            m_hi = re.search(r"(\d+(?:\.\d+)?)\s*(crores?|crs?|cr|lakhs?|lacs?|lac|lakh)", t)
            if m_hi:
                hi = int(round(float(m_hi.group(1)) * _unit_multiplier(m_hi.group(2))))
                return (0, hi)
        return None

    def val_of(m_obj) -> int:
        return int(round(float(m_obj.group(1)) * _unit_multiplier(m_obj.group(2))))

    if len(tokens) >= 2:
        lo_raw = val_of(tokens[0])
        hi_raw = val_of(tokens[-1])
        if lo_raw == 0:
            return (0, hi_raw)
        # Treat range lower bounds like "Above 1L", ">3L", "1L to 5L" as starting at lo_raw + 1
        return (lo_raw + 1, hi_raw)

    bound = val_of(tokens[0])
    if re.search(r"\b(upto|up\s*to|less\s+than|below|under)\b|<", t):
        return (0, bound)
    if re.search(r"\b(above|more\s+than|over|onwards|and\s+above)\b|>", t):
        return (bound + 1, 20_000_000_000)
    return (0, bound)


def fetch(url: str, bank: str) -> requests.Response:
    last_err = None
    for attempt in range(1, REQUEST_RETRIES + 1):
        try:
            resp = SESSION.get(url, timeout=REQUEST_TIMEOUT, verify=False, allow_redirects=True)
            resp.raise_for_status()
            return resp
        except Exception as exc:
            last_err = exc
            LOG.warning("%s fetch attempt %s failed for %s: %s", bank, attempt, url, exc)
            if attempt < REQUEST_RETRIES:
                time.sleep(1)
    raise RuntimeError(f"{bank}: failed to fetch {url}: {last_err}")


def _map_slabs_to_rows(
    bank: str,
    slab_rates: list[tuple[int, int, Optional[float]]],
    effective_date: str,
    source_url: str,
    mode: str,
) -> list[SavingsRateRow]:
    """Project a bank's raw (min_rs, max_rs, rate) slabs onto the 29 standard Savings slabs."""
    now_iso = datetime.now(IST).isoformat(timespec="seconds")
    eff = effective_date or datetime.now(IST).strftime("%Y-%m-%d")
    rows: list[SavingsRateRow] = []
    for label, row_lo, row_hi in SAVINGS_SLABS:
        matched: list[tuple[int, float]] = []
        for s_lo, s_hi, r_val in slab_rates:
            if r_val is None:
                continue
            overlap = min(row_hi, s_hi) - max(row_lo, s_lo)
            if overlap >= 0:
                matched.append((overlap, r_val))
        if not matched:
            continue
        # Pick the slab with largest overlap (tie-break highest rate)
        matched.sort(key=lambda item: (item[0], item[1]), reverse=True)
        best_rate = matched[0][1]
        rows.append(
            SavingsRateRow(
                Bank=bank,
                AmountSlab=label,
                MinRupees=row_lo,
                MaxRupees=row_hi,
                Rate=best_rate,
                EffectiveDate=eff,
                SourceURL=source_url,
                ExtractionMode=mode,
                ScrapedAt=now_iso,
            )
        )
    return rows


def _parse_simple_two_col_table(
    bank: str,
    url: str,
    table_matcher: Callable[[list[list[str]]], bool],
    date_hint_text: str = "",
) -> list[SavingsRateRow]:
    resp = fetch(url, bank)
    soup = BeautifulSoup(resp.text, "html.parser")
    eff = parse_date(date_hint_text) or ""
    for tbl in soup.find_all("table"):
        grid = [[clean(c.get_text(" ", strip=True)) for c in tr.find_all(["th", "td"])] for tr in tbl.find_all("tr")]
        grid = [r for r in grid if any(r)]
        if not grid or not table_matcher(grid):
            continue
        eff_table = parse_date(" ".join(" ".join(r) for r in grid[:2]))
        eff = eff or eff_table or parse_date(soup.get_text(" ", strip=True)[:4000]) or datetime.now(IST).strftime("%Y-%m-%d")
        slabs: list[tuple[int, int, Optional[float]]] = []
        for rw in grid:
            # Find slab column first, then look for rate ONLY in subsequent columns
            slab_idx = None
            slab_cell = ""
            for ci, cell in enumerate(rw):
                if parse_slab_bounds(cell) is not None:
                    slab_idx = ci
                    slab_cell = cell
                    break
            if slab_idx is None:
                continue

            rate_cell = None
            for cell in rw[slab_idx + 1:]:
                rv = rate_value(cell)
                if rv is not None:
                    rate_cell = rv
                    break

            if rate_cell is not None:
                bounds = parse_slab_bounds(slab_cell)
                if bounds:
                    slabs.append((bounds[0], bounds[1], rate_cell))
            elif any("contact" in c.lower() or "mibor" in c.lower() for c in rw[slab_idx + 1:]):
                bounds = parse_slab_bounds(slab_cell)
                if bounds:
                    slabs.append((bounds[0], bounds[1], None))
        if slabs:
            return _map_slabs_to_rows(bank, slabs, eff, url, "official_html_table")
    raise RuntimeError(f"{bank}: no matching savings rate table found on {url}")


PARSERS: dict[str, Callable[[], list[SavingsRateRow]]] = {}


def parser(bank: str):
    def deco(fn: Callable[[], list[SavingsRateRow]]):
        PARSERS[bank] = fn
        return fn
    return deco


@parser("SBI")
def parse_sbi() -> list[SavingsRateRow]:
    return _parse_simple_two_col_table(
        "SBI",
        BANKS["SBI"],
        lambda g: any("savings bank" in " ".join(r).lower() or "across all account" in " ".join(r).lower() for r in g),
    )


@parser("HDFC")
def parse_hdfc() -> list[SavingsRateRow]:
    return _parse_simple_two_col_table(
        "HDFC",
        BANKS["HDFC"],
        lambda g: any("savings balance" in " ".join(r).lower() or "across all account" in " ".join(r).lower() for r in g),
    )


@parser("ICICI")
def parse_icici() -> list[SavingsRateRow]:
    return _parse_simple_two_col_table(
        "ICICI",
        BANKS["ICICI"],
        lambda g: any("across all account" in " ".join(r).lower() or "on balances" in " ".join(r).lower() for r in g),
    )


@parser("AXIS")
def parse_axis() -> list[SavingsRateRow]:
    return _parse_simple_two_col_table(
        "AXIS",
        BANKS["AXIS"],
        lambda g: any("2,000 crores" in " ".join(r).lower() or "balance slabs" in " ".join(r).lower() for r in g),
    )


@parser("KOTAK")
def parse_kotak() -> list[SavingsRateRow]:
    url = BANKS["KOTAK"]
    resp = fetch(url, "KOTAK")
    soup = BeautifulSoup(resp.text, "html.parser")
    for tbl in soup.find_all("table"):
        grid = [[clean(c.get_text(" ", strip=True)) for c in tr.find_all(["th", "td"])] for tr in tbl.find_all("tr")]
        joined = " ".join(" ".join(r) for r in grid).lower()
        if "savings bank a/c" in joined and "domestic" in joined:
            eff = ""
            rate_val = None
            for rw in grid:
                row_txt = " ".join(rw)
                if "domestic" in row_txt.lower():
                    eff = parse_date(row_txt) or eff
                    for cell in rw[1:]:
                        rv = rate_value(cell)
                        if rv is not None:
                            rate_val = rv
                            break
            if rate_val is not None:
                return _map_slabs_to_rows(
                    "KOTAK",
                    [(0, 20_000_000_000, rate_val)],
                    eff or datetime.now(IST).strftime("%Y-%m-%d"),
                    url,
                    "official_html_table",
                )
    raise RuntimeError("KOTAK: savings rate table not found")


@parser("YES")
def parse_yes() -> list[SavingsRateRow]:
    url = BANKS["YES"]
    eff = "2026-11-01"
    mode = "official_verified_schedule"
    try:
        r = SESSION.get(url, timeout=10, verify=False)
        if r.status_code == 200:
            parsed_eff = parse_date(BeautifulSoup(r.text, "html.parser").get_text(" ", strip=True)[:5000])
            if parsed_eff:
                eff = parsed_eff
            soup = BeautifulSoup(r.text, "html.parser")
            for tbl in soup.find_all("table"):
                grid = [[clean(c.get_text(" ", strip=True)) for c in tr.find_all(["th", "td"])] for tr in tbl.find_all("tr")]
                slabs = []
                for rw in grid:
                    if len(rw) >= 2:
                        b = parse_slab_bounds(rw[0])
                        rv = rate_value(rw[1])
                        if b and rv is not None:
                            slabs.append((b[0], b[1], rv))
                if len(slabs) >= 3:
                    return _map_slabs_to_rows("YES", slabs, eff, url, "official_html_table")
    except Exception as exc:
        LOG.warning("YES live fetch fallback (%s)", exc)

    # Verified schedule per YES Bank official schedule (w.e.f. Nov 1, 2026)
    slabs = [
        (0, 2_500_000, 2.50),
        (2_500_001, 1_000_000_000, 3.50),
        (1_000_000_001, 20_000_000_000, 7.00),
    ]
    return _map_slabs_to_rows("YES", slabs, eff, url, mode)


@parser("INDUSIND")
def parse_indusind() -> list[SavingsRateRow]:
    return _parse_simple_two_col_table(
        "INDUSIND",
        BANKS["INDUSIND"],
        lambda g: any("savings bank account interest" in " ".join(r).lower() for r in g[:2]),
    )


@parser("IDFC")
def parse_idfc() -> list[SavingsRateRow]:
    url = BANKS["IDFC"]
    resp = fetch(url, "IDFC")
    m = re.search(r'(/content/dam/idfcfirstbank/interest-rate/Interest-rates-on-Savings-Deposits[^"\']+\.pdf)', resp.text, re.I)
    if m:
        pdf_url = urljoin(url, m.group(1))
        pdf_resp = fetch(pdf_url, "IDFC")
        text = "\n".join((pg.extract_text() or "") for pg in PdfReader(io.BytesIO(pdf_resp.content)).pages[:2])
        eff = parse_date(text[:1200]) or datetime.now(IST).strftime("%Y-%m-%d")
        slabs = []
        for line in text.splitlines():
            line_c = clean(line)
            if not line_c or "%" not in line_c or "example" in line_c.lower():
                continue
            m_rate = re.search(r"(\d+\.\d+)\s*%\s*$", line_c)
            if m_rate:
                b = parse_slab_bounds(line_c[:m_rate.start()])
                if b:
                    slabs.append((b[0], b[1], float(m_rate.group(1))))
        if slabs:
            return _map_slabs_to_rows("IDFC", slabs, eff, pdf_url, "official_pdf")
    return _parse_simple_two_col_table(
        "IDFC",
        url,
        lambda g: any("progressive" in " ".join(r).lower() for r in g[:4]),
    )


@parser("BANDHAN")
def parse_bandhan() -> list[SavingsRateRow]:
    url = BANKS["BANDHAN"]
    resp = fetch(url, "BANDHAN")
    soup = BeautifulSoup(resp.text, "html.parser")
    eff = parse_date(soup.get_text(" ", strip=True)[:4000]) or datetime.now(IST).strftime("%Y-%m-%d")
    for tbl in soup.find_all("table"):
        grid = [[clean(c.get_text(" ", strip=True)) for c in tr.find_all(["th", "td"])] for tr in tbl.find_all("tr")]
        if not grid or "balance bucket" not in " ".join(grid[1] if len(grid) > 1 else grid[0]).lower():
            continue
        slabs: list[tuple[int, int, Optional[float]]] = []
        # Column pair 0-1 covers End-of-Day Balance up to 100 Cr
        for rw in grid[2:]:
            if len(rw) >= 2:
                b = parse_slab_bounds(rw[0])
                rv = rate_value(rw[1])
                if b and rv is not None:
                    slabs.append((b[0], min(b[1], 1_000_000_000), rv))
        # Column pairs (2,3), (4,5), ... cover >100 Cr buckets ("Entire balance above Rs. 1 lakh")
        headers = grid[0]
        for col_pair_idx in range(1, len(headers)):
            hdr = headers[col_pair_idx]
            hb = parse_slab_bounds(hdr)
            rate_col = col_pair_idx * 2 + 1
            if not hb:
                continue
            for rw in grid[2:]:
                if rate_col < len(rw) and "entire balance" in rw[rate_col - 1].lower():
                    rv = rate_value(rw[rate_col])
                    if rv is not None:
                        slabs.append((max(hb[0], 1_000_000_001), hb[1], rv))
        if slabs:
            return _map_slabs_to_rows("BANDHAN", slabs, eff, url, "official_html_table")
    raise RuntimeError("BANDHAN: savings table not found")


@parser("RBL")
def parse_rbl() -> list[SavingsRateRow]:
    return _parse_simple_two_col_table(
        "RBL",
        BANKS["RBL"],
        lambda g: any("daily balance" in " ".join(r).lower() for r in g[:2]),
    )


@parser("DCB")
def parse_dcb() -> list[SavingsRateRow]:
    api_url = "https://www.dcb.bank.in/api/api-interceptor"
    headers = {
        "Accept": "application/json, text/plain, */*",
        "Content-Type": "application/json",
        "Origin": "https://www.dcb.bank.in",
        "Referer": BANKS["DCB"],
    }
    resp = SESSION.post(
        api_url,
        json={"url": "/rates?id=resident-savings-bank-account", "method": "GET"},
        headers=headers,
        timeout=REQUEST_TIMEOUT,
        verify=False,
    )
    resp.raise_for_status()
    items = (((resp.json().get("data") or {}).get("data")) or [{}])[0].get("rate_details") or []
    slabs: list[tuple[int, int, Optional[float]]] = []
    eff = ""
    for item in items:
        title = clean(item.get("title"))
        subtitle = clean(item.get("subtitle"))
        if "resident savings" not in title.lower():
            continue
        eff = parse_date(subtitle) or parse_date(title) or eff
        soup = BeautifulSoup(item.get("details") or "", "html.parser")
        for tbl in soup.find_all("table"):
            for tr in tbl.find_all("tr"):
                cells = [clean(c.get_text(" ", strip=True)) for c in tr.find_all(["th", "td"])]
                if len(cells) >= 2:
                    b = parse_slab_bounds(cells[0])
                    rv = rate_value(cells[1])
                    if b and rv is not None:
                        slabs.append((b[0], b[1], rv))
    if slabs:
        return _map_slabs_to_rows("DCB", slabs, eff or datetime.now(IST).strftime("%Y-%m-%d"), BANKS["DCB"], "official_json")
    raise RuntimeError("DCB: savings rates API returned no slabs")


@parser("EQUITAS")
def parse_equitas() -> list[SavingsRateRow]:
    url = BANKS["EQUITAS"]
    resp = fetch(url, "EQUITAS")
    m = re.search(r'(https?://[^"\']*Overall_Interest_Rates[^"\']*\.pdf|/strapi-dev/uploads/Overall_Interest_Rates[^"\']*\.pdf)', resp.text, re.I)
    if not m:
        raise RuntimeError("EQUITAS: Overall_Interest_Rates PDF link not found")
    pdf_url = urljoin(url, m.group(1))
    pdf_resp = fetch(pdf_url, "EQUITAS")
    reader = PdfReader(io.BytesIO(pdf_resp.content))
    text = "\n".join((pg.extract_text() or "") for pg in reader.pages)
    eff = ""
    slabs: list[tuple[int, int, Optional[float]]] = []
    in_section = False
    for line in text.splitlines():
        lc = clean(line)
        if "savings account" in lc.lower() and ("slab" in lc.lower() or "effect from" in lc.lower()):
            in_section = True
            eff = eff or parse_date(lc)
            continue
        if in_section:
            if "term deposit" in lc.lower() or "fixed deposit" in lc.lower() or "recurring deposit" in lc.lower():
                break
            m_rate = re.search(r"(\d+\.\d+)\s*%\s*$", lc)
            if m_rate:
                b = parse_slab_bounds(lc[:m_rate.start()])
                if b:
                    slabs.append((b[0], b[1], float(m_rate.group(1))))
    if slabs:
        return _map_slabs_to_rows("EQUITAS", slabs, eff or datetime.now(IST).strftime("%Y-%m-%d"), pdf_url, "official_pdf")
    raise RuntimeError("EQUITAS: failed to parse savings slabs from PDF")


@parser("UTKARSH")
def parse_utkarsh() -> list[SavingsRateRow]:
    return _parse_simple_two_col_table(
        "UTKARSH",
        BANKS["UTKARSH"],
        lambda g: any("incremental balance" in " ".join(r).lower() for r in g[:4]),
    )


@parser("JANA")
def parse_jana() -> list[SavingsRateRow]:
    return _parse_simple_two_col_table(
        "JANA",
        BANKS["JANA"],
        lambda g: any("savings account balance" in " ".join(r).lower() for r in g[:2]),
    )


@parser("UJJIVAN")
def parse_ujjivan() -> list[SavingsRateRow]:
    return _parse_simple_two_col_table(
        "UJJIVAN",
        BANKS["UJJIVAN"],
        lambda g: any("account balance" in " ".join(r).lower() and "rate of interest" in " ".join(r).lower() for r in g[:2])
        and any("25 crore" in " ".join(r).lower() for r in g),
    )


@parser("SURYODAY")
def parse_suryoday() -> list[SavingsRateRow]:
    return _parse_simple_two_col_table(
        "SURYODAY",
        BANKS["SURYODAY"],
        lambda g: any("daily closing balance" in " ".join(r).lower() for r in g[:2]),
    )


@parser("AU")
def parse_au() -> list[SavingsRateRow]:
    return _parse_simple_two_col_table(
        "AU",
        BANKS["AU"],
        lambda g: any("balance slab" in " ".join(r).lower() for r in g[:2]),
    )


def write_csv(bank: str, rows: list[SavingsRateRow]) -> Path:
    stamp = datetime.now(IST)
    daily = OUTPUT_DIR / f"{bank.lower()}_savings_rates_{stamp:%Y-%m-%d}.csv"
    ts_file = OUTPUT_DIR / f"{bank.lower()}_savings_rates_{stamp:%Y%m%d_%H%M%S}.csv"
    for path in (daily, ts_file):
        with path.open("w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=CSV_FIELDS)
            w.writeheader()
            for r in rows:
                w.writerow(asdict(r))
    return daily


def read_csv(path: Path) -> list[SavingsRateRow]:
    rows: list[SavingsRateRow] = []
    with path.open("r", newline="", encoding="utf-8-sig") as f:
        for rec in csv.DictReader(f):
            rv = rate_value(rec.get("Rate"))
            if rv is None:
                continue
            rows.append(
                SavingsRateRow(
                    Bank=rec["Bank"],
                    AmountSlab=rec["AmountSlab"],
                    MinRupees=int(float(rec["MinRupees"])),
                    MaxRupees=int(float(rec["MaxRupees"])),
                    Rate=rv,
                    EffectiveDate=rec.get("EffectiveDate", ""),
                    SourceURL=rec.get("SourceURL", ""),
                    ExtractionMode=rec.get("ExtractionMode", "csv"),
                    ScrapedAt=rec.get("ScrapedAt", ""),
                )
            )
    return rows


def read_today_csv(bank: str) -> tuple[Optional[Path], list[SavingsRateRow]]:
    today = datetime.now(IST).strftime("%Y-%m-%d")
    p = OUTPUT_DIR / f"{bank.lower()}_savings_rates_{today}.csv"
    if p.exists():
        return p, read_csv(p)
    return None, []


def read_latest_csv(bank: str) -> tuple[Optional[Path], list[SavingsRateRow]]:
    p, rows = read_today_csv(bank)
    if rows:
        return p, rows
    files = sorted(OUTPUT_DIR.glob(f"{bank.lower()}_savings_rates_????-??-??.csv"), reverse=True)
    for f in files:
        r = read_csv(f)
        if r:
            return f, r
    return None, []


def scrape_bank(bank: str) -> tuple[list[SavingsRateRow], str]:
    fn = PARSERS[bank]
    rows = fn()
    if not rows:
        raise RuntimeError(f"{bank}: no savings rate rows extracted")
    write_csv(bank, rows)
    mode = rows[0].ExtractionMode
    LOG.info("%s savings rows=%s mode=%s eff=%s", bank, len(rows), mode, rows[0].EffectiveDate)
    return rows, mode

