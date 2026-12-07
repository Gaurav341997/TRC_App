import re
from datetime import datetime


def stamp():
    """Return current local timestamp formatted as YYYYMMDD_HHMM."""
    return datetime.now().strftime("%Y%m%d_%H%M")


def eff_stamp(eff_date_str=None):
    """Build YYYYMMDD_HHMM export stamp from an effective date string."""
    time_part = datetime.now().strftime("%H%M")

    if eff_date_str:
        s = str(eff_date_str).strip()

        for fmt in (
            "%d-%b-%y",
            "%d-%b-%Y",
            "%Y-%m-%d",
        ):
            try:
                dt = datetime.strptime(s, fmt)

                return (
                    f"{dt.strftime('%Y%m%d')}_"
                    f"{time_part}"
                )

            except ValueError:
                pass

        digits = re.sub(
            r"[^\d]",
            "",
            s,
        )

        if len(digits) == 8:
            return f"{digits}_{time_part}"

    return datetime.now().strftime(
        "%Y%m%d_%H%M"
    )


def format_eff_date_csv(eff_date_str):
    """Format date string strictly to yyyy-mm-dd (e.g. 2026-09-25) for CSV rows."""
    if not eff_date_str:
        return ""
    s = str(eff_date_str).strip()
    # Try parsing with .title() so "25-sep-26", "25-SEP-26", "25-Sep-26" all parse correctly
    for fmt in ("%Y-%m-%d", "%d-%b-%y", "%d-%b-%Y", "%d/%m/%Y", "%d-%m-%Y", "%d %b %Y", "%d-%B-%Y"):
        try:
            dt = datetime.strptime(s.title(), fmt)
            return dt.strftime("%Y-%m-%d")
        except ValueError:
            pass
    return s


def format_to_yyyy_mm_dd(d_str):
    """Convert dates like '25-Sep-26' or '25-Sep-2026' to '2026-09-25' (YYYY-MM-DD)."""
    if not d_str:
        return d_str

    months = {
        "jan": "01", "feb": "02", "mar": "03", "apr": "04", "may": "05", "jun": "06",
        "jul": "07", "aug": "08", "sep": "09", "oct": "10", "nov": "11", "dec": "12",
    }

    # Already YYYY-MM-DD format
    if "-" in d_str and len(d_str.split("-")[0]) == 4:
        return d_str

    parts = d_str.split("-")
    if len(parts) == 3:
        dd = parts[0].zfill(2)
        m_part = parts[1].lower()[:3]
        mm = months.get(m_part, parts[1].zfill(2))
        yy = parts[2]
        if len(yy) == 2:
            yy = "20" + yy
        return f"{yy}-{mm}-{dd}"

    return d_str

