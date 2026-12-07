import re


def parse_amt(v):
    """Extract a float amount from a formatted string or number, or None."""
    digits = re.sub(
        r"[^\d.]",
        "",
        str(v if v is not None else ""),
    )

    try:
        return float(digits)
    except ValueError:
        return None


def to_int(v):
    """Convert an amount value to int, returning None if unparseable."""
    a = parse_amt(v)
    return int(a) if a is not None else None


def fmt_int(v):
    """Format an amount value as an integer string, or empty string."""
    a = parse_amt(v)
    return "" if a is None else str(int(a))


def fmt_rate(v):
    """Format a rate value with trailing percent sign for CSV export."""
    try:
        return "" if v in ("", None) else ("%g%%" % float(v))
    except (ValueError, TypeError):
        return ""


def amt_str(n):
    """Convert an optional numeric amount to string."""
    return "" if n is None else str(n)

