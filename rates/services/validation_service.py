from common.utilities.numbers import parse_amt


def validate_dict(d):
    """Validate slab boundaries, tenure ordering, and rate cell values."""
    errors = []

    slabs = d.get(
        "slabs",
        [],
    )

    if slabs:

        f_first = parse_amt(
            slabs[0].get(
                "amtFrom"
            )
        )

        if (
            f_first is not None
            and f_first != 30000000
        ):
            errors.append(
                "First slab Amt From must be "
                "fixed to 3 Cr (3,00,00,000)."
            )

        t_last = parse_amt(
            slabs[-1].get(
                "amtTo"
            )
        )

        if (
            t_last is not None
            and t_last != 99999999999
        ):
            errors.append(
                "Last slab Amt To must be fixed "
                "to 99,99,99,99,999."
            )

    intervals = []

    for s in slabs:

        label = (
            s.get("label")
            or "(unnamed)"
        )

        f = parse_amt(
            s.get("amtFrom")
        )

        t = parse_amt(
            s.get("amtTo")
        )

        if (
            f is None
            or t is None
        ):
            errors.append(
                f'Slab "{label}" is missing an amount.'
            )

        elif f < 30000000:

            errors.append(
                f'Slab "{label}": '
                "Amt From cannot be below "
                "3 Cr (3,00,00,000)."
            )

        elif t > 99999999999:

            errors.append(
                f'Slab "{label}": '
                "Amt To cannot exceed "
                "99,99,99,99,999."
            )

        elif f > t:

            errors.append(
                f'Slab "{label}": '
                "Amt From is greater than Amt To."
            )

        else:

            intervals.append(
                (f, t, label)
            )

    intervals.sort(
        key=lambda x: x[0]
    )

    for i in range(
        1,
        len(intervals),
    ):

        if (
            intervals[i][0]
            <= intervals[i - 1][1]
        ):
            errors.append(
                f'Amounts overlap: '
                f'"{intervals[i - 1][2]}" and '
                f'"{intervals[i][2]}" '
                "cover the same range."
            )

    tens = d.get(
        "tenures",
        [],
    )

    for i, t in enumerate(tens):

        am = int(
            t.get("fromMonth")
            or 0
        )

        ad = int(
            t.get("toDays")
            or 0
        )

        if (
            am == 0
            and ad < 7
        ):
            errors.append(
                f"Tenure row {i + 1} "
                f"({am}m {ad}d): "
                "Duration cannot be below 7 days."
            )

        elif (
            am > 120
            or (
                am == 120
                and ad > 0
            )
        ):
            errors.append(
                f"Tenure row {i + 1} "
                f"({am}m {ad}d): "
                "Duration cannot exceed 120 months."
            )

    for i in range(
        1,
        len(tens),
    ):

        a = tens[i - 1]
        b = tens[i]

        am = int(
            a.get("fromMonth")
            or 0
        )

        ad = int(
            a.get("toDays")
            or 0
        )

        bm = int(
            b.get("fromMonth")
            or 0
        )

        bd = int(
            b.get("toDays")
            or 0
        )

        if not (
            bm > am
            or (
                bm == am
                and bd > ad
            )
        ):

            errors.append(
                f"Tenure not ascending: "
                f"{bm}m {bd}d must come "
                f"after {am}m {ad}d."
            )

    rates = d.get(
        "rates",
        {},
    )

    for key, val in rates.items():

        if val in ("", None):
            continue

        try:
            r_float = float(val)

        except ValueError:

            errors.append(
                f'Rate "{val}" is not a valid number.'
            )

            continue

        if (
            r_float < 2
            or r_float > 10
        ):
            errors.append(
                f'Rate "{val}%" must be '
                "between 2% and 10%."
            )

        if "." in str(val):

            decimals = (
                str(val)
                .split(
                    ".",
                    1,
                )[1]
            )

            if len(decimals) > 3:

                errors.append(
                    f'Rate "{val}%" must have '
                    "at most 3 decimal places."
                )

    return errors

