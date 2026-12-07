import copy
import csv
import logging
import os

from django.conf import settings

from common.utilities.dates import format_eff_date_csv
from common.utilities.numbers import fmt_int, fmt_rate, parse_amt, to_int


logger = logging.getLogger(__name__)


# =========================================================
# EXPORT CONFIGURATION
# =========================================================

EXPORT_COLS = [
    "EffectiveDate",
    "StartMonths",
    "StartDays",
    "AmountFrom",
    "AmountTo",
    "InterestIndexRate",
    "InterestVarianceRate",
    "PenaltyIndexRate",
    "PenaltyVarianceRate",
]

INTEREST_VARIANCE = "0"
PENALTY_INDEX = "1%"
PENALTY_VARIANCE = "0"
DELIMITER = ","


# =========================================================
# FLAT CSV EXPORTER
# =========================================================

def export_csv(d):
    """Export sheet dictionary into the 9-column flat CSV format."""
    print("DEBUG RAW DATE:", repr(d.get("effectiveDate")))
    date = format_eff_date_csv(d.get("effectiveDate", ""))
    print("DEBUG FORMATTED DATE:", repr(date))

    tenures = sorted(
        d.get("tenures", []),
        key=lambda t: (int(float(t.get("fromMonth") or 0)), int(float(t.get("toDays") or 0))),
    )
    slabs = sorted(d.get("slabs", []), key=lambda s: (parse_amt(s.get("amtFrom")) or 0))
    rates = d.get("rates", {})
    lines = [DELIMITER.join(EXPORT_COLS)]
    for t in tenures:
        for s in slabs:
            rate = fmt_rate(rates.get(f"{t['id']}|{s['id']}", ""))
            lines.append(DELIMITER.join([
                date, str(t.get("fromMonth")), str(t.get("toDays")),
                fmt_int(s.get("amtFrom")), fmt_int(s.get("amtTo")),
                rate, INTEREST_VARIANCE, PENALTY_INDEX, PENALTY_VARIANCE,
            ]))
    return "\n".join(lines)


# =========================================================
# MATRIX CSV PARSER
# =========================================================

def parse_matrix_csv_to_dict(
    lines,
    product_slug,
    product_label,
):
    """Parse a working-draft matrix CSV into a sheet payload dictionary."""
    reader = csv.reader(lines)

    rows = list(reader)

    if not rows:
        raise ValueError(
            "Uploaded CSV file is empty."
        )

    eff_date = "06-Aug-26"

    amt_from_row = None
    amt_to_row = None
    label_row = None
    sub_row = None
    data_start_idx = None

    for idx, r in enumerate(rows):

        if not r:
            continue

        r_clean = [
            c.strip()
            for c in r
        ]

        first_col = (
            r_clean[0].lower()
            if len(r_clean) > 0
            else ""
        )

        second_col = (
            r_clean[1].lower()
            if len(r_clean) > 1
            else ""
        )

        if (
            "effective date" in first_col
            and len(r_clean) > 1
            and r_clean[1]
        ):
            eff_date = r_clean[1]

        elif "amt slab" in second_col:
            label_row = r_clean

        elif "amt from" in second_col:
            amt_from_row = r_clean

        elif "amt to" in second_col:
            amt_to_row = r_clean

        elif "product type" in second_col:
            sub_row = r_clean

        elif "tenure from month" in first_col:
            data_start_idx = idx + 1

    if (
        amt_from_row is None
        or amt_to_row is None
        or data_start_idx is None
    ):
        raise ValueError(
            "Unrecognized CSV format. "
            "Please upload either a 9-column "
            "Flat CSV or a Working Draft Matrix CSV."
        )

    sub_default = (
        "Callable"
        if (
            "callable" in product_slug.lower()
            and "non" not in product_slug.lower()
        )
        else "Non-Callable"
    )

    num_cols = max(
        len(amt_from_row),
        len(amt_to_row),
    )

    parsed_slabs = []

    for c in range(
        2,
        num_cols,
    ):

        af_val = (
            to_int(
                amt_from_row[c]
            )
            if c < len(amt_from_row)
            else None
        )

        at_val = (
            to_int(
                amt_to_row[c]
            )
            if c < len(amt_to_row)
            else None
        )

        if (
            af_val is None
            or at_val is None
        ):
            continue

        lbl_val = (
            label_row[c]
            if (
                label_row
                and c < len(label_row)
                and label_row[c]
            )
            else f"{af_val} to {at_val}"
        )

        sub_val = (
            sub_row[c]
            if (
                sub_row
                and c < len(sub_row)
                and sub_row[c]
            )
            else sub_default
        )

        if at_val <= 100000000:
            grp_id = "g1"

        elif at_val <= 500000000:
            grp_id = "g2"

        elif at_val <= 1050000000:
            grp_id = "g3"

        else:
            grp_id = "g4"

        parsed_slabs.append({
            "id": (
                f"s{len(parsed_slabs) + 1}"
            ),

            "groupId": grp_id,

            "label": lbl_val,

            "amtFrom": str(af_val),

            "amtTo": str(at_val),

            "tint": (
                len(parsed_slabs) % 2 == 1
            ),

            "sub": sub_val,
        })

    parsed_tenures = []
    rates = {}

    for row_idx in range(
        data_start_idx,
        len(rows),
    ):

        r_clean = [
            c.strip()
            for c in rows[row_idx]
        ]

        if (
            not r_clean
            or len(r_clean) < 2
        ):
            continue

        try:

            m = int(
                float(
                    r_clean[0]
                )
            )

            d = int(
                float(
                    r_clean[1]
                )
            )

        except ValueError:
            continue

        t_id = (
            f"t{len(parsed_tenures) + 1}"
        )

        parsed_tenures.append({
            "id": t_id,
            "fromMonth": m,
            "toDays": d,
        })

        for s_idx, s_obj in enumerate(
            parsed_slabs
        ):

            col_idx = (
                s_idx + 2
            )

            r_val = ""

            if col_idx < len(r_clean):

                r_val = (
                    r_clean[col_idx]
                    .rstrip("%")
                    .strip()
                )

            rates[
                f"{t_id}|{s_obj['id']}"
            ] = r_val

            rates[
                f"idx_{len(parsed_tenures) - 1}_{s_idx}"
            ] = r_val

    groups = [
        {
            "id": "g1",
            "label": "3 -10 crs",
        },
        {
            "id": "g2",
            "label": "10-50crs",
        },
        {
            "id": "g3",
            "label": "50-105crs",
        },
        {
            "id": "g4",
            "label": "Greater than 105",
        },
    ]

    return {
        "product": product_slug,
        "kind": "published",
        "effectiveDate": eff_date,
        "productLabel": product_label,
        "groups": groups,
        "slabs": parsed_slabs,
        "tenures": parsed_tenures,
        "rates": rates,
    }


# =========================================================
# FLAT/MATRIX CSV PARSER
# =========================================================

def parse_csv_to_dict(
    csv_text,
    product_slug,
    product_label,
):
    """Parse either a 9-column flat CSV or matrix CSV into a sheet payload dict."""
    lines = [
        line.strip()
        for line in csv_text.splitlines()
        if line.strip()
    ]

    if not lines:

        raise ValueError(
            "Uploaded CSV file is empty."
        )

    reader = csv.reader(lines)

    header = next(reader)

    col_map = {
        col.strip(): i
        for i, col in enumerate(header)
    }

    req_cols = [
        "EffectiveDate",
        "StartMonths",
        "StartDays",
        "AmountFrom",
        "AmountTo",
        "InterestIndexRate",
    ]

    is_flat = all(
        c in col_map
        for c in req_cols
    )

    if not is_flat:

        return parse_matrix_csv_to_dict(
            lines,
            product_slug,
            product_label,
        )

    eff_date = "06-Aug-26"

    tenure_set = set()
    slab_set = set()
    raw_rates = {}

    for row in reader:

        if (
            not row
            or len(row)
            <= max(
                col_map.values()
            )
        ):
            continue

        date_val = (
            row[
                col_map[
                    "EffectiveDate"
                ]
            ]
            .strip()
        )

        if date_val:
            eff_date = date_val

        try:

            m = int(
                float(
                    row[
                        col_map[
                            "StartMonths"
                        ]
                    ]
                )
            )

            d = int(
                float(
                    row[
                        col_map[
                            "StartDays"
                        ]
                    ]
                )
            )

        except ValueError:
            continue

        af = to_int(
            row[
                col_map[
                    "AmountFrom"
                ]
            ]
        )

        at = to_int(
            row[
                col_map[
                    "AmountTo"
                ]
            ]
        )

        if (
            af is None
            or at is None
        ):
            continue

        rate_val = (
            row[
                col_map[
                    "InterestIndexRate"
                ]
            ]
            .strip()
            .rstrip("%")
        )

        tenure_key = (
            m,
            d,
        )

        slab_key = (
            af,
            at,
        )

        tenure_set.add(
            tenure_key
        )

        slab_set.add(
            slab_key
        )

        raw_rates[
            (
                tenure_key,
                slab_key,
            )
        ] = rate_val

    sorted_tenures = sorted(
        list(tenure_set),
        key=lambda x: (
            x[0],
            x[1],
        ),
    )

    sorted_slabs = sorted(
        list(slab_set),
        key=lambda x: x[0],
    )

    groups = [
        {
            "id": "g1",
            "label": "3 -10 crs",
        },
        {
            "id": "g2",
            "label": "10-50crs",
        },
        {
            "id": "g3",
            "label": "50-105crs",
        },
        {
            "id": "g4",
            "label": "Greater than 105",
        },
    ]

    sub = (
        "Callable"
        if (
            "callable"
            in product_slug.lower()
            and "non"
            not in product_slug.lower()
        )
        else "Non-Callable"
    )

    slabs = []

    for i, (
        af,
        at,
    ) in enumerate(
        sorted_slabs
    ):

        if at <= 100000000:
            grp_id = "g1"

        elif at <= 500000000:
            grp_id = "g2"

        elif at <= 1050000000:
            grp_id = "g3"

        else:
            grp_id = "g4"

        lbl = (
            f"{af} to {at}"
        )

        if (
            af == 30000000
            and at == 32499999
        ):
            lbl = "3cr to <3.25cr"

        elif (
            af == 32500000
            and at == 34999999
        ):
            lbl = "3.25cr to <3.50cr"

        elif (
            af == 35000000
            and at == 100000000
        ):
            lbl = "3.50cr to 10cr"

        elif (
            af == 100000001
            and at == 150000000
        ):
            lbl = "Above 10cr to 15cr"

        elif (
            af == 150000001
            and at == 200000000
        ):
            lbl = "Above 15 cr to 20 cr"

        elif (
            af == 200000001
            and at == 250000000
        ):
            lbl = "Above 20 cr to 25 cr"

        elif (
            af == 250000001
            and at == 350000000
        ):
            lbl = "Above 25 cr to 35 cr"

        elif (
            af == 350000001
            and at == 500000000
        ):
            lbl = "Above 35 cr to 50 cr"

        elif (
            af == 500000001
            and at == 700000000
        ):
            lbl = "Above 50 cr to 70 cr"

        elif (
            af == 700000001
            and at == 950000000
        ):
            lbl = "Above 70 cr to 95 cr"

        elif (
            af == 950000001
            and at == 1050000000
        ):
            lbl = "Above 95 cr to 105 cr"

        elif (
            af == 1050000001
            and at == 1500000000
        ):
            lbl = "Above 105 cr to 150 cr"

        elif (
            af == 1500000001
            and at == 2000000000
        ):
            lbl = "Above 150 cr to 200 cr"

        elif af >= 2000000001:
            lbl = "Above 200 cr"

        tint = (
            i % 2 == 1
        )

        slabs.append({
            "id": f"s{i + 1}",
            "groupId": grp_id,
            "label": lbl,
            "amtFrom": str(af),
            "amtTo": str(at),
            "tint": tint,
            "sub": sub,
        })

    tenures = []

    for i, (
        m,
        d,
    ) in enumerate(
        sorted_tenures
    ):

        tenures.append({
            "id": f"t{i + 1}",
            "fromMonth": m,
            "toDays": d,
        })

    rates = {}

    for t_idx, t_key in enumerate(
        sorted_tenures
    ):

        for s_idx, s_key in enumerate(
            sorted_slabs
        ):

            r_val = raw_rates.get(
                (
                    t_key,
                    s_key,
                ),
                "",
            )

            rates[
                f"t{t_idx + 1}|s{s_idx + 1}"
            ] = r_val

            rates[
                f"idx_{t_idx}_{s_idx}"
            ] = r_val

    return {
        "product": product_slug,
        "kind": "published",
        "effectiveDate": eff_date,
        "productLabel": product_label,
        "groups": groups,
        "slabs": slabs,
        "tenures": tenures,
        "rates": rates,
    }


# =========================================================
# NOMINAL MONTHLY CSV EXPORTER
# =========================================================

def convert_to_nominal_monthly_dict(d):
    """Convert quarterly compounded rates in sheet dict to nominal monthly rates."""
    d_nom = copy.deepcopy(d)
    new_rates = {}

    old_tenures = d_nom.get("tenures", [])
    old_rates = d_nom.get("rates", {})
    slabs = d_nom.get("slabs", [])

    def to_nominal_monthly(r):
        if not r:
            return ""
        try:
            num = float(str(r).replace("%", "").strip())
            if num <= 0:
                return str(r)
            monthly = 12 * ((1 + num / 400.0) ** (1.0 / 3.0) - 1.0) * 100.0
            return f"{monthly:.2f}"
        except (ValueError, TypeError):
            return str(r)

    # Exact same tenures as shown in UI
    for t_idx, t in enumerate(old_tenures):
        for s_idx, s in enumerate(slabs):
            v = old_rates.get(f"idx_{t_idx}_{s_idx}") or old_rates.get(f"{t['id']}|{s['id']}", "")
            nom_v = to_nominal_monthly(v)
            new_rates[f"{t['id']}|{s['id']}"] = nom_v
            new_rates[f"idx_{t_idx}_{s_idx}"] = nom_v

    d_nom["rates"] = new_rates
    d_nom["effectiveDate"] = format_eff_date_csv(d.get("effectiveDate", ""))
    return d_nom


def export_nominal_csv(d):
    """Export nominal monthly rates into the 9-column flat CSV format."""
    d_nom = convert_to_nominal_monthly_dict(d)
    return export_csv(d_nom)


# =========================================================
# LOCAL SERVER EXPORT
# =========================================================

def save_csvs_to_server_dir(files, clean_label, date_part):
    """Save CSV files to SERVER_EXPORT_DIR, removing same-day files for the same product."""
    server_export_dir = getattr(settings, "SERVER_EXPORT_DIR", "/Input")

    try:
        os.makedirs(
            server_export_dir,
            exist_ok=True,
        )

        # Delete ONLY same-day old files for THIS specific product (prevents replacing other products)
        for existing_file in os.listdir(server_export_dir):
            is_same_product = (
                existing_file.startswith(f"{clean_label}_rates_")
                or existing_file.startswith(f"{clean_label}_Nominal_Monthly_Rates_")
            )
            if is_same_product and f"_{date_part}_" in existing_file:
                old_file_path = os.path.join(server_export_dir, existing_file)
                if os.path.isfile(old_file_path):
                    os.remove(old_file_path)
                    print(f"[REPLACE SUCCESS] Removed same-day old file: {existing_file}")

        for filename, content in files:
            file_path = os.path.join(server_export_dir, filename)
            with open(file_path, "w", encoding="utf-8") as f:
                f.write(content)

        if len(files) >= 2:
            print(f"[LOCAL EXPORT SUCCESS] Saved latest {files[0][0]} & {files[1][0]} to {server_export_dir}")

    except Exception as exc:
        print(f"[LOCAL EXPORT ERROR] Local file replace failed: {exc}")

