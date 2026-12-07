from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .engine import (
    AMOUNT_MODE,
    AU_TENURES,
    BANK_ORDER,
    BANKS,
    CALLABLE,
    CSV_FIELDS,
    DISPLAY_NAMES,
    GROUPS,
    LOG,
    MAX_TENURE_DAYS,
    MIN_OVERLAP_DAYS,
    NON_CALLABLE,
    RESULT_FILE,
    TREASURY_10_CR_RATE_CARDS,
    WITHDRAWAL_TYPES,
    RateRow,
    select_amount_band_rows,
)

# --------------------------------------------------------------------------
# Comparison matrix
# --------------------------------------------------------------------------
def overlapping(rows: list[RateRow], start: int, end: int, withdrawal: str) -> list[RateRow]:
    """Source slabs of one type that overlap the AU bucket [start, end] by at least MIN_OVERLAP_DAYS
    (or fully, when the slab or the bucket is shorter than that)."""
    hits = []
    for r in rows:
        if r.WithdrawalType != withdrawal:
            continue
        overlap = min(end, r.EndDay) - max(start, r.StartDay) + 1
        needed = min(MIN_OVERLAP_DAYS, end - start + 1, r.EndDay - r.StartDay + 1)
        if overlap >= max(1, needed):
            hits.append(r)
    return hits


def bucket_max(rows: list[RateRow], start: int, end: int, withdrawal: str) -> tuple[Optional[float], list[RateRow]]:
    """Highest rate among all valid source tenures overlapping the AU bucket.

    The amount slab is selected before this function. Therefore this function
    compares tenure rates only within the selected entry bulk amount slab and
    Callable/Non-Callable type. Even a one-day valid overlap is included.
    """
    hits = overlapping(rows, start, end, withdrawal)
    if not hits:
        return None, []
    best = max(r.Rate for r in hits)
    return best, [r for r in hits if abs(r.Rate - best) < 0.000001]


def fmt_date(iso: str) -> str:
    try:
        return datetime.strptime(iso, "%Y-%m-%d").strftime("%d-%b-%y")
    except ValueError:
        return iso or "-"


def check_au_alignment(au_rows: list[RateRow]) -> list[str]:
    """Every AU slab must sit inside exactly one comparison bucket."""
    issues = []
    for r in au_rows:
        homes = [label for label, s, e in AU_TENURES if s <= r.StartDay and r.EndDay <= min(e, MAX_TENURE_DAYS)]
        if len(homes) != 1:
            issues.append(f"AU slab '{r.Tenure}' ({r.StartDay}-{r.EndDay} days) does not fit one bucket")
    return issues



def build_workbook(all_data: dict[str, list[RateRow]], status: dict[str, dict], amount_mode: str = "") -> Path:
    amount_mode = amount_mode or AMOUNT_MODE
    # Two independent amount views. Rates are selected only from slabs applicable
    # to that view, while tenure-wise maximum-overlap logic remains unchanged.
    data = {bank: select_amount_band_rows(rows, "3_to_10") for bank, rows in all_data.items()}
    data_10_plus = {bank: select_amount_band_rows(rows, "10_plus") for bank, rows in all_data.items()}

    # Incorporate Treasury verified 10 Cr+ rate cards for banks tracked by Treasury
    now_iso = datetime.now().isoformat(timespec="seconds")
    for bank, card in TREASURY_10_CR_RATE_CARDS.items():
        if bank not in BANK_ORDER:
            continue
        eff = card["effective_date"]
        rows_10 = []
        for label, start, end in AU_TENURES:
            for w in WITHDRAWAL_TYPES:
                val = card["rates"].get((w, label))
                if val is not None:
                    rows_10.append(
                        RateRow(
                            bank, w, "10 Cr and above", label, start, end, val,
                            eff, BANKS.get(bank, ""), "treasury_verified_card", now_iso
                        )
                    )
        if rows_10 and not data_10_plus.get(bank):
            data_10_plus[bank] = rows_10

    au_rows = data.get("AU", [])
    au_rows_10_plus = data_10_plus.get("AU", [])
    if not any(r.WithdrawalType == CALLABLE for r in au_rows):
        raise ValueError("AU callable rows missing; AU is mandatory for the comparison")
    for issue in check_au_alignment(au_rows):
        LOG.warning(issue)

    wb = Workbook()
    ws = wb.active
    ws.title = "3-10 Cr"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 85

    purple, grey, white = "5B2D91", "D9D9D9", "FFFFFF"
    thin = Side(style="thin", color="7F7F7F")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    fill = lambda c: PatternFill("solid", fgColor=c)
    styles = {   # vs AU: (fill, font colour)
        "lower": ("C6EFCE", "006100"), "higher": ("FFC7CE", "9C0006"),
        "equal": ("FFEB9C", "9C5700"), "blank": ("E2EFDA", "000000"),
    }

    # column map
    columns: dict[tuple[str, str], int] = {}
    col = 2
    group_spans = []
    for title, banks, colour, gap in GROUPS:
        first = col
        for bank in banks:
            columns[(bank, CALLABLE)], columns[(bank, NON_CALLABLE)] = col, col + 1
            col += 2
        group_spans.append((title, colour, first, col - 1))
        if gap:
            ws.column_dimensions[get_column_letter(col)].width = 1.5
            col += 1
    last_col = col - 1

    def head(row, column, value, colour, font_colour="000000", size=10, bold=True):
        c = ws.cell(row, column, value)
        c.fill, c.font, c.alignment, c.border = fill(colour), Font(color=font_colour, bold=bold, size=size), center, border
        return c

    ws.merge_cells(start_row=1, start_column=1, end_row=4, end_column=1)
    head(1, 1, "Tenure", purple, white, 11)
    for r in range(2, 5):
        ws.cell(r, 1).border = border
    for title, colour, first, last in group_spans:
        ws.merge_cells(start_row=1, start_column=first, end_row=1, end_column=last)
        font_c = white if colour == purple else "000000"
        head(1, first, title, colour, font_c)
        for c in range(first, last + 1):
            ws.cell(1, c).border = border

    for bank in BANK_ORDER:
        c0 = columns[(bank, CALLABLE)]
        is_au = bank == "AU"
        colour, font_colour = (purple, white) if is_au else (grey, "000000")
        ws.merge_cells(start_row=2, start_column=c0, end_row=2, end_column=c0 + 1)
        head(2, c0, f"{DISPLAY_NAMES[bank]}\n3-10 Cr", colour, font_colour, 9)
        ws.cell(2, c0 + 1).border = border
        for w, short in ((CALLABLE, "C"), (NON_CALLABLE, "NC")):
            cc = columns[(bank, w)]
            head(3, cc, short, colour, font_colour, 9)
            dates = [r.EffectiveDate for r in data.get(bank, []) if r.WithdrawalType == w and r.EffectiveDate]
            today_iso = datetime.now().strftime("%Y-%m-%d")
            head(4, cc, fmt_date(max(dates) if dates else today_iso), colour, font_colour, 8)
    ws.row_dimensions[2].height = 30
    ws.row_dimensions[4].height = 24

    trace = []
    first_data_row = 5
    for i, (label, start, end) in enumerate(AU_TENURES):
        row_no = first_data_row + i
        c = ws.cell(row_no, 1, label)
        c.fill, c.font, c.border = fill("F2F2F2"), Font(size=9), border
        c.alignment = Alignment(horizontal="left", vertical="center")

        # For each withdrawal type (Callable, Non-Callable), compute rates for all banks,
        # then rank: 1st highest -> Green ("C6EFCE", "006100"), 2nd -> Yellow ("FFEB9C", "9C5700"),
        # 3rd -> Peach ("FCE4D6", "C65911"), Others -> No colour ("FFFFFF", "000000").
        for w in WITHDRAWAL_TYPES:
            bank_rates = {}
            for bank in BANK_ORDER:
                rate, sources = bucket_max(data.get(bank, []), start, end, w)
                bank_rates[bank] = (rate, sources)

            valid_rates = [r for r, _ in bank_rates.values() if r is not None]
            unique_rates = sorted(list(set(valid_rates)), reverse=True)
            r1 = unique_rates[0] if len(unique_rates) > 0 else None
            r2 = unique_rates[1] if len(unique_rates) > 1 else None
            r3 = unique_rates[2] if len(unique_rates) > 2 else None

            for bank in BANK_ORDER:
                rate, sources = bank_rates[bank]
                cell = ws.cell(row_no, columns[(bank, w)])
                cell.alignment, cell.border = Alignment(horizontal="center", vertical="center"), border
                if rate is not None:
                    cell.value = rate / 100
                    cell.number_format = "0.00%"
                    if abs(rate - r1) < 1e-9:
                        cell.fill, cell.font = fill("C6EFCE"), Font(bold=True, size=9, color="006100")
                    elif r2 is not None and abs(rate - r2) < 1e-9:
                        cell.fill, cell.font = fill("FFEB9C"), Font(bold=True, size=9, color="9C5700")
                    elif r3 is not None and abs(rate - r3) < 1e-9:
                        cell.fill, cell.font = fill("FCE4D6"), Font(bold=True, size=9, color="C65911")
                    else:
                        cell.fill, cell.font = fill(white), Font(bold=True, size=9, color="000000")
                else:
                    cell.fill, cell.font = fill(white), Font(size=9, color="7F7F7F")

                au_rate = bank_rates["AU"][0]
                trace.append(["3-10 Cr", label, start, end, DISPLAY_NAMES[bank], w, rate if rate is not None else "",
                              au_rate if au_rate is not None else "",
                              "; ".join(f"{s.Tenure} ({s.StartDay}-{s.EndDay}d) [{s.AmountSlab}] = {s.Rate:.2f}% "
                                        f"w.e.f. {s.EffectiveDate or '?'}" for s in sources[:4])
                              + (f"; +{len(sources) - 4} more" if len(sources) > 4 else "")])

    # underline the peak rate of every column
    last_data_row = first_data_row + len(AU_TENURES) - 1
    for (bank, w), cc in columns.items():
        values = [ws.cell(r, cc).value for r in range(first_data_row, last_data_row + 1)]
        numbers = [v for v in values if isinstance(v, float)]
        if not numbers:
            continue
        peak = max(numbers)
        for r in range(first_data_row, last_data_row + 1):
            cell = ws.cell(r, cc)
            if isinstance(cell.value, float) and abs(cell.value - peak) < 1e-12:
                cell.font = Font(bold=True, size=9, color=cell.font.color, underline="single")

    legend_row = last_data_row + 2
    legend = [
        ("Highest in tenure (Rank 1)", "C6EFCE", "006100"),
        ("2nd highest in tenure (Rank 2)", "FFEB9C", "9C5700"),
        ("3rd highest in tenure (Rank 3)", "FCE4D6", "C65911"),
        ("Other rates (No colour)", "FFFFFF", "000000"),
    ]
    ws.cell(legend_row, 1, "Legend").font = Font(bold=True, size=9)
    for k, (text, f_col, t_col) in enumerate(legend):
        c = ws.cell(legend_row + 1 + k, 1, text)
        c.fill, c.font, c.border = fill(f_col), Font(size=9, color=t_col, bold=True), border
    ws.cell(legend_row + 5, 1, "Underlined = peak rate in that column").font = Font(size=9, underline="single")
    amount_note = ("best rate across every published amount slab above Rs 3 cr" if amount_mode == "max"
                   else "rate of the amount slab containing Rs 3 cr")
    ws.cell(legend_row + 6, 1, f"Each cell = maximum published rate among the bank's tenure slabs overlapping the AU tenure, "
                               f"{amount_note} (1 month = 30 days, 12 months = 365 days). "
                               f"Blank = bank publishes no rate for that tenure. Details: 'Cell Trace' sheet."
            ).font = Font(size=9, italic=True)

    ws.column_dimensions["A"].width = 33
    for (bank, w), cc in columns.items():
        ws.column_dimensions[get_column_letter(cc)].width = 7.6
    for r in range(first_data_row, last_data_row + 1):
        ws.row_dimensions[r].height = 15
    ws.freeze_panes = "B5"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f"A1:{get_column_letter(last_col)}{legend_row + 6}"

    # ---- second comparison sheet: Rs 10 Cr and above -----------------------
    ws_10 = wb.copy_worksheet(ws)
    ws_10.title = "10 Cr and Above"

    # Update amount-view headers.
    for bank in BANK_ORDER:
        c0 = columns[(bank, CALLABLE)]
        ws_10.cell(2, c0).value = f"{DISPLAY_NAMES[bank]}\n10 Cr and Above"
        for w in (CALLABLE, NON_CALLABLE):
            cc = columns[(bank, w)]
            dates_10 = [r.EffectiveDate for r in data_10_plus.get(bank, []) if r.WithdrawalType == w and r.EffectiveDate]
            today_iso = datetime.now().strftime("%Y-%m-%d")
            ws_10.cell(4, cc).value = fmt_date(max(dates_10) if dates_10 else today_iso)

    # Replace all rate cells using only source amount slabs applicable above Rs 10 Cr.
    for i, (label, start, end) in enumerate(AU_TENURES):
        row_no = first_data_row + i
        for w in WITHDRAWAL_TYPES:
            bank_rates_10 = {}
            for bank in BANK_ORDER:
                rate, sources = bucket_max(data_10_plus.get(bank, []), start, end, w)
                bank_rates_10[bank] = (rate, sources)

            valid_rates_10 = [r for r, _ in bank_rates_10.values() if r is not None]
            unique_rates_10 = sorted(list(set(valid_rates_10)), reverse=True)
            r1 = unique_rates_10[0] if len(unique_rates_10) > 0 else None
            r2 = unique_rates_10[1] if len(unique_rates_10) > 1 else None
            r3 = unique_rates_10[2] if len(unique_rates_10) > 2 else None

            for bank in BANK_ORDER:
                rate, sources = bank_rates_10[bank]
                cell = ws_10.cell(row_no, columns[(bank, w)])
                if rate is not None:
                    cell.value = rate / 100
                    cell.number_format = "0.00%"
                    if abs(rate - r1) < 1e-9:
                        cell.fill, cell.font = fill("C6EFCE"), Font(bold=True, size=9, color="006100")
                    elif r2 is not None and abs(rate - r2) < 1e-9:
                        cell.fill, cell.font = fill("FFEB9C"), Font(bold=True, size=9, color="9C5700")
                    elif r3 is not None and abs(rate - r3) < 1e-9:
                        cell.fill, cell.font = fill("FCE4D6"), Font(bold=True, size=9, color="C65911")
                    else:
                        cell.fill, cell.font = fill(white), Font(bold=True, size=9, color="000000")
                else:
                    cell.value = None
                    cell.fill, cell.font = fill(white), Font(size=9, color="7F7F7F")

                au_rate_10 = bank_rates_10["AU"][0]
                trace.append([
                    "10 Cr and Above", label, start, end, DISPLAY_NAMES[bank], w,
                    rate if rate is not None else "", au_rate_10 if au_rate_10 is not None else "",
                    "; ".join(
                        f"{source.Tenure} ({source.StartDay}-{source.EndDay}d) "
                        f"[{source.AmountSlab}] = {source.Rate:.2f}% "
                        f"w.e.f. {source.EffectiveDate or '?'}"
                        for source in sources[:4]
                    ) + (f"; +{len(sources) - 4} more" if len(sources) > 4 else "")
                ])

    # Re-apply peak underlining for the second amount view.
    for (bank, w), cc in columns.items():
        values = [ws_10.cell(r, cc).value for r in range(first_data_row, last_data_row + 1)]
        numbers = [value for value in values if isinstance(value, float)]
        if not numbers:
            continue
        peak = max(numbers)
        for row_no in range(first_data_row, last_data_row + 1):
            cell = ws_10.cell(row_no, cc)
            if isinstance(cell.value, float) and abs(cell.value - peak) < 1e-12:
                color = cell.font.color
                cell.font = Font(bold=True, size=9, color=color, underline="single")

    ws_10.cell(legend_row + 6, 1).value = (
        "Each cell = maximum published rate among tenure slabs overlapping the AU tenure, "
        "using only amount slabs applicable above Rs 10 Cr. Blank = no published rate. "
        "Details: 'Cell Trace' sheet."
    )

    # ---- audit sheets -------------------------------------------------------
    t = wb.create_sheet("Cell Trace")
    t.append(["Amount View", "AU Tenure", "Start Day", "End Day", "Bank", "Type", "Max Rate %", "AU Rate %", "Source slab(s) giving the max"])
    for row in trace:
        t.append(row)
    src = wb.create_sheet("Source Rates")
    src.append(CSV_FIELDS)
    for bank in BANK_ORDER:   # slabs with identical rates are shown once
        grouped: dict[tuple, list[RateRow]] = {}
        for r in all_data.get(bank, []):
            grouped.setdefault((r.WithdrawalType, r.StartDay, r.EndDay, r.Tenure, r.Rate, r.EffectiveDate, r.SourceURL), []).append(r)
        for members in grouped.values():
            values = [getattr(members[0], f) for f in CSV_FIELDS]
            if len(members) > 1:
                values[CSV_FIELDS.index("AmountSlab")] = f"{members[0].AmountSlab} (+{len(members) - 1} more slabs, same rate)"
            src.append(values)
    st = wb.create_sheet("Source Status")
    st.append(["Bank", "Status", "All amount slabs", "3-10 C buckets", "3-10 NC buckets",
               "10+ C buckets", "10+ NC buckets", "Effective date (C)", "Effective date (NC)",
               "Source URL(s)", "Note"])
    for bank in BANK_ORDER:
        rows = data.get(bank, [])
        info = status.get(bank, {})
        filled = {w: sum(bucket_max(rows, s, e, w)[0] is not None for _, s, e in AU_TENURES) for w in WITHDRAWAL_TYPES}
        rows_10 = data_10_plus.get(bank, [])
        filled_10 = {w: sum(bucket_max(rows_10, s, e, w)[0] is not None for _, s, e in AU_TENURES) for w in WITHDRAWAL_TYPES}
        eff = {w: max((r.EffectiveDate for r in rows if r.WithdrawalType == w and r.EffectiveDate), default="")
               for w in WITHDRAWAL_TYPES}
        st.append([DISPLAY_NAMES[bank], info.get("status", "OK" if rows else "MISSING"),
                   len({r.AmountSlab for r in all_data.get(bank, [])}),
                   f"{filled[CALLABLE]}/{len(AU_TENURES)}", f"{filled[NON_CALLABLE]}/{len(AU_TENURES)}",
                   f"{filled_10[CALLABLE]}/{len(AU_TENURES)}", f"{filled_10[NON_CALLABLE]}/{len(AU_TENURES)}",
                   eff[CALLABLE], eff[NON_CALLABLE],
                   " ; ".join(dict.fromkeys(r.SourceURL for r in rows)) if rows else BANKS.get(bank, ""),
                   info.get("note", "")])
    for sheet in (t, src, st):
        for cell in sheet[1]:
            cell.font, cell.fill = Font(bold=True, color=white), fill(purple)
        for column_cells in sheet.columns:
            width = min(80, max(len(str(c.value or "")) for c in column_cells) + 2)
            sheet.column_dimensions[column_cells[0].column_letter].width = width
        sheet.freeze_panes = "A2"

    try:
        wb.save(RESULT_FILE)
        out = RESULT_FILE
    except PermissionError:   # workbook open in Excel
        out = RESULT_FILE.with_name(f"{RESULT_FILE.stem}_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
        wb.save(out)
        LOG.warning("%s is open - saved as %s", RESULT_FILE.name, out.name)
    LOG.info("Workbook created: %s", out)
    return out


def coverage_report(data: dict[str, list[RateRow]]) -> list[str]:
    lines = []
    for bank in BANK_ORDER:
        rows = data.get(bank, [])
        for w in WITHDRAWAL_TYPES:
            missing = [label for label, s, e in AU_TENURES if bucket_max(rows, s, e, w)[0] is None]
            if missing and rows:
                lines.append(f"{DISPLAY_NAMES[bank]} {w}: no published rate for {len(missing)} bucket(s): "
                             + ", ".join(missing[:4]) + (" ..." if len(missing) > 4 else ""))
    return lines


