from __future__ import annotations

from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .engine import (
    BANK_GROUPS,
    BANK_ORDER,
    CSV_FIELDS,
    DISPLAY_NAMES,
    RESULT_FILE,
    SAVINGS_SLABS,
    SavingsRateRow,
)


def fmt_date(iso: str) -> str:
    try:
        return datetime.strptime(iso, "%Y-%m-%d").strftime("%d-%b-%y")
    except ValueError:
        return iso or "-"


def build_workbook(all_data: dict[str, list[SavingsRateRow]], status: dict[str, dict]) -> Path:
    """Build AU_Savings_Rate_Comparison.xlsx matching the Savings Account template."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Savings Comparison"

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)

    purple_fill = PatternFill("solid", fgColor="5B1858")
    white_fill = PatternFill("solid", fgColor="FFFFFF")
    eff_fill = PatternFill("solid", fgColor="F1F5F9")

    green_font = Font(size=10, bold=True, color="008000")   # lower than AU
    red_font = Font(size=10, bold=True, color="FF0000")     # higher than AU
    black_font = Font(size=10, bold=False, color="000000")  # equal or N/A
    au_font = Font(size=10, bold=True, color="000000")

    total_cols = 1 + len(BANK_ORDER)  # Balance Slab + 17 banks (AU BANK last)

    # Row 1: Title banner
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    t_cell = ws.cell(1, 1, "Savings Account Interest Rate")
    t_cell.fill = purple_fill
    t_cell.font = Font(size=12, bold=True, color="FFFFFF")
    t_cell.alignment = center
    ws.row_dimensions[1].height = 24

    # Row 2 & 3: Balance Slab + Group Headers + Bank Names
    ws.merge_cells(start_row=2, start_column=1, end_row=3, end_column=1)
    h_slab = ws.cell(2, 1, "Balance Slab")
    h_slab.fill = purple_fill
    h_slab.font = Font(size=10, bold=True, color="FFFFFF")
    h_slab.alignment = center
    for r in (2, 3):
        ws.cell(r, 1).border = border

    col_cursor = 2
    bank_col_map: dict[str, int] = {}
    for group_name, hex_color, banks in BANK_GROUPS:
        fill = PatternFill("solid", fgColor=hex_color)
        is_au_group = banks == ["AU"]
        font_color = "FFFFFF" if is_au_group else "000000"
        start_c = col_cursor
        end_c = col_cursor + len(banks) - 1

        if is_au_group:
            ws.merge_cells(start_row=2, start_column=start_c, end_row=3, end_column=end_c)
            c = ws.cell(2, start_c, DISPLAY_NAMES["AU"])
            c.fill = fill
            c.font = Font(size=10, bold=True, color="FFFFFF")
            c.alignment = center
            ws.cell(2, start_c).border = border
            ws.cell(3, start_c).border = border
            bank_col_map["AU"] = start_c
        else:
            if end_c > start_c:
                ws.merge_cells(start_row=2, start_column=start_c, end_row=2, end_column=end_c)
            for c_i in range(start_c, end_c + 1):
                g_cell = ws.cell(2, c_i)
                if c_i == start_c:
                    g_cell.value = group_name
                g_cell.fill = fill
                g_cell.font = Font(size=10, bold=True, color=font_color)
                g_cell.alignment = center
                g_cell.border = border

            for offset, bank in enumerate(banks):
                c_i = start_c + offset
                b_cell = ws.cell(3, c_i, DISPLAY_NAMES[bank])
                b_cell.fill = fill
                b_cell.font = Font(size=10, bold=True, color="000000")
                b_cell.alignment = center
                b_cell.border = border
                bank_col_map[bank] = c_i

        col_cursor = end_c + 1

    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 20

    # Build lookup: bank -> {slab_label: rate}
    lookup: dict[str, dict[str, float]] = {}
    eff_dates: dict[str, str] = {}
    for bank in BANK_ORDER:
        b_rows = all_data.get(bank, [])
        lookup[bank] = {r.AmountSlab: r.Rate for r in b_rows}
        eff_dates[bank] = fmt_date(b_rows[0].EffectiveDate) if b_rows else "-"

    # Data rows (29 Balance Slabs)
    row_cursor = 4
    for slab_label, _, _ in SAVINGS_SLABS:
        c0 = ws.cell(row_cursor, 1, slab_label)
        c0.font = Font(size=10, bold=False, color="000000")
        c0.alignment = left_align
        c0.fill = white_fill
        c0.border = border

        au_rate = lookup.get("AU", {}).get(slab_label)

        for bank in BANK_ORDER:
            col_idx = bank_col_map[bank]
            rate = lookup.get(bank, {}).get(slab_label)
            cell = ws.cell(row_cursor, col_idx)
            cell.fill = white_fill
            cell.border = border
            cell.alignment = center
            if rate is None:
                cell.value = "-"
                cell.font = black_font
            else:
                cell.value = rate / 100.0
                cell.number_format = "0.00%"
                if bank == "AU":
                    cell.font = au_font
                elif au_rate is None:
                    cell.font = black_font
                elif rate < au_rate:
                    cell.font = green_font
                elif rate > au_rate:
                    cell.font = red_font
                else:
                    cell.font = black_font
        ws.row_dimensions[row_cursor].height = 18
        row_cursor += 1

    # Effective Date row
    eff_lbl = ws.cell(row_cursor, 1, "Effective Date →")
    eff_lbl.font = Font(size=10, bold=True, color="334155")
    eff_lbl.alignment = left_align
    eff_lbl.fill = eff_fill
    eff_lbl.border = border
    for bank in BANK_ORDER:
        c = ws.cell(row_cursor, bank_col_map[bank], eff_dates.get(bank, "-"))
        c.font = Font(size=9, bold=True, color="334155")
        c.alignment = center
        c.fill = eff_fill
        c.border = border
    ws.row_dimensions[row_cursor].height = 18

    # Legend
    legend_r = row_cursor + 2
    ws.cell(legend_r, 1, "Colour logic vs AU BANK:").font = Font(size=10, bold=True)
    c_g = ws.cell(legend_r + 1, 1, "Green = Bank rate lower than AU BANK")
    c_g.font = green_font
    c_r = ws.cell(legend_r + 2, 1, "Red = Bank rate higher than AU BANK")
    c_r.font = red_font
    c_b = ws.cell(legend_r + 3, 1, "Black = Equal to AU BANK / '-' = Not Applicable")
    c_b.font = black_font

    ws.column_dimensions["A"].width = 30
    for col_idx in range(2, total_cols + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 11
    ws.freeze_panes = "B4"

    # Sheet 2: Source audit
    src = wb.create_sheet("Source Files")
    src.append(CSV_FIELDS + ["Status"])
    for cell in src[1]:
        cell.fill = purple_fill
        cell.font = Font(bold=True, color="FFFFFF")
    for bank in BANK_ORDER:
        st = status.get(bank, {}).get("status", "MISSING")
        for r in all_data.get(bank, []):
            src.append([getattr(r, f) for f in CSV_FIELDS] + [st])
    for col_idx in range(1, len(CSV_FIELDS) + 2):
        src.column_dimensions[get_column_letter(col_idx)].width = 20

    try:
        wb.save(RESULT_FILE)
        return RESULT_FILE
    except PermissionError:
        alt = RESULT_FILE.with_name(f"{RESULT_FILE.stem}_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
        wb.save(alt)
        return alt

