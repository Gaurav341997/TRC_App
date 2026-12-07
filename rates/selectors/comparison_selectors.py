from datetime import datetime
from pathlib import Path

from django.conf import settings
from django.utils import timezone
from openpyxl import load_workbook

from common.utilities.excel import (
    format_retail_excel_value,
    remove_dashboard_note_rows,
    to_numeric_rate,
    trim_excel_matrix,
)


NRE_NRO_WORKBOOK_NAME = "AU_NRE_NRO_Rate_Comparison.xlsx"

NRE_NRO_SHEET_CONFIG = [
    {
        "key": "comparison",
        "label": "NRE/NRO Comparison",
        "sheet_name": "NRE NRO Comparison",
    },
    {
        "key": "peak_rates",
        "label": "Peak Rates",
        "sheet_name": "NRE NRO Peak Rates",
    },
]

BULK_WORKBOOK_NAME = "AU_Bulk_TD_Rate_Comparison.xlsx"

BULK_SHEET_CONFIG = [
    {
        "key": "three_to_ten",
        "label": "3 Cr to 10 Cr",
        "sheet_name": "3-10 Cr",
    },
    {
        "key": "ten_and_above",
        "label": "10 Cr and Above",
        "sheet_name": "10 Cr and Above",
    },
]

RETAIL_WORKBOOK_NAME = "AU_FD_Rate_Comparison.xlsx"

RETAIL_SHEET_CONFIG = [
    {
        "key": "regular",
        "label": "Regular Comparison",
        "sheet_name": "Regular Comparison",
    },
    {
        "key": "senior",
        "label": "Senior Citizen Comparison",
        "sheet_name": "Senior Citizen Comparison",
    },
    {
        "key": "regular_peak",
        "label": "Regular Peak Rates",
        "sheet_name": "Regular Peak Rates",
    },
    {
        "key": "senior_peak",
        "label": "Senior Peak Rates",
        "sheet_name": "Senior Peak Rates",
    },
]

SUMMARY_WORKBOOK_NAME = "AU_Summary_Rate_Comparison.xlsx"

SAVINGS_WORKBOOK_NAME = "AU_Savings_Rate_Comparison.xlsx"

SAVINGS_SHEET_CONFIG = [
    {
        "key": "savings",
        "label": "Savings Account Interest Rate",
        "sheet_name": "Savings Comparison",
    },
]


def _comparison_workbook_path(filename):
    return (
        Path(settings.BASE_DIR)
        / "rates"
        / "comparison_engine"
        / filename
    )


def get_retail_workbook_path():
    """Return the absolute path of the generated Retail workbook."""
    return _comparison_workbook_path(RETAIL_WORKBOOK_NAME)


def get_bulk_workbook_path():
    """Return the absolute path of the generated Bulk workbook."""
    return _comparison_workbook_path(BULK_WORKBOOK_NAME)


def get_nre_nro_workbook_path():
    """Return the absolute path of the generated NRE/NRO workbook."""
    return _comparison_workbook_path(NRE_NRO_WORKBOOK_NAME)


def get_summary_workbook_path():
    """Return the absolute path of the generated Summary workbook."""
    return _comparison_workbook_path(SUMMARY_WORKBOOK_NAME)


def get_savings_workbook_path():
    """Return the absolute path of the generated Savings Account workbook."""
    return _comparison_workbook_path(SAVINGS_WORKBOOK_NAME)


def build_comparison_sheet_data(
    worksheet,
    header_row_count=2,
    stop_markers=None,
    au_col_idx=1,
):
    """Parse worksheet rows and prepare display-ready JSON structure."""
    raw_matrix = [list(row) for row in worksheet.iter_rows(values_only=True)]

    # Strip empty rows and trailing empty columns
    clean_matrix = trim_excel_matrix(raw_matrix)

    # Strip footer notes and legend blocks
    clean_matrix = remove_dashboard_note_rows(
        clean_matrix,
        stop_markers=stop_markers,
    )

    if not clean_matrix:
        return {
            "rows": [],
            "row_count": 0,
            "column_count": 0,
        }

    row_count = len(clean_matrix)
    column_count = max(len(row) for row in clean_matrix)

    processed_rows = []

    for row_idx, row in enumerate(clean_matrix):
        processed_cells = []
        is_header = row_idx < header_row_count

        au_rate_value = None
        if not is_header and len(row) > au_col_idx:
            au_rate_value = to_numeric_rate(row[au_col_idx])

        for col_idx in range(column_count):
            raw_value = row[col_idx] if col_idx < len(row) else None

            display_value = format_retail_excel_value(
                raw_value,
                row_idx,
                col_idx,
            )

            cell_data = {
                "value": display_value,
                "is_header": is_header,
                "is_tenure": (col_idx == 0 and not is_header),
                "is_au_bank": (col_idx == au_col_idx and not is_header),
                "status": "normal",
            }

            # Comparison highlights for competitor columns
            if (
                not is_header
                and col_idx != au_col_idx
                and col_idx > 0
                and au_rate_value is not None
            ):
                comp_rate = to_numeric_rate(raw_value)

                if comp_rate is not None:
                    if au_rate_value > comp_rate:
                        cell_data["status"] = "higher"
                    elif au_rate_value < comp_rate:
                        cell_data["status"] = "lower"
                    else:
                        cell_data["status"] = "equal"

            processed_cells.append(cell_data)

        processed_rows.append(
            {
                "is_header": is_header,
                "cells": processed_cells,
            }
        )

    return {
        "rows": processed_rows,
        "row_count": row_count,
        "column_count": column_count,
    }


def _compact_bulk_ui_columns(sheet_data):
    """Remove blank separator columns between bank groups for Bulk dashboard display."""
    raw_rows = sheet_data.get("rows", [])
    if len(raw_rows) > 2 and len(raw_rows[2].get("cells", [])) > 0:
        type_cells = raw_rows[2]["cells"]
        bulk_ui_column_indexes = [
            col_idx for col_idx, cell in enumerate(type_cells)
            if col_idx == 0 or cell.get("value") in ("C", "NC")
        ]
    else:
        bulk_ui_column_indexes = [
            0,
            *range(1, 3),    # AU Bank (2 cols)
            *range(4, 12),   # Mid Private Banks (8 cols)
            *range(13, 17),  # Other Banks (4 cols)
            *range(18, 26),  # Large Private Banks (8 cols)
            *range(27, 35),  # Public Banks (8 cols)
        ]

    compact_rows = []
    for dashboard_row in sheet_data.get("rows", []):
        source_cells = dashboard_row.get("cells", [])
        compact_cells = [
            source_cells[column_index]
            for column_index in bulk_ui_column_indexes
            if column_index < len(source_cells)
        ]
        compact_row = dict(dashboard_row)
        compact_row["cells"] = compact_cells
        compact_rows.append(compact_row)

    sheet_data["rows"] = compact_rows
    sheet_data["column_count"] = len(bulk_ui_column_indexes)


def load_retail_dashboard_data():
    """Load the configured Retail workbook sheets in read-only mode."""
    workbook_path = get_retail_workbook_path()

    result = {
        "available": False,
        "error": None,
        "sheets": [],
        "updated_at": None,
        "size": None,
    }

    if not workbook_path.exists():
        result["error"] = "Retail comparison workbook has not been generated yet."
        return result

    workbook = None

    try:
        workbook_stats = workbook_path.stat()

        result["updated_at"] = timezone.localtime(
            datetime.fromtimestamp(
                workbook_stats.st_mtime,
                tz=timezone.get_current_timezone(),
            )
        )
        result["size"] = workbook_stats.st_size

        workbook = load_workbook(
            filename=workbook_path,
            read_only=True,
            data_only=True,
        )

        stop_markers = [
            "Legend",
            "Highest in tenure",
            "2nd highest in tenure",
            "3rd highest in tenure",
            "Other rates",
            "Colour logic",
            "Color logic",
            "AU Bank rate is higher",
            "AU Bank rate is lower",
            "Rates are equal",
            "Rate category",
            "Tenure rule",
        ]

        for sheet_config in RETAIL_SHEET_CONFIG:
            configured_sheet_name = sheet_config["sheet_name"]

            if configured_sheet_name not in workbook.sheetnames:
                result["sheets"].append(
                    {
                        "key": sheet_config["key"],
                        "label": sheet_config["label"],
                        "sheet_name": configured_sheet_name,
                        "available": False,
                        "error": (
                            f"Sheet '{configured_sheet_name}' "
                            "was not found in the workbook."
                        ),
                        "rows": [],
                        "row_count": 0,
                        "column_count": 0,
                    }
                )
                continue

            worksheet = workbook[configured_sheet_name]
            header_rows = 3 if sheet_config["key"] in ("regular_peak", "senior_peak") else 2

            sheet_data = build_comparison_sheet_data(
                worksheet=worksheet,
                header_row_count=header_rows,
                stop_markers=stop_markers,
            )

            result["sheets"].append(
                {
                    "key": sheet_config["key"],
                    "label": sheet_config["label"],
                    "sheet_name": configured_sheet_name,
                    "available": True,
                    "error": None,
                    "rows": sheet_data["rows"],
                    "row_count": sheet_data["row_count"],
                    "column_count": sheet_data["column_count"],
                }
            )

        result["available"] = True
        result["error"] = None

    except Exception as exc:
        result["available"] = False
        result["error"] = (
            "Unable to read the Retail comparison workbook. "
            f"Reason: {exc}"
        )
        result["sheets"] = []

    finally:
        if workbook is not None:
            workbook.close()

    return result


def load_comparison_dashboard_data(
    workbook_path,
    sheet_config,
    module_label,
):
    """Load configured workbook sheets for Bulk TD or NRE/NRO TD comparison dashboards."""
    result = {
        "available": False,
        "error": None,
        "sheets": [],
        "updated_at": None,
        "size": None,
    }

    if not workbook_path.exists():
        result["error"] = (
            f"{module_label} comparison workbook "
            "has not been generated yet."
        )
        return result

    workbook = None

    try:
        workbook_stats = workbook_path.stat()

        result["updated_at"] = timezone.localtime(
            datetime.fromtimestamp(
                workbook_stats.st_mtime,
                tz=timezone.get_current_timezone(),
            )
        )
        result["size"] = workbook_stats.st_size

        workbook = load_workbook(
            filename=workbook_path,
            read_only=True,
            data_only=True,
        )

        header_row_count = (
            4 if module_label == "Bulk TD"
            else 3 if module_label == "Savings Account"
            else 2
        )
        au_col_idx = 17 if module_label == "Savings Account" else 1

        stop_markers = [
            "Colour logic",
            "Color logic",
            "AU Bank rate is higher",
            "AU Bank rate is lower",
            "Rates are equal",
            "Highest in tenure",
            "2nd highest in tenure",
            "3rd highest in tenure",
            "Legend",
            "Rate category",
            "Tenure rule",
            "Note",
            "Notes",
        ]

        for config_entry in sheet_config:
            sheet_name = config_entry["sheet_name"]

            if sheet_name not in workbook.sheetnames:
                result["sheets"].append(
                    {
                        "key": config_entry["key"],
                        "label": config_entry["label"],
                        "sheet_name": sheet_name,
                        "available": False,
                        "error": (
                            f"Sheet '{sheet_name}' was not "
                            "found in the workbook."
                        ),
                        "rows": [],
                        "row_count": 0,
                        "column_count": 0,
                    }
                )
                continue

            worksheet = workbook[sheet_name]

            sheet_data = build_comparison_sheet_data(
                worksheet=worksheet,
                header_row_count=header_row_count,
                stop_markers=stop_markers,
                au_col_idx=au_col_idx,
            )

            if module_label == "Bulk TD":
                _compact_bulk_ui_columns(sheet_data)

            result["sheets"].append(
                {
                    "key": config_entry["key"],
                    "label": config_entry["label"],
                    "sheet_name": sheet_name,
                    "available": True,
                    "error": None,
                    "rows": sheet_data["rows"],
                    "row_count": sheet_data["row_count"],
                    "column_count": sheet_data["column_count"],
                }
            )

        result["available"] = True
        result["error"] = None

    except Exception as exc:
        result["available"] = False
        result["error"] = (
            f"Unable to read the {module_label} "
            f"comparison workbook. Reason: {exc}"
        )
        result["sheets"] = []

    finally:
        if workbook is not None:
            workbook.close()

    return result


def get_retail_workbook_status():
    """Return status metadata dictionary for the Retail workbook."""
    workbook_path = get_retail_workbook_path()

    if not workbook_path.exists():
        return {
            "ok": True,
            "available": False,
            "message": "Retail comparison workbook has not been generated yet.",
        }

    file_stats = workbook_path.stat()
    return {
        "ok": True,
        "available": True,
        "filename": workbook_path.name,
        "size": file_stats.st_size,
        "updated_at": file_stats.st_mtime,
    }


def _ensure_summary_workbook_up_to_date(summary_data):
    """Regenerate Summary workbook if missing or older than latest Retail/Bulk CSVs."""
    from rates.comparison_engine import summary as summary_main

    wb_path = get_summary_workbook_path()
    source_dirs = [
        Path(settings.BASE_DIR) / "rates" / "comparison_engine" / "output",
        Path(settings.BASE_DIR) / "rates" / "comparison_engine" / "output_bulk",
    ]
    latest_csv_mtime = 0.0
    for d in source_dirs:
        if d.exists():
            for csv_file in d.glob("*.csv"):
                latest_csv_mtime = max(latest_csv_mtime, csv_file.stat().st_mtime)

    needs_build = (not wb_path.exists()) or (
        latest_csv_mtime > 0 and wb_path.stat().st_mtime < latest_csv_mtime
    )
    if needs_build:
        wb_path = summary_main.build_summary_workbook(summary_data)
    return wb_path


def load_summary_dashboard_data():
    """Build Retail + Bulk Summary data (T vs T-1 day) and workbook metadata."""
    from rates.comparison_engine import summary as summary_main

    result = {
        "available": False,
        "error": None,
        "summary": None,
        "updated_at": None,
    }
    try:
        summary_data = summary_main.build_summary_data()
        wb_path = _ensure_summary_workbook_up_to_date(summary_data)
        if wb_path.exists():
            stats = wb_path.stat()
            result["updated_at"] = timezone.localtime(
                datetime.fromtimestamp(
                    stats.st_mtime,
                    tz=timezone.get_current_timezone(),
                )
            )
        result["summary"] = summary_data
        result["available"] = True
    except Exception as exc:
        result["error"] = f"Unable to build Summary comparison data. Reason: {exc}"
    return result
