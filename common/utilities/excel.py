from datetime import date, datetime


def clean_excel_value(value):
    """Convert raw Excel values into cleaned dashboard strings."""
    if value is None:
        return ""

    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return f"{value:.4f}".rstrip("0").rstrip(".")

    text = str(value).strip()

    if text.endswith(".0"):
        return text[:-2]

    return text


def to_numeric_rate(value):
    """Convert rate cell values into float numbers for comparison."""
    if value is None:
        return None

    if isinstance(value, (int, float)):
        numeric_value = float(value)
        if 0 < numeric_value < 1:
            return round(numeric_value * 100, 4)
        return round(numeric_value, 4)

    text = str(value).strip().replace("%", "")

    if not text or text == "-":
        return None

    try:
        numeric_value = float(text)
        if 0 < numeric_value < 1:
            return round(numeric_value * 100, 4)
        return round(numeric_value, 4)
    except ValueError:
        return None


def format_retail_excel_value(
    value,
    row_index,
    column_index,
):
    """Format workbook values for comparison dashboard display."""
    if value is None:
        return "-"

    # Header rows (Row 0 and Row 1) must retain original labels
    if row_index < 2:
        text = str(value).strip()
        return text or "-"

    # Tenure column (Column 0 / index 0)
    if column_index == 0:
        text = str(value).strip()
        return text or "-"

    # Date / Datetime values (e.g., Effective Date row in NRE/NRO workbook)
    if isinstance(value, (datetime, date)):
        return value.strftime("%d-%b-%y")

    # Rate columns (Column 1 and beyond)
    if isinstance(value, (int, float)):
        # Excel rate stored as decimal, e.g., 0.075 for 7.50%
        if 0 < value < 1:
            rate_percentage = value * 100
        else:
            rate_percentage = value

        return f"{rate_percentage:.2f}%"

    # String values that represent numbers, e.g., '7.25' or '7.25%'
    if isinstance(value, str):
        cleaned_text = value.strip().replace("%", "")

        try:
            numeric_rate = float(cleaned_text)

            if 0 < numeric_rate < 1:
                numeric_rate = numeric_rate * 100

            return f"{numeric_rate:.2f}%"

        except ValueError:
            return value.strip() or "-"

    text = str(value).strip()

    return text or "-"


def trim_excel_matrix(matrix):
    """Remove completely empty trailing rows and columns from matrix."""
    if not matrix:
        return []

    # Strip empty bottom rows
    last_valid_row = -1
    for row_index in range(len(matrix) - 1, -1, -1):
        row_has_value = any(
            str(cell).strip() not in ("", "None", "-")
            for cell in matrix[row_index]
        )
        if row_has_value:
            last_valid_row = row_index
            break

    if last_valid_row == -1:
        return []

    trimmed_matrix = matrix[: last_valid_row + 1]

    # Strip empty trailing columns
    max_column_count = max(len(row) for row in trimmed_matrix)
    last_valid_col = -1

    for col_index in range(max_column_count - 1, -1, -1):
        col_has_value = False
        for row in trimmed_matrix:
            if col_index < len(row):
                cell_value = str(row[col_index]).strip()
                if cell_value not in ("", "None", "-"):
                    col_has_value = True
                    break

        if col_has_value:
            last_valid_col = col_index
            break

    if last_valid_col == -1:
        return []

    # Final matrix normalisation
    normalized_matrix = []
    for row in trimmed_matrix:
        row_slice = row[: last_valid_col + 1]
        padded_row = row_slice + [""] * (
            (last_valid_col + 1) - len(row_slice)
        )
        normalized_matrix.append(padded_row)

    return normalized_matrix


def remove_dashboard_note_rows(matrix, stop_markers=None):
    """Remove footer notes, legends, and colour logic rows."""
    if not matrix:
        return []

    default_stop_markers = [
        "Colour logic",
        "Color logic",
        "AU Bank rate is higher",
        "AU Bank rate is lower",
        "Rates are equal",
        "Rate category",
        "Tenure rule",
        "Note",
        "Notes",
    ]

    effective_markers = stop_markers or default_stop_markers

    cleaned_matrix = []

    for row in matrix:
        first_cell_text = ""
        second_cell_text = ""

        if len(row) > 0 and row[0] is not None:
            first_cell_text = str(row[0]).strip().lower()

        if len(row) > 1 and row[1] is not None:
            second_cell_text = str(row[1]).strip().lower()

        combined_lead_text = f"{first_cell_text} {second_cell_text}".strip()

        should_stop = any(
            marker.lower() in combined_lead_text
            for marker in effective_markers
        )

        if should_stop:
            break

        cleaned_matrix.append(row)

    while cleaned_matrix and not any(
        cell is not None and str(cell).strip() != ""
        for cell in cleaned_matrix[-1]
    ):
        cleaned_matrix.pop()

    return cleaned_matrix

