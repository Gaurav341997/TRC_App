from __future__ import annotations

# ==========================================================================================
# SOURCE: build_nro.py | Comparison Builder
# ==========================================================================================
def run_comparison_builder():
    import csv
    import re
    from datetime import datetime
    from pathlib import Path
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    BASE_DIR = Path(__file__).resolve().parent.parent
    NRE_DIR = BASE_DIR / 'output_nre'
    NRO_DIR = BASE_DIR / 'output_nro'
    RESULT_FILE = BASE_DIR / 'AU_NRE_NRO_Rate_Comparison.xlsx'
    AU_BANK = 'AU'
    BANK_ORDER = ['SBI', 'HDFC', 'ICICI', 'AXIS', 'KOTAK', 'YES', 'INDUSIND', 'IDFC', 'BANDHAN', 'RBL', 'DCB', 'AU']
    PRODUCTS = ['NRE', 'NRO']
    BANK_ALIASES = {'SBI': ['sbi', 'state bank of india'], 'HDFC': ['hdfc'], 'ICICI': ['icici'], 'AXIS': ['axis'], 'KOTAK': ['kotak'], 'YES': ['yes bank', 'yesbank', 'yes'], 'INDUSIND': ['indusind', 'indus ind'], 'IDFC': ['idfc first', 'idfc'], 'BANDHAN': ['bandhan'], 'RBL': ['rbl'], 'DCB': ['dcb'], 'AU': ['au small finance', 'au bank', 'au_nre', 'au_nro', 'au nre', 'au nro']}
    GROUPS = [('Public Bank', ['SBI'], 'F8CBAD'), ('Large Private Banks', ['HDFC', 'ICICI', 'AXIS', 'KOTAK', 'YES'], 'FFE699'), ('Competition Banks', ['INDUSIND', 'IDFC', 'BANDHAN'], 'BDD7EE'), ('Other Competition Bank', ['RBL', 'DCB'], 'BDD7EE')]
    # 12, 18 and 60 months are special exact-tenure rows. The preceding
    # ranges explicitly stop one day before those points, so an exact special
    # rate can never leak into the preceding bucket.
    FIXED_TENURE_RANGES = [
        ('7 Days to 1 Month 15 Days', 7, 45),
        ('1 Month 16 Days to 3 Months', 46, 90),
        ('3 Months 1 Day to 6 Months', 91, 180),
        ('6 Months 1 Day to less than 12 Months', 181, 359),
        ('12 Months', 360, 360),
        ('12 Months 1 Day to 15 Months', 361, 450),
        ('15 Months 1 Day to less than 18 Months', 451, 539),
        ('18 Months', 540, 540),
        ('18 Months 1 Day to 24 Months', 541, 720),
        ('24 Months 1 Day to 30 Months', 721, 900),
        ('30 Months 1 Day to 36 Months', 901, 1080),
        ('36 Months 1 Day to 45 Months', 1081, 1350),
        ('45 Months 1 Day to less than 60 Months', 1351, 1799),
        ('60 Months', 1800, 1800),
        ('60 Months 1 Day to 120 Months', 1801, 3600),
    ]
    FIXED_TENURES = [label for label, _, _ in FIXED_TENURE_RANGES]
    TENURE_FIELDS = ['Tenure', 'Tenor', 'MaturityPeriod', 'Maturity Period', 'PeriodOfDeposit', 'Period of Deposit', 'Duration']
    RATE_FIELDS = ['RegularRate', 'Regular Rate', 'Rate', 'InterestRate', 'Interest Rate', 'GeneralRate', 'General Rate', 'PublicRate', 'Public Rate']
    DATE_FIELDS = ['EffectiveDate', 'Effective Date', 'RateEffectiveDate']
    DEPOSIT_TYPE_FIELDS = ['DepositType', 'Deposit Type', 'ProductType', 'Product Type']
    DARK_PURPLE = '5B1858'
    ORANGE = 'F47C20'
    LIGHT_GRAY = 'E7E6E6'
    BODY_GRAY = 'F2F2F2'
    DATE_YELLOW = 'FFE699'
    WHITE = 'FFFFFF'
    BLACK = '000000'
    GREEN = '3A9D23'
    RED = 'FF0000'
    DASH_GREEN = '70AD47'
    THIN_BLACK = Side(style='thin', color='000000')

    def clean(value):
        if value is None:
            return ''
        text = str(value).strip()
        replacements = {'\xa0': ' ', '\u200b': ' ', '\u202f': ' ', '\u2013': '-', '\u2014': '-', '\u2212': '-', '\u2264': '<=', '\u2265': '>='}
        for old, new in replacements.items():
            text = text.replace(old, new)
        return re.sub('\\s+', ' ', text).strip()

    def field_key(value):
        return re.sub('[^a-z0-9]', '', clean(value).lower())

    def get_field(record, aliases):
        mapped = {field_key(key): value for key, value in record.items()}
        for alias in aliases:
            value = mapped.get(field_key(alias))
            if value is not None and clean(value):
                return value
        return None

    def normalized_name(value):
        return re.sub('[^a-z0-9]+', ' ', clean(value).lower()).strip()

    def parse_rate(value):
        text = clean(value).replace('%', '')
        match = re.search('-?\\d+(?:\\.\\d+)?', text)
        if not match:
            return None
        rate = float(match.group())
        return rate if 0 <= rate <= 20 else None

    def parse_date(value):
        text = clean(value)
        if not text:
            return None
        formats = ('%Y-%m-%d', '%d-%m-%Y', '%d/%m/%Y', '%d.%m.%Y', '%d-%b-%Y', '%d %b %Y', '%d %B %Y', '%B %d, %Y')
        for date_format in formats:
            try:
                return datetime.strptime(text, date_format)
            except ValueError:
                continue
        try:
            return datetime.fromisoformat(text.replace('Z', '+00:00')).replace(tzinfo=None)
        except ValueError:
            return None

    def read_csv(path):
        last_error = None
        for encoding in ('utf-8-sig', 'utf-8', 'cp1252'):
            try:
                with path.open('r', encoding=encoding, newline='') as handle:
                    return list(csv.DictReader(handle))
            except (UnicodeDecodeError, OSError, csv.Error) as error:
                last_error = error
        raise last_error

    def identify_bank(path, rows):
        bank_value = normalized_name(get_field(rows[0], ['BankName', 'Bank Name']) or '')
        combined = f'{normalized_name(path.stem)} {bank_value}'
        for bank, aliases in BANK_ALIASES.items():
            if any((normalized_name(alias) in combined for alias in aliases)):
                return bank
        return None

    def product_matches(rows, product, path):
        deposit_type = normalized_name(get_field(rows[0], DEPOSIT_TYPE_FIELDS) or '')
        filename = normalized_name(path.stem)
        product_text = product.lower()
        if deposit_type:
            return product_text in deposit_type
        return re.search(f'(^| ){product_text}( |$)', filename) is not None

    def file_priority(path):
        name = path.name.lower()
        penalty = sum((100 for token in ('monthly', 'non_callable', 'non-callable', 'non callable', 'bulk', 'tax_saver', 'tax-saver', 'tax saver', 'fcnr', 'rfc') if token in name))
        daily_bonus = -5 if re.search('\\d{4}-\\d{2}-\\d{2}', name) else 0
        return (penalty + daily_bonus, -path.stat().st_mtime)

    def load_latest_files(directory, product):
        if not directory.exists():
            raise FileNotFoundError(f'Input folder not found: {directory}')
        today = datetime.now().strftime('%Y-%m-%d')
        today_compact = datetime.now().strftime('%Y%m%d')
        detected = {}
        for path in directory.glob('*.csv'):
            # Only use files generated for today's run
            if today not in path.name and today_compact not in path.name:
                continue
            try:
                rows = read_csv(path)
            except Exception:
                continue
            if not rows or not product_matches(rows, product, path):
                continue
            bank = identify_bank(path, rows)
            if not bank:
                continue
            current = detected.get(bank)
            if current is None or file_priority(path) < file_priority(current[0]):
                detected[bank] = (path, rows)
        return detected

    def unit_to_days(number, unit):
        number = float(number)
        unit = clean(unit).lower()
        if unit.startswith('day'):
            return int(round(number))
        if unit.startswith('month'):
            return int(round(number * 30))
        if unit.startswith('year'):
            return int(round(number * 360))
        return None

    def fragment_days(fragment):
        parts = re.findall('(\\d+(?:\\.\\d+)?)\\s*(years?|months?|days?)', clean(fragment).lower())
        if not parts:
            return None
        return sum((unit_to_days(number, unit) for number, unit in parts))

    def tenure_bounds(tenure):
        text = clean(tenure).lower()
        replacements = {'upto': 'up to', 'less then': 'less than', '=<': '<=', '=>': '>=', 'up to and inclusive of': 'up to', 'upto and inclusive of': 'up to', 'up to and including': 'up to', 'and inclusive of': 'and up to', 'above and up to': 'above to', 'and above upto': 'and above to'}
        for old, new in replacements.items():
            text = text.replace(old, new)
        text = re.sub('\\((?:\\s*\\d+(?:\\.\\d+)?\\s*(?:days?|months?|years?)\\s*)\\)', ' ', text)
        text = re.sub('\\s+', ' ', text.replace('(', ' ').replace(')', ' ')).strip()
        if not any((marker in text for marker in (' to ', ' - ', '<', '>', 'less than', 'above'))):
            point = fragment_days(text)
            return (point, point) if point is not None else (None, None)
        compact = re.fullmatch('(\\d+(?:\\.\\d+)?)\\s*-\\s*(\\d+(?:\\.\\d+)?)\\s*(days?|months?|years?)', text)
        if compact:
            return (unit_to_days(compact.group(1), compact.group(3)), unit_to_days(compact.group(2), compact.group(3)))
        operator = re.fullmatch('(.+?)\\s*(<=|<|>=|>)\\s*(.+)', text)
        if operator:
            left = fragment_days(operator.group(1))
            right = fragment_days(operator.group(3))
            if left is None or right is None:
                return (None, None)
            if operator.group(2) == '<':
                right -= 1
            elif operator.group(2) == '>':
                left += 1
            return (left, right) if right >= left else (None, None)
        separators = [(' and above but less than ', False, False), (' and above to ', True, False), (' above to less than ', False, True), (' above to ', True, True), (' to less than ', False, False), (' to below ', False, False), (' to under ', False, False), (' and up to ', True, False), (' up to ', True, False), (' through ', True, False), (' till ', True, False), (' to ', True, False), (' - ', True, False)]
        left = right = None
        inclusive = True
        start_exclusive = False
        for separator, end_inclusive, is_start_exclusive in separators:
            if separator in text:
                left, right = text.split(separator, 1)
                inclusive = end_inclusive
                start_exclusive = is_start_exclusive
                break
        if left is None:
            less = re.fullmatch('less\\s+than\\s+(.+)', text)
            if less:
                end = fragment_days(less.group(1))
                return (0, end - 1) if end is not None else (None, None)
            above = re.fullmatch('(?:above|more\\s+than)\\s+(.+)', text)
            if above:
                start = fragment_days(above.group(1))
                return (start + 1, 999999) if start is not None else (None, None)
            and_above = re.fullmatch('(.+?)\\s+and\\s+above', text)
            if and_above:
                start = fragment_days(and_above.group(1))
                return (start, 999999) if start is not None else (None, None)
            return (None, None)
        start = fragment_days(left)
        end = fragment_days(right)
        if start is None or end is None:
            return (None, None)
        if start_exclusive or left.strip().startswith('above '):
            start += 1
        if not inclusive:
            end -= 1
        return (start, end) if end >= start else (None, None)

    def normalize_records(rows):
        records = []
        for row_number, row in enumerate(rows, start=1):
            tenure = clean(get_field(row, TENURE_FIELDS) or '')
            rate = parse_rate(get_field(row, RATE_FIELDS))
            if not tenure or rate is None:
                continue
            start, end = tenure_bounds(tenure)
            if start is None:
                continue
            records.append({'StartDay': start, 'EndDay': end, 'Rate': rate, 'Tenure': tenure, 'RowNumber': row_number})
        records.sort(key=lambda item: (item['StartDay'], item['RowNumber']))
        for index, record in enumerate(records):
            if record['EndDay'] is None:
                record['EndDay'] = records[index + 1]['StartDay'] - 1 if index + 1 < len(records) else 999999
        return [record for record in records if record['EndDay'] >= record['StartDay']]

    def maximum_overlapping_rate(records, fixed_start, fixed_end):
        matches = []
        for record in records:
            if record['StartDay'] <= fixed_end and record['EndDay'] >= fixed_start:
                overlap_start = max(record['StartDay'], fixed_start)
                overlap_end = min(record['EndDay'], fixed_end)
                matches.append({**record, 'OverlapDays': overlap_end - overlap_start + 1})
        if not matches:
            return None
        matches.sort(key=lambda item: (-item['Rate'], -item['OverlapDays'], item['EndDay'] - item['StartDay'], item['StartDay']))
        return matches[0]['Rate']

    def comparison_color(competitor, au_rate):
        if competitor is None or au_rate is None or abs(competitor - au_rate) < 1e-06:
            return BLACK
        return GREEN if competitor < au_rate else RED

    def effective_date_from_rows(rows):
        parsed = []
        for row in rows:
            value = get_field(row, DATE_FIELDS)
            date_value = parse_date(value)
            if date_value:
                parsed.append(date_value)
        return max(parsed) if parsed else None

    def column_map():
        mapping = {}
        column = 2
        for bank in BANK_ORDER:
            for product in PRODUCTS:
                mapping[bank, product] = column
                column += 1
        return mapping

    def add_headers(ws, columns):
        ws.merge_cells('A1:A3')
        ws['A1'] = 'FD Tenors'
        ws['A1'].fill = PatternFill('solid', fgColor=DARK_PURPLE)
        ws['A1'].font = Font(color=WHITE, bold=True)
        ws['A1'].alignment = Alignment(horizontal='left', vertical='center')
        for title, banks, color in GROUPS:
            start = columns[banks[0], 'NRE']
            end = columns[banks[-1], 'NRO']
            ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=end)
            cell = ws.cell(1, start, title)
            cell.fill = PatternFill('solid', fgColor=color)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='center', vertical='center')
        for bank in BANK_ORDER:
            start = columns[bank, 'NRE']
            end = columns[bank, 'NRO']
            ws.merge_cells(start_row=2, start_column=start, end_row=2, end_column=end)
            cell = ws.cell(2, start, 'AU BANK' if bank == AU_BANK else display_bank(bank))
            bank_fill = DARK_PURPLE if bank == AU_BANK else ORANGE if bank == 'SBI' else LIGHT_GRAY
            cell.fill = PatternFill('solid', fgColor=bank_fill)
            cell.font = Font(color=WHITE if bank == AU_BANK else BLACK, bold=True)
            cell.alignment = Alignment(horizontal='center', vertical='center')
            for product in PRODUCTS:
                sub = ws.cell(3, columns[bank, product], product)
                sub.fill = PatternFill('solid', fgColor=LIGHT_GRAY)
                sub.font = Font(bold=True)
                sub.alignment = Alignment(horizontal='center', vertical='center')

    def display_bank(bank):
        labels = {'AXIS': 'Axis', 'KOTAK': 'Kotak', 'YES': 'Yes', 'INDUSIND': 'Indus', 'BANDHAN': 'Bandhan'}
        return labels.get(bank, bank)

    def create_peak_sheet(workbook, selected_files):
        """Create dynamic NRE/NRO peak-rate benchmarking by exact tenure.

        Each bank/product contributes its highest current rate. Exact tenure
        text from the selected CSV is preserved. When the same peak rate occurs
        at multiple tenures, every exact tenure is retained. No rate is hardcoded.
        """
        ws = workbook.create_sheet('NRE NRO Peak Rates')
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = 'B4'
        columns = column_map()
        last_column = columns[(AU_BANK, 'NRO')]

        ws.merge_cells(start_row=1, start_column=1, end_row=3, end_column=1)
        label = ws.cell(1, 1, '*Peak Rates & Buckets')
        label.fill = PatternFill('solid', fgColor=DARK_PURPLE)
        label.font = Font(color=WHITE, bold=True)
        label.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

        for title, banks, color in GROUPS:
            start = columns[(banks[0], 'NRE')]
            end = columns[(banks[-1], 'NRO')]
            ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=end)
            group = ws.cell(1, start, title)
            group.fill = PatternFill('solid', fgColor=color)
            group.font = Font(bold=True)
            group.alignment = Alignment(horizontal='center', vertical='center')

        au_start = columns[(AU_BANK, 'NRE')]
        au_end = columns[(AU_BANK, 'NRO')]
        ws.merge_cells(start_row=1, start_column=au_start, end_row=2, end_column=au_end)
        au_header = ws.cell(1, au_start, 'AU BANK')
        au_header.fill = PatternFill('solid', fgColor=DARK_PURPLE)
        au_header.font = Font(color=WHITE, bold=True)
        au_header.alignment = Alignment(horizontal='center', vertical='center')

        for bank in BANK_ORDER:
            if bank == AU_BANK:
                continue
            start = columns[(bank, 'NRE')]
            end = columns[(bank, 'NRO')]
            ws.merge_cells(start_row=2, start_column=start, end_row=2, end_column=end)
            bank_cell = ws.cell(2, start, display_bank(bank))
            bank_cell.fill = PatternFill('solid', fgColor=ORANGE if bank == 'SBI' else LIGHT_GRAY)
            bank_cell.font = Font(bold=True)
            bank_cell.alignment = Alignment(horizontal='center', vertical='center')

        for bank in BANK_ORDER:
            for product in PRODUCTS:
                cell = ws.cell(3, columns[(bank, product)], product)
                cell.fill = PatternFill('solid', fgColor=LIGHT_GRAY)
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal='center', vertical='center')

        peaks = {}
        tenure_order = []
        seen_tenures = set()
        for bank in BANK_ORDER:
            for product in PRODUCTS:
                item = selected_files.get((bank, product))
                records = item[2] if item else []
                if not records:
                    peaks[(bank, product)] = []
                    continue
                peak_rate = max(record['Rate'] for record in records)
                matching = [
                    record for record in records
                    if abs(record['Rate'] - peak_rate) < 0.000001
                ]
                unique = []
                seen_local = set()
                for record in matching:
                    tenure = clean(record['Tenure'])
                    tenure_key = re.sub('[^a-z0-9]+', '', tenure.lower())
                    if not tenure or tenure_key in seen_local:
                        continue
                    seen_local.add(tenure_key)
                    unique.append(record)
                    if tenure_key not in seen_tenures:
                        seen_tenures.add(tenure_key)
                        tenure_order.append((tenure_key, tenure))
                peaks[(bank, product)] = unique

        row_lookup = {}
        for row_number, (tenure_key, tenure) in enumerate(tenure_order, start=4):
            row_lookup[tenure_key] = row_number
            tenor = ws.cell(row_number, 1, tenure)
            tenor.fill = PatternFill('solid', fgColor=BODY_GRAY)
            tenor.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

        au_peak = {}
        for product in PRODUCTS:
            records = peaks.get((AU_BANK, product), [])
            au_peak[product] = records[0]['Rate'] if records else None

        for bank in BANK_ORDER:
            for product in PRODUCTS:
                for record in peaks.get((bank, product), []):
                    tenure_key = re.sub('[^a-z0-9]+', '', clean(record['Tenure']).lower())
                    row_number = row_lookup[tenure_key]
                    cell = ws.cell(row_number, columns[(bank, product)], record['Rate'] / 100)
                    cell.number_format = '0.00%'
                    cell.fill = PatternFill('solid', fgColor=BODY_GRAY)
                    cell.alignment = Alignment(horizontal='center', vertical='center')
                    reference = au_peak[product]
                    color = BLACK if bank == AU_BANK else comparison_color(record['Rate'], reference)
                    cell.font = Font(bold=True, color=color)

        last_row = max(3, 3 + len(tenure_order))
        for row in ws.iter_rows(min_row=1, max_row=last_row, min_col=1, max_col=last_column):
            for cell in row:
                cell.border = Border(
                    left=THIN_BLACK, right=THIN_BLACK,
                    top=THIN_BLACK, bottom=THIN_BLACK,
                )
        ws.column_dimensions['A'].width = 48
        for column in range(2, last_column + 1):
            ws.column_dimensions[get_column_letter(column)].width = 10.5
        ws.row_dimensions[1].height = 26
        ws.row_dimensions[2].height = 25
        ws.row_dimensions[3].height = 24
        for row_number in range(4, last_row + 1):
            ws.row_dimensions[row_number].height = 32
        ws.sheet_view.zoomScale = 70

        print(f'NRE/NRO peak-rate rows: {len(tenure_order)}')
        for bank in BANK_ORDER:
            for product in PRODUCTS:
                records = peaks.get((bank, product), [])
                if records:
                    print(
                        f"  {bank:10} {product}: peak={records[0]['Rate']:.2f}% | "
                        + ' | '.join(record['Tenure'] for record in records)
                    )
                else:
                    print(f'  {bank:10} {product}: peak=MISSING')
        return peaks

    def create_source_sheet(workbook, selected_files):
        ws = workbook.create_sheet('Source Files')
        ws.sheet_view.showGridLines = False
        headers = ['Bank', 'Product', 'Selected CSV', 'Rows', 'Normalized Slabs', 'Effective Date', 'Extraction Mode', 'Last Modified']
        ws.append(headers)
        for cell in ws[1]:
            cell.fill = PatternFill('solid', fgColor=DARK_PURPLE)
            cell.font = Font(color=WHITE, bold=True)
            cell.alignment = Alignment(horizontal='center')
        for bank in BANK_ORDER:
            for product in PRODUCTS:
                item = selected_files.get((bank, product))
                if not item:
                    ws.append([bank, product, 'MISSING', 0, 0, '', '', ''])
                    continue
                path, rows, normal = item
                date = effective_date_from_rows(rows)
                mode = clean(get_field(rows[0], ['ExtractionMode', 'Extraction Mode']) or '')
                ws.append([bank, product, path.name, len(rows), len(normal), date if date else '', mode, datetime.fromtimestamp(path.stat().st_mtime)])
        widths = {'A': 15, 'B': 12, 'C': 48, 'D': 10, 'E': 18, 'F': 18, 'G': 34, 'H': 22}
        for column, width in widths.items():
            ws.column_dimensions[column].width = width
        for cell in ws['F'][1:]:
            if isinstance(cell.value, datetime):
                cell.number_format = 'dd.mm.yy'
        for cell in ws['H'][1:]:
            if isinstance(cell.value, datetime):
                cell.number_format = 'dd-mmm-yyyy hh:mm'

    def create_workbook():
        nre_files = load_latest_files(NRE_DIR, 'NRE')
        nro_files = load_latest_files(NRO_DIR, 'NRO')
        if AU_BANK not in nre_files:
            raise ValueError('AU NRE CSV is missing from output_nre')
        if AU_BANK not in nro_files:
            raise ValueError('AU NRO CSV is missing from output_nro')
        selected_files = {}
        for bank in BANK_ORDER:
            for product, collection in (('NRE', nre_files), ('NRO', nro_files)):
                if bank in collection:
                    path, rows = collection[bank]
                    selected_files[bank, product] = (path, rows, normalize_records(rows))
        workbook = Workbook()
        ws = workbook.active
        ws.title = 'NRE NRO Comparison'
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = 'B4'
        columns = column_map()
        add_headers(ws, columns)
        # Use explicit business ranges instead of deriving boundaries from
        # labels. This guarantees exact 12/18/60-month rates remain separate.
        fixed_ranges = list(FIXED_TENURE_RANGES)
        au_reference = {}
        for tenure, start, end in fixed_ranges:
            for product in PRODUCTS:
                records = selected_files[AU_BANK, product][2]
                au_reference[tenure, product] = maximum_overlapping_rate(records, start, end)
        first_data_row = 4
        for offset, (tenure, start, end) in enumerate(fixed_ranges):
            row = first_data_row + offset
            label = ws.cell(row, 1, tenure)
            label.fill = PatternFill('solid', fgColor=BODY_GRAY)
            label.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            for bank in BANK_ORDER:
                for product in PRODUCTS:
                    cell = ws.cell(row, columns[bank, product])
                    item = selected_files.get((bank, product))
                    rate = maximum_overlapping_rate(item[2], start, end) if item else None
                    au_rate = au_reference[tenure, product]
                    if rate is None:
                        cell.value = '-'
                        cell.font = Font(color=DASH_GREEN if bank != AU_BANK else BLACK)
                    else:
                        cell.value = rate / 100
                        cell.number_format = '0.00%'
                        cell.font = Font(bold=True, color=BLACK if bank == AU_BANK else comparison_color(rate, au_rate))
                    cell.fill = PatternFill('solid', fgColor=BODY_GRAY)
                    cell.alignment = Alignment(horizontal='center', vertical='center')
        effective_row = first_data_row + len(fixed_ranges)
        effective_label = ws.cell(effective_row, 1, 'Effective Date \u2192')
        effective_label.fill = PatternFill('solid', fgColor=DATE_YELLOW)
        effective_label.font = Font(bold=True)
        effective_label.alignment = Alignment(horizontal='left', vertical='center')
        for bank in BANK_ORDER:
            for product in PRODUCTS:
                cell = ws.cell(effective_row, columns[bank, product])
                item = selected_files.get((bank, product))
                date_value = effective_date_from_rows(item[1]) if item else None
                cell.value = date_value if date_value else '-'
                if date_value:
                    cell.number_format = 'dd.mm.yy'
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.fill = PatternFill('solid', fgColor=BODY_GRAY)
        last_column = columns[AU_BANK, 'NRO']
        for row in ws.iter_rows(min_row=1, max_row=effective_row, min_col=1, max_col=last_column):
            for cell in row:
                cell.border = Border(left=THIN_BLACK, right=THIN_BLACK, top=THIN_BLACK, bottom=THIN_BLACK)
        ws.column_dimensions['A'].width = 40
        for column in range(2, last_column + 1):
            ws.column_dimensions[get_column_letter(column)].width = 10.5
        ws.row_dimensions[1].height = 28
        ws.row_dimensions[2].height = 25
        ws.row_dimensions[3].height = 24
        for row in range(first_data_row, effective_row + 1):
            ws.row_dimensions[row].height = 24
        ws.auto_filter.ref = f'A3:{get_column_letter(last_column)}{effective_row - 1}'
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.page_layout_view = False
        ws.sheet_view.zoomScale = 70
        create_peak_sheet(workbook, selected_files)
        create_source_sheet(workbook, selected_files)
        try:
            workbook.save(RESULT_FILE)
            result = RESULT_FILE
        except PermissionError:
            result = BASE_DIR / f'AU_NRE_NRO_Rate_Comparison_{datetime.now():%Y%m%d_%H%M%S}.xlsx'
            workbook.save(result)
            print(f'Existing workbook is locked. Created: {result}')
        return (result, selected_files)

    def run_tests():
        assert tenure_bounds('7 Days to 1 Month 15 Days') == (7, 45)
        assert tenure_bounds('12 Months') == (360, 360)
        assert tenure_bounds('12 Months 1 Day to 15 Months') == (361, 450)
        assert tenure_bounds('15 Months 1 Day to less than 18 Months') == (451, 539)
        assert tenure_bounds('60 Months 1 Day to 120 Months') == (1801, 3600)
        # Regression checks for special exact-tenure isolation.
        assert FIXED_TENURE_RANGES[3] == ('6 Months 1 Day to less than 12 Months', 181, 359)
        assert FIXED_TENURE_RANGES[4] == ('12 Months', 360, 360)
        assert FIXED_TENURE_RANGES[6] == ('15 Months 1 Day to less than 18 Months', 451, 539)
        assert FIXED_TENURE_RANGES[7] == ('18 Months', 540, 540)
        assert FIXED_TENURE_RANGES[12] == ('45 Months 1 Day to less than 60 Months', 1351, 1799)
        assert FIXED_TENURE_RANGES[13] == ('60 Months', 1800, 1800)

        special_records = normalize_records([
            {'Tenure': '6 Months 1 Day to less than 12 Months', 'RegularRate': '5.25'},
            {'Tenure': '12 Months', 'RegularRate': '6.35'},
            {'Tenure': '15 Months 1 Day to less than 18 Months', 'RegularRate': '6.50'},
            {'Tenure': '18 Months', 'RegularRate': '6.75'},
            {'Tenure': '45 Months 1 Day to less than 60 Months', 'RegularRate': '6.40'},
            {'Tenure': '60 Months', 'RegularRate': '6.90'},
        ])
        assert maximum_overlapping_rate(special_records, 181, 359) == 5.25
        assert maximum_overlapping_rate(special_records, 360, 360) == 6.35
        assert maximum_overlapping_rate(special_records, 451, 539) == 6.50
        assert maximum_overlapping_rate(special_records, 540, 540) == 6.75
        assert maximum_overlapping_rate(special_records, 1351, 1799) == 6.40
        assert maximum_overlapping_rate(special_records, 1800, 1800) == 6.90
        assert tenure_bounds('5 years and above up to and inclusive of 10 years') == (1800, 3600)
        records = normalize_records([{'Tenure': '18 months to less than 2 years', 'RegularRate': '6.55'}, {'Tenure': '2 years to less than 3 years', 'RegularRate': '6.65'}, {'Tenure': '3 years to less than 5 years', 'RegularRate': '6.40'}])
        assert maximum_overlapping_rate(records, 721, 900) == 6.65
        assert maximum_overlapping_rate(records, 1081, 1350) == 6.4
        assert parse_date('2026-09-23').strftime('%d.%m.%y') == '23.09.26'
        print('build_nro tenure, overlap, rate, and date tests passed.')

    def main():
        run_tests()
        result, selected = create_workbook()
        print()
        print('Selected source files:')
        for bank in BANK_ORDER:
            nre = selected.get((bank, 'NRE'))
            nro = selected.get((bank, 'NRO'))
            print(f"  {bank:10} | NRE: {(nre[0].name if nre else 'MISSING')}")
            print(f"  {'':10} | NRO: {(nro[0].name if nro else 'MISSING')}")
        print()
        print(f'Comparison workbook created: {result}')

    return main()


