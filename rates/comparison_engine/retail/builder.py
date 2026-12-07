from __future__ import annotations

# ========================================================================================
# READABLE SOURCE FROM: build_td.py
# LABEL: Comparison Builder
# ========================================================================================
def run_builder_source():
    import csv
    import re
    from datetime import datetime
    from pathlib import Path
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    BASE_DIR = Path(__file__).resolve().parent.parent
    OUTPUT_DIR = BASE_DIR / 'output'
    RESULT_FILE = BASE_DIR / 'AU_FD_Rate_Comparison.xlsx'
    AU_BANK = 'AU'
    BANK_ORDER = ['INDUSIND', 'IDFC', 'BANDHAN', 'RBL', 'DCB', 'HDFC', 'ICICI', 'AXIS', 'KOTAK', 'YES', 'SBI']
    BANK_ALIASES = {'SBI': ['sbi', 'state bank of india'], 'HDFC': ['hdfc'], 'ICICI': ['icici'], 'AXIS': ['axis'], 'KOTAK': ['kotak'], 'YES': ['yes bank', 'yesbank', 'yes'], 'INDUSIND': ['indusind', 'indus ind'], 'IDFC': ['idfc'], 'BANDHAN': ['bandhan'], 'RBL': ['rbl'], 'DCB': ['dcb'], 'AU': ['au small finance', 'au bank', 'au fd', 'au rates']}
    GROUPS = [('Competition Banks', ['INDUSIND', 'IDFC', 'BANDHAN'], 'BDD7EE'), ('Other Competition Bank', ['RBL', 'DCB'], 'C6E0F5'), ('Large Private Banks', ['HDFC', 'ICICI', 'AXIS', 'KOTAK', 'YES'], 'FFE699'), ('Public Bank', ['SBI'], 'F4B183')]
    REGULAR_RATE_FIELDS = ['RegularRate', 'Regular Rate', 'Rate', 'InterestRate', 'Interest Rate', 'InterestIndexRate', 'GeneralRate', 'General Rate', 'PublicRate', 'Public Rate']
    SENIOR_RATE_FIELDS = ['SeniorCitizenRate', 'Senior Citizen Rate', 'SeniorRate', 'Senior Rate', 'SeniorCitizenInterestRate', 'Senior Citizen Interest Rate']
    TENURE_FIELDS = ['Tenure', 'Tenor', 'MaturityPeriod', 'Maturity Period', 'PeriodOfDeposit', 'Period of Deposit', 'Duration']
    DARK_PURPLE, ORANGE, GRAY_HEADER = ('5B1858', 'ED7D31', 'D9D9D9')
    LIGHT_GRAY, WHITE, BLACK, GREEN, RED = ('F2F2F2', 'FFFFFF', '000000', '39A935', 'FF0000')
    RANK1_FILL, RANK1_FONT = ('C6EFCE', '006100')
    RANK2_FILL, RANK2_FONT = ('FFEB9C', '9C5700')
    RANK3_FILL, RANK3_FONT = ('FCE4D6', 'C65911')
    THIN_BLACK = Side(style='thin', color='000000')
    # Retail comparison business buckets. 12, 18 and 60 months are
    # special exact-tenure rows. The preceding ranges stop one day before each
    # special point, so those special rates cannot leak into earlier rows.
    FIXED_TENURE_RANGES = [
        ('7 Days to 1 Month 15 Days', 7, 45),
        ('1 Month 16 Days to 3 Months', 46, 90),
        ('3 Months 1 Day to 6 Months', 91, 180),
        ('6 Months 1 Day to less than 12 Months', 181, 364),
        ('12 Months', 365, 365),
        ('12 Months 1 Day to 15 Months', 366, 450),
        ('15 Months 1 Day to less than 18 Months', 451, 539),
        ('18 Months', 540, 540),
        ('18 Months 1 Day to 24 Months', 541, 730),
        ('24 Months 1 Day to 30 Months', 731, 900),
        ('30 Months 1 Day to 36 Months', 901, 1095),
        ('36 Months 1 Day to 45 Months', 1096, 1350),
        ('45 Months 1 Day to less than 60 Months', 1351, 1824),
        ('60 Months', 1825, 1825),
        ('60 Months 1 Day to 120 Months', 1826, 3650),
    ]

    def clean(value):
        if value is None:
            return ''
        text = str(value).strip().replace('\u2013', '-').replace('\u2014', '-').replace('\u2212', '-')
        return re.sub('\\s+', ' ', text.replace('\u2264', '<=').replace('\u2265', '>='))

    def field_key(value):
        return re.sub('[^a-z0-9]', '', clean(value).lower())

    def get_field(record, aliases):
        mapped = {field_key(k): v for k, v in record.items()}
        for alias in aliases:
            value = mapped.get(field_key(alias))
            if value is not None and clean(value):
                return value
        return None

    def normalize_rate(value):
        match = re.search('\\d+(?:\\.\\d+)?', clean(value).replace('%', ''))
        if not match:
            return None
        rate = float(match.group())
        return rate if 0 <= rate <= 20 else None

    def normalized_name(value):
        return re.sub('[^a-z0-9]+', ' ', clean(value).lower()).strip()

    def identify_bank(path, rows):
        combined = normalized_name(path.stem) + ' ' + normalized_name(get_field(rows[0], ['BankName', 'Bank Name']) or '')
        for bank, aliases in BANK_ALIASES.items():
            if any((normalized_name(alias) in combined for alias in aliases)):
                return bank
        return None

    def file_priority(path):
        penalty = sum((100 for token in ('nominal', 'monthly', 'nri', 'non_callable', 'non-callable', 'bulk') if token in path.name.lower()))
        return (penalty, -path.stat().st_mtime)

    def read_csv(path):
        last_error = None
        for encoding in ('utf-8-sig', 'utf-8', 'cp1252'):
            try:
                with path.open('r', encoding=encoding, newline='') as handle:
                    return list(csv.DictReader(handle))
            except (UnicodeDecodeError, OSError, csv.Error) as error:
                last_error = error
        raise last_error

    def load_latest_bank_files():
        if not OUTPUT_DIR.exists():
            raise FileNotFoundError(f'Output folder not found: {OUTPUT_DIR}')
        today = datetime.now().strftime('%Y-%m-%d')
        today_compact = datetime.now().strftime('%Y%m%d')
        detected = {}
        for path in OUTPUT_DIR.glob('*.csv'):
            # Only use files generated for today's run
            if today not in path.name and today_compact not in path.name:
                continue
            try:
                rows = read_csv(path)
            except Exception:
                continue
            if not rows:
                continue
            bank = identify_bank(path, rows)
            if bank and (bank not in detected or file_priority(path) < file_priority(detected[bank][0])):
                detected[bank] = (path, rows)

        # Fall back to latest available CSV for any required bank not generated today
        required_banks = BANK_ORDER + [AU_BANK]
        for bank in required_banks:
            if bank not in detected:
                candidates = []
                for path in OUTPUT_DIR.glob('*.csv'):
                    try:
                        rows = read_csv(path)
                    except Exception:
                        continue
                    if not rows:
                        continue
                    if identify_bank(path, rows) == bank:
                        candidates.append((path, rows))
                if candidates:
                    candidates.sort(key=lambda item: file_priority(item[0]))
                    detected[bank] = candidates[0]
                    print(f"  [FALLBACK] Using latest CSV for {bank}: {candidates[0][0].name}")

        return detected

    def unit_to_days(number, unit):
        """Comparison convention: month=30 days (multiples of 12 months = 365-day years) and year=365 days."""
        number = float(number)
        unit = clean(unit).lower()
        if unit.startswith('day'):
            return int(round(number))
        if unit.startswith('month'):
            if abs(number - 12.0) < 0.001:
                return 365
            if abs(number - 24.0) < 0.001:
                return 730
            if abs(number - 36.0) < 0.001:
                return 1095
            if abs(number - 60.0) < 0.001:
                return 1825
            if abs(number - 120.0) < 0.001:
                return 3650
            return int(round(number * 30))
        if unit.startswith('year'):
            return int(round(number * 365))
        return None

    def compound_days(fragment):
        text = clean(fragment).lower()
        if 'tax saver' in text:
            return 1825
        parts = re.findall('(\\d+(?:\\.\\d+)?)\\s*(years?|months?|days?)', text)
        if not parts:
            return None
        has_year = any(u.startswith('year') for n, u in parts)
        has_month = any(u.startswith('month') for n, u in parts)
        has_day = any(u.startswith('day') for n, u in parts)
        if (has_year or has_month) and not has_day:
            tot_years = sum(float(n) for n, u in parts if u.startswith('year'))
            tot_months_only = sum(float(n) for n, u in parts if u.startswith('month'))
            tot_months = tot_years * 12.0 + tot_months_only
            if tot_years >= 2:
                return int(round(tot_years * 365 + tot_months_only * 30))
            if abs(tot_months - 12.0) < 0.001:
                return 365
            if abs(tot_months - 24.0) < 0.001:
                return 730
            if abs(tot_months - 36.0) < 0.001:
                return 1095
            if abs(tot_months - 60.0) < 0.001:
                return 1825
            if abs(tot_months - 120.0) < 0.001:
                return 3650
            return int(round(tot_months * 30))
        return sum((unit_to_days(n, u) for n, u in parts))

    def tenure_bounds(tenure):
        text = clean(tenure).lower()
        if 'tax saver' in text:
            return (1825, 1825)

        # HDFC publishes operators with spaces, for example '< ='.
        # Normalize them before tenure parsing so the exact 5-year slab is kept.
        text = re.sub(r'<\s*=', '<=', text)
        text = re.sub(r'>\s*=', '>=', text)
        text = re.sub(r'=\s*<', '<=', text)
        text = re.sub(r'=\s*>', '>=', text)

        for old, new in {'upto': 'up to', 'less then': 'less than', '=<': '<=', '=>': '>=', 'up to and including': 'up to including', 'up to and inclusive of': 'up to including', 'and inclusive of': 'and including'}.items():
            text = text.replace(old, new)
        text = re.sub('\\(\\s*\\d+(?:\\.\\d+)?\\s*(?:days?|months?|years?)\\s*\\)', ' ', text)
        text = re.sub('\\b(365|366)\\s*days?\\s*12\\s*months?\\b', '\\1 days', text)
        text = re.sub('\\b12\\s*months?\\s*(365|366)\\s*days?\\b', '\\1 days', text)
        text = re.sub('\\s+', ' ', text.replace('(', ' ').replace(')', ' ')).strip()
        exact = re.fullmatch('(?:exactly\\s+)?(\\d+(?:\\.\\d+)?)\\s*(days?|months?|years?)', text)
        if exact:
            point = unit_to_days(exact.group(1), exact.group(2))
            return (point, point)
        if not any(tok in text for tok in (' to ', ' - ', '<', '>', 'less than', 'more than', 'up to', 'below', 'under', 'above', 'through', 'till')):
            compound_exact = re.fullmatch('(?:exactly\\s+)?(?:\\d+(?:\\.\\d+)?\\s*(?:days?|months?|years?)\\s*)+', text)
            if compound_exact:
                point = compound_days(text)
                if point is not None:
                    return (point, point)
        compact = re.fullmatch('(\\d+(?:\\.\\d+)?)\\s*-\\s*(\\d+(?:\\.\\d+)?)\\s*(days?|months?|years?)', text)
        if compact:
            return (unit_to_days(compact.group(1), compact.group(3)), unit_to_days(compact.group(2), compact.group(3)))
        operator = re.fullmatch('(.+?)\\s*(<=|<|>=|>)\\s*(.+)', text)
        if operator:
            start, end = (compound_days(operator.group(1)), compound_days(operator.group(3)))
            if start is None or end is None:
                return (None, None)
            if operator.group(2) == '<':
                end -= 1
            elif operator.group(2) == '>':
                start += 1
            return (start, end) if end >= start else (None, None)
        separators = [(' and above up to including ', True), (' and above but less than ', False), (' - less than ', False), (' - below ', False), (' to less than ', False), (' to below ', False), (' to under ', False), (' and up to ', True), (' years up to ', True), (' year up to ', True), (' up to including ', True), (' up to ', True), (' through ', True), (' till ', True), (' to ', True), (' - ', True)]
        left = right = None
        inclusive = True
        for separator, flag in separators:
            if separator in text:
                left, right = text.split(separator, 1)
                inclusive = flag
                break
        if left is None:
            match = re.fullmatch('less\\s+than\\s+(.+)', text)
            if match:
                end = compound_days(match.group(1))
                return (0, end - 1) if end is not None else (None, None)
            match = re.fullmatch('more\\s+than\\s+(.+)', text)
            if match:
                start = compound_days(match.group(1))
                return (start + 1, 999999) if start is not None else (None, None)
            return (None, None)
        start, end = (compound_days(left), compound_days(right))
        if start is None or end is None:
            return (None, None)
        if text.startswith('more than ') or text.startswith('above '):
            start += 1
        if not inclusive:
            end -= 1
        return (start, end) if end >= start else (None, None)

    def numeric_field(record, names):
        value = get_field(record, names)
        match = re.search('\\d+(?:\\.\\d+)?', clean(value)) if value is not None else None
        return float(match.group()) if match else 0

    def structured_day(record, prefix):
        years = numeric_field(record, [f'{prefix}Years', f'{prefix} Years'])
        months = numeric_field(record, [f'{prefix}Months', f'{prefix} Months'])
        days = numeric_field(record, [f'{prefix}Days', f'{prefix} Days'])
        if years == months == days == 0:
            return None
        return int(round(years * 360 + months * 30 + days))

    def normalize_records(rows, rate_fields):
        records = []
        for row_number, row in enumerate(rows, start=1):
            rate = normalize_rate(get_field(row, rate_fields))
            if rate is None:
                continue
            tenure = clean(get_field(row, TENURE_FIELDS) or '')
            start = end = None
            if tenure:
                start, end = tenure_bounds(tenure)
            if start is None:
                start = structured_day(row, 'Start') or structured_day(row, 'From')
            if end is None:
                end = structured_day(row, 'End') or structured_day(row, 'To')
            if start is None:
                continue
            records.append({'StartDay': start, 'EndDay': end, 'Rate': rate, 'Tenure': tenure or f'Start day {start}', 'Row': row_number})
        records.sort(key=lambda item: (item['StartDay'], item['Row']))
        for index, item in enumerate(records):
            if item['EndDay'] is None:
                item['EndDay'] = records[index + 1]['StartDay'] - 1 if index + 1 < len(records) else 999999
        return [item for item in records if item['EndDay'] >= item['StartDay']]

    def maximum_overlapping_rate(records, au_start, au_end, label, min_overlap=1):
        matches = []
        au_len = au_end - au_start + 1
        for record in records:
            if record['StartDay'] <= au_end and record['EndDay'] >= au_start:
                item = dict(record)
                item['OverlapStart'] = max(record['StartDay'], au_start)
                item['OverlapEnd'] = min(record['EndDay'], au_end)
                item['Overlap'] = item['OverlapEnd'] - item['OverlapStart'] + 1
                rec_len = record['EndDay'] - record['StartDay'] + 1
                needed = min(min_overlap, au_len, rec_len)
                if item['Overlap'] >= max(1, needed):
                    matches.append(item)
        if not matches:
            print(f'WARNING: No overlapping {label} slab for AU range {au_start}-{au_end}')
            return None

        matches.sort(key=lambda item: (-item['Rate'], -item['Overlap'], item['EndDay'] - item['StartDay']))
        selected = matches[0]
        print(f"{label} | AU={au_start}-{au_end} | selected={selected['Tenure']} | rate={selected['Rate']:.2f}%")
        return selected['Rate']

    def au_anchors(rows, rate_fields):
        records = normalize_records(rows, rate_fields)
        anchors, seen = ([], set())
        for record in records:
            key = re.sub('[^a-z0-9]+', '', record['Tenure'].lower())
            if key in seen:
                continue
            seen.add(key)
            anchors.append({'Tenure': record['Tenure'], 'StartDay': record['StartDay'], 'EndDay': record['EndDay'], 'AURate': record['Rate']})
        return sorted(anchors, key=lambda item: (item['EndDay'], item['StartDay']))

    def style_ranked_rate_cell(cell, rate, rank_bounds, empty_value=None):
        """Apply tenure-row rank fill/font (1st green, 2nd yellow, 3rd peach, rest no color)."""
        r1, r2, r3 = rank_bounds
        if rate is not None:
            cell.value = rate / 100
            cell.number_format = '0.00%'
            if r1 is not None and abs(rate - r1) < 1e-9:
                fill_hex, font_hex = (RANK1_FILL, RANK1_FONT)
            elif r2 is not None and abs(rate - r2) < 1e-9:
                fill_hex, font_hex = (RANK2_FILL, RANK2_FONT)
            elif r3 is not None and abs(rate - r3) < 1e-9:
                fill_hex, font_hex = (RANK3_FILL, RANK3_FONT)
            else:
                fill_hex, font_hex = (WHITE, BLACK)
            cell.fill = PatternFill('solid', fgColor=fill_hex)
            cell.font = Font(bold=True, color=font_hex)
        else:
            if empty_value is not None:
                cell.value = empty_value
            cell.number_format = '0.00%'
            cell.fill = PatternFill('solid', fgColor=WHITE)
            cell.font = Font(bold=True, color='7F7F7F')
        cell.alignment = Alignment(horizontal='center', vertical='center')

    def top_three_rates(rates_by_bank):
        valid = [r for r in rates_by_bank.values() if r is not None]
        unique = sorted(set(valid), reverse=True)
        return (
            unique[0] if len(unique) > 0 else None,
            unique[1] if len(unique) > 1 else None,
            unique[2] if len(unique) > 2 else None,
        )

    def build_columns():
        cols = {AU_BANK: 2}
        for index, bank in enumerate(BANK_ORDER):
            cols[bank] = index + 3
        return cols

    def add_headers(ws, columns):
        ws.merge_cells('A1:A2')
        ws['A1'] = 'FD Tenors'
        ws['A1'].fill = PatternFill('solid', fgColor=DARK_PURPLE)
        ws['A1'].font = Font(color=WHITE, bold=True)
        ws['A1'].alignment = Alignment(horizontal='left', vertical='center')
        au_col = columns[AU_BANK]
        ws.merge_cells(start_row=1, start_column=au_col, end_row=2, end_column=au_col)
        au_hdr = ws.cell(1, au_col, 'AU BANK')
        au_hdr.fill = PatternFill('solid', fgColor=DARK_PURPLE)
        au_hdr.font = Font(color=WHITE, bold=True)
        au_hdr.alignment = Alignment(horizontal='center', vertical='center')
        for title, banks, color in GROUPS:
            start, end = (min((columns[b] for b in banks)), max((columns[b] for b in banks)))
            if start != end:
                ws.merge_cells(start_row=1, start_column=start, end_row=1, end_column=end)
            cell = ws.cell(1, start, title)
            cell.fill = PatternFill('solid', fgColor=color)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='center')
        for bank in BANK_ORDER:
            cell = ws.cell(2, columns[bank], bank.title() if bank not in ('SBI', 'HDFC', 'ICICI', 'IDFC', 'RBL', 'DCB') else bank)
            cell.fill = PatternFill('solid', fgColor=ORANGE if bank == 'SBI' else GRAY_HEADER)
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='center')

    def build_sheet(workbook, title, bank_files, rate_fields, category):
        required = [AU_BANK] + BANK_ORDER
        normalized = {bank: normalize_records(bank_files[bank][1], rate_fields) for bank in required}
        au_records = normalized[AU_BANK]
        if not au_records:
            raise ValueError(f'No AU {category} rates found')
        anchors = []
        for tenure, start_day, end_day in FIXED_TENURE_RANGES:
            au_rate = maximum_overlapping_rate(
                au_records, start_day, end_day, f'AU {category}'
            )
            anchors.append({
                'Tenure': tenure,
                'StartDay': start_day,
                'EndDay': end_day,
                'AURate': au_rate,
            })
        ws = workbook.create_sheet(title)
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = 'B3'
        columns = build_columns()
        add_headers(ws, columns)
        for row_number, anchor in enumerate(anchors, start=3):
            ws.cell(row_number, 1, anchor['Tenure']).fill = PatternFill('solid', fgColor=LIGHT_GRAY)
            row_rates = {AU_BANK: anchor['AURate']}
            for bank in BANK_ORDER:
                min_ov = 2 if bank == 'DCB' else 1
                rate = maximum_overlapping_rate(normalized[bank], anchor['StartDay'], anchor['EndDay'], f'{bank} {category}', min_overlap=min_ov)

                # HDFC-only dynamic boundary rule for AU's final 60-120 month row.
                # Select the current HDFC source rate whose slab ends exactly at
                # 5 years (1800 days). No rate value is hardcoded.
                if (
                    bank == 'HDFC'
                    and anchor['StartDay'] == 1800
                    and anchor['EndDay'] == 3600
                ):
                    exact_five_year_rows = [
                        record for record in normalized['HDFC']
                        if record['EndDay'] == 1800
                    ]
                    if exact_five_year_rows:
                        exact_five_year_rows.sort(key=lambda record: (
                            -record['StartDay'],
                            record['EndDay'] - record['StartDay'],
                            record['Row'],
                        ))
                        selected_hdfc = exact_five_year_rows[0]
                        rate = selected_hdfc['Rate']
                        print(
                            f"HDFC {category} | dynamic exact-5-year source="
                            f"{selected_hdfc['Tenure']} | rate={rate:.2f}%"
                        )
                    else:
                        print(
                            f'WARNING: HDFC {category} exact 5-year source slab '
                            f'was not found; overlap-selected rate retained.'
                        )

                row_rates[bank] = rate

            rank_bounds = top_three_rates(row_rates)
            style_ranked_rate_cell(
                ws.cell(row_number, columns[AU_BANK]),
                row_rates[AU_BANK],
                rank_bounds,
                empty_value='-',
            )
            for bank in BANK_ORDER:
                style_ranked_rate_cell(
                    ws.cell(row_number, columns[bank]),
                    row_rates[bank],
                    rank_bounds,
                )
        last_row, last_col = (len(anchors) + 2, len(BANK_ORDER) + 2)
        for row in ws.iter_rows(min_row=1, max_row=last_row, min_col=1, max_col=last_col):
            for cell in row:
                cell.border = Border(left=THIN_BLACK, right=THIN_BLACK, top=THIN_BLACK, bottom=THIN_BLACK)
        ws.column_dimensions['A'].width = 42
        for column in range(2, last_col + 1):
            ws.column_dimensions[get_column_letter(column)].width = 14
        legend = last_row + 2
        ws.cell(legend, 1, 'Legend').fill = PatternFill('solid', fgColor=DARK_PURPLE)
        ws.cell(legend, 1).font = Font(color=WHITE, bold=True)
        legend_items = [
            ('Highest in tenure (Rank 1)', RANK1_FILL, RANK1_FONT),
            ('2nd highest in tenure (Rank 2)', RANK2_FILL, RANK2_FONT),
            ('3rd highest in tenure (Rank 3)', RANK3_FILL, RANK3_FONT),
            ('Other rates (No colour)', WHITE, BLACK),
        ]
        for idx_l, (lbl_txt, f_hex, t_hex) in enumerate(legend_items, start=1):
            c_leg = ws.cell(legend + idx_l, 1, lbl_txt)
            c_leg.fill = PatternFill('solid', fgColor=f_hex)
            c_leg.font = Font(color=t_hex, bold=True)
            c_leg.border = Border(left=THIN_BLACK, right=THIN_BLACK, top=THIN_BLACK, bottom=THIN_BLACK)
        ws.cell(legend + 6, 1, 'Rate category').font = Font(bold=True)
        ws.cell(legend + 6, 2, category)
        ws.cell(legend + 7, 1, 'Tenure rule').font = Font(bold=True)
        ws.cell(legend + 7, 2, 'AU tenure fixed; maximum overlapping rate used; month=30 days; year=360 days')
        return (anchors, normalized)

    def split_tenure_bounds_text(tenure_text):
        text = clean(tenure_text)
        text = re.sub(r'<\s*=', '<=', text)
        text = re.sub(r'>\s*=', '>=', text)
        for sep, excl in (
            (' to less than ', True),
            (' to below ', True),
            (' to under ', True),
            (' - less than ', True),
            (' - below ', True),
            (' to <= ', False),
            (' to < ', True),
            (' to ', False),
            (' <= ', False),
            (' < ', True),
            (' - ', False),
        ):
            idx = text.lower().find(sep)
            if idx != -1:
                left = text[:idx].strip()
                right = text[idx + len(sep):].strip()
                if right.lower().startswith('less than '):
                    excl = True
                    right = right[len('less than '):].strip()
                elif right.startswith('<='):
                    excl = False
                    right = right[2:].strip()
                elif right.startswith('<'):
                    excl = True
                    right = right[1:].strip()
                return (left, right, excl)
        return (text, text, False)

    def merge_contiguous_peak_records(peak_records):
        if len(peak_records) <= 1:
            return peak_records
        ordered = sorted(peak_records, key=lambda r: (r['StartDay'], r['EndDay'], r['Row']))
        groups = [[ordered[0]]]
        for rec in ordered[1:]:
            prev_end = max(item['EndDay'] for item in groups[-1])
            if rec['StartDay'] <= prev_end + 1:
                groups[-1].append(rec)
            else:
                groups.append([rec])

        merged = []
        for group in groups:
            if len(group) == 1:
                merged.append(group[0])
                continue
            first_rec = group[0]
            last_rec = max(group, key=lambda r: (r['EndDay'], r['Row']))
            start_lbl, _, _ = split_tenure_bounds_text(first_rec['Tenure'])
            _, end_lbl, excl = split_tenure_bounds_text(last_rec['Tenure'])
            end_prefix = '< ' if excl else ''
            merged.append({
                'StartDay': min(r['StartDay'] for r in group),
                'EndDay': max(r['EndDay'] for r in group),
                'Rate': first_rec['Rate'],
                'Tenure': f'{start_lbl} to {end_prefix}{end_lbl}'.strip(),
                'Row': first_rec['Row'],
            })
        return merged

    def canonical_peak_key(tenure):
        norm = re.sub(r'\s*-\s*less\s+than\s*', ' to less than ', clean(tenure).lower())
        return re.sub('[^a-z0-9]+', '', norm)

    def build_peak_sheet(workbook, title, bank_files, rate_fields, category):
        """Create one peak-rate view using each bank's consolidated peak tenure.

        For every bank, the highest current rate is selected from that bank's
        normalized source rows, contiguous peak-rate slabs for the same bank are
        merged into a unified tenure span, and disjoint peak tenures are kept
        on separate rows. Rates are never hardcoded.
        """
        required = BANK_ORDER + [AU_BANK]
        normalized = {
            bank: normalize_records(bank_files[bank][1], rate_fields)
            for bank in required
        }

        peak_by_bank = {}
        tenure_meta = {}

        for bank in required:
            records = normalized[bank]
            if not records:
                peak_by_bank[bank] = []
                continue

            peak_rate = max(record['Rate'] for record in records)
            peak_records = [
                record for record in records
                if abs(record['Rate'] - peak_rate) < 0.000001
            ]
            consolidated_records = merge_contiguous_peak_records(peak_records)

            unique_records = []
            seen_bank_tenures = set()
            for record in consolidated_records:
                tenure = clean(record['Tenure'])
                tenure_key = canonical_peak_key(tenure)
                if not tenure or tenure_key in seen_bank_tenures:
                    continue
                seen_bank_tenures.add(tenure_key)
                unique_records.append(record)
                if tenure_key not in tenure_meta:
                    display_tenure = re.sub(r'\s*-\s*less\s+than\s*', ' to less than ', tenure, flags=re.IGNORECASE)
                    tenure_meta[tenure_key] = (record['StartDay'], record['EndDay'], display_tenure)

            peak_by_bank[bank] = unique_records

        tenure_order = [
            (tenure_key, meta[2])
            for tenure_key, meta in sorted(
                tenure_meta.items(),
                key=lambda item: (item[1][0], item[1][1], item[1][2].lower()),
            )
        ]

        ws = workbook.create_sheet(title)
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = 'B4'

        columns = build_columns()
        last_col = len(BANK_ORDER) + 2

        ws.merge_cells(start_row=1, start_column=2, end_row=1, end_column=last_col)
        heading = ws.cell(1, 2, 'Peak rate Benchmarking with exact tenures')
        heading.font = Font(bold=True)
        heading.alignment = Alignment(horizontal='center', vertical='center')

        ws.merge_cells(start_row=1, start_column=1, end_row=3, end_column=1)
        label = ws.cell(1, 1, '*Peak Rates & Buckets')
        label.fill = PatternFill('solid', fgColor=DARK_PURPLE)
        label.font = Font(color=WHITE, bold=True)
        label.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

        au_col = columns[AU_BANK]
        ws.merge_cells(start_row=2, start_column=au_col, end_row=3, end_column=au_col)
        au_header = ws.cell(2, au_col, 'AU BANK')
        au_header.fill = PatternFill('solid', fgColor=DARK_PURPLE)
        au_header.font = Font(color=WHITE, bold=True)
        au_header.alignment = Alignment(horizontal='center', vertical='center')

        for group_title, banks, color in GROUPS:
            start = min(columns[bank] for bank in banks)
            end = max(columns[bank] for bank in banks)
            if start != end:
                ws.merge_cells(start_row=2, start_column=start, end_row=2, end_column=end)
            group_cell = ws.cell(2, start, group_title)
            group_cell.fill = PatternFill('solid', fgColor=color)
            group_cell.font = Font(bold=True)
            group_cell.alignment = Alignment(horizontal='center', vertical='center')

        for bank in BANK_ORDER:
            bank_cell = ws.cell(3, columns[bank], bank.title() if bank not in ('SBI', 'HDFC', 'ICICI', 'IDFC', 'RBL', 'DCB') else bank)
            bank_cell.fill = PatternFill('solid', fgColor=GRAY_HEADER)
            bank_cell.font = Font(bold=True)
            bank_cell.alignment = Alignment(horizontal='center', vertical='center')

        row_lookup = {}
        row_rates_map = {}
        for row_number, (tenure_key, tenure) in enumerate(tenure_order, start=4):
            row_lookup[tenure_key] = row_number
            row_rates_map[row_number] = {}
            tenure_cell = ws.cell(row_number, 1, tenure)
            tenure_cell.fill = PatternFill('solid', fgColor=LIGHT_GRAY)
            tenure_cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

        for bank in [AU_BANK] + BANK_ORDER:
            for record in peak_by_bank.get(bank, []):
                tenure_key = canonical_peak_key(record['Tenure'])
                row_number = row_lookup[tenure_key]
                prev = row_rates_map[row_number].get(bank)
                if prev is None or record['Rate'] > prev:
                    row_rates_map[row_number][bank] = record['Rate']

        for row_number, rates_by_bank in row_rates_map.items():
            rank_bounds = top_three_rates(rates_by_bank)
            for bank in [AU_BANK] + BANK_ORDER:
                style_ranked_rate_cell(
                    ws.cell(row_number, columns[bank]),
                    rates_by_bank.get(bank),
                    rank_bounds,
                )

        last_row = max(3, 3 + len(tenure_order))
        for row in ws.iter_rows(min_row=1, max_row=last_row, min_col=1, max_col=last_col):
            for cell in row:
                cell.border = Border(
                    left=THIN_BLACK, right=THIN_BLACK,
                    top=THIN_BLACK, bottom=THIN_BLACK,
                )

        ws.column_dimensions['A'].width = 48
        for column in range(2, last_col + 1):
            ws.column_dimensions[get_column_letter(column)].width = 14
        ws.row_dimensions[1].height = 25
        ws.row_dimensions[2].height = 24
        ws.row_dimensions[3].height = 24
        for row_number in range(4, last_row + 1):
            ws.row_dimensions[row_number].height = 32
        ws.sheet_view.zoomScale = 75

        print(f'{category} peak-rate rows: {len(tenure_order)}')
        for bank in required:
            records = peak_by_bank.get(bank, [])
            if records:
                print(
                    f"  {bank:10} peak={records[0]['Rate']:.2f}% | "
                    + ' | '.join(record['Tenure'] for record in records)
                )
            else:
                print(f'  {bank:10} peak=MISSING')

        return peak_by_bank

    def run_tests():
        assert tenure_bounds('60 months to 120 months') == (1825, 3650)
        assert tenure_bounds('3 years to less than 5 years') == (1095, 1824)
        assert tenure_bounds('5 years and up to 10 years') == (1825, 3650)
        assert FIXED_TENURE_RANGES[3] == ('6 Months 1 Day to less than 12 Months', 181, 364)
        assert FIXED_TENURE_RANGES[4] == ('12 Months', 365, 365)
        assert FIXED_TENURE_RANGES[6] == ('15 Months 1 Day to less than 18 Months', 451, 539)
        assert FIXED_TENURE_RANGES[7] == ('18 Months', 540, 540)
        assert FIXED_TENURE_RANGES[8] == ('18 Months 1 Day to 24 Months', 541, 730)
        assert FIXED_TENURE_RANGES[12] == ('45 Months 1 Day to less than 60 Months', 1351, 1824)
        assert FIXED_TENURE_RANGES[13] == ('60 Months', 1825, 1825)
        assert FIXED_TENURE_RANGES[14] == ('60 Months 1 Day to 120 Months', 1826, 3650)
        special_rows = [
            {'Tenure': '6 Months 1 Day to less than 12 Months', 'RegularRate': '5.25', 'SeniorCitizenRate': '5.75'},
            {'Tenure': '12 Months', 'RegularRate': '6.35', 'SeniorCitizenRate': '6.85'},
            {'Tenure': '15 Months 1 Day to less than 18 Months', 'RegularRate': '6.50', 'SeniorCitizenRate': '7.00'},
            {'Tenure': '18 Months', 'RegularRate': '6.75', 'SeniorCitizenRate': '7.25'},
            {'Tenure': '45 Months 1 Day to less than 60 Months', 'RegularRate': '6.40', 'SeniorCitizenRate': '6.90'},
            {'Tenure': '60 Months', 'RegularRate': '6.90', 'SeniorCitizenRate': '7.40'},
        ]
        special_regular = normalize_records(special_rows, REGULAR_RATE_FIELDS)
        assert maximum_overlapping_rate(special_regular, 181, 364, 'Special pre-12') == 5.25
        assert maximum_overlapping_rate(special_regular, 365, 365, 'Special 12') == 6.35
        assert maximum_overlapping_rate(special_regular, 451, 539, 'Special pre-18') == 6.50
        assert maximum_overlapping_rate(special_regular, 540, 540, 'Special 18') == 6.75
        assert maximum_overlapping_rate(special_regular, 1351, 1824, 'Special pre-60') == 6.40
        assert maximum_overlapping_rate(special_regular, 1825, 1825, 'Special 60') == 6.90
        rows = [{'Tenure': '3 years to less than 5 years', 'RegularRate': '6.30', 'SeniorCitizenRate': '6.80'}, {'Tenure': '5 years and up to 10 years', 'RegularRate': '6.05', 'SeniorCitizenRate': '7.05'}]
        regular = normalize_records(rows, REGULAR_RATE_FIELDS)
        senior = normalize_records(rows, SENIOR_RATE_FIELDS)
        assert maximum_overlapping_rate(regular, 1826, 3650, 'SBI Regular Test') == 6.05
        assert maximum_overlapping_rate(senior, 1826, 3650, 'SBI Senior Test') == 7.05
        print('SBI regular and senior 60-to-120-month tests passed.')

    def create_workbook(bank_files):
        required = BANK_ORDER + [AU_BANK]
        missing = [bank for bank in required if bank not in bank_files]
        if missing:
            raise ValueError('Missing bank CSV files: ' + ', '.join(missing))
        workbook = Workbook()
        workbook.remove(workbook.active)
        regular, regular_norm = build_sheet(workbook, 'Regular Comparison', bank_files, REGULAR_RATE_FIELDS, 'Regular Citizen')
        senior, senior_norm = build_sheet(workbook, 'Senior Citizen Comparison', bank_files, SENIOR_RATE_FIELDS, 'Senior Citizen')
        build_peak_sheet(workbook, 'Regular Peak Rates', bank_files, REGULAR_RATE_FIELDS, 'Regular Citizen')
        build_peak_sheet(workbook, 'Senior Peak Rates', bank_files, SENIOR_RATE_FIELDS, 'Senior Citizen')
        source = workbook.create_sheet('Source Files')
        source.append(['Bank', 'CSV File', 'Rows', 'Regular Slabs', 'Senior Slabs', 'Last Modified'])
        for cell in source[1]:
            cell.fill = PatternFill('solid', fgColor=DARK_PURPLE)
            cell.font = Font(color=WHITE, bold=True)
        for bank in required:
            path, rows = bank_files[bank]
            source.append([bank, path.name, len(rows), len(regular_norm[bank]), len(senior_norm[bank]), datetime.fromtimestamp(path.stat().st_mtime)])
        for column, width in {'A': 18, 'B': 55, 'C': 12, 'D': 16, 'E': 16, 'F': 22}.items():
            source.column_dimensions[column].width = width
        for cell in source['F'][1:]:
            cell.number_format = 'dd-mmm-yyyy hh:mm'
        try:
            workbook.save(RESULT_FILE)
            result = RESULT_FILE
        except PermissionError:
            result = BASE_DIR / f'AU_FD_Rate_Comparison_{datetime.now():%Y%m%d_%H%M%S}.xlsx'
            workbook.save(result)
            print(f'Original workbook locked; created {result}')
        return (result, regular, senior)

    def main():
        run_tests()
        files = load_latest_bank_files()
        print('Detected bank files:')
        for bank in BANK_ORDER + [AU_BANK]:
            print(f"  {bank:10} -> {(files[bank][0].name if bank in files else 'MISSING')}")
        result, regular, senior = create_workbook(files)
        print(f'Regular comparison rows: {len(regular)}')
        print(f'Senior comparison rows: {len(senior)}')
        print(f'Excel created: {result}')

    return main()


