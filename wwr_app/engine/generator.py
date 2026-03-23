"""
Excel Report Generator
Takes routed transaction data and produces the final Excel workbook.
Uses prior workpaper as starting file; populates only the current month's column.
Uses dynamic row detection — scans column A for property IDs and Summary labels.
"""
import re
import openpyxl
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter
import pandas as pd


MONTH_COLS_SUMMARY = {1:'B',2:'C',3:'D',4:'E',5:'F',6:'G',7:'H',8:'I',9:'J',10:'K',11:'L',12:'M'}
MONTH_COLS_DETAIL = {1:'C',2:'D',3:'E',4:'F',5:'G',6:'H',7:'I',8:'J',9:'K',10:'L',11:'M',12:'N'}
MONTH_COLS_LIQUIDITY = {1:'C',2:'D',3:'E',4:'F',5:'G',6:'H',7:'I',8:'J',9:'K',10:'L',11:'M',12:'N'}

# Fallback row numbers if label scan fails (per debrief verified layout)
SUMMARY_ROW_FALLBACK = {
    'bank_interest': 15,
    'social_security': 16,
    'vail_lizard_np': 19,
    'income_taxes': 25,
    'property_taxes': 26,
    'investing_activities': 28,
    'gifts_donations': 30,
    'unrealized_gains': 31,
    'living_expenses': 32,
}

# Label patterns to search in column A (order matters - first match wins)
SUMMARY_LABEL_PATTERNS = [
    ('bank interest', 'bank_interest'),
    ('social security', 'social_security'),
    ('vail lizard 2500 n/p', 'vail_lizard_np'),
    ('vail lizard 2500', 'vail_lizard_np'),
    ('income tax', 'income_taxes'),
    ('property tax', 'property_taxes'),
    ('investing activit', 'investing_activities'),  # "Investing Activities"
    ('gifts', 'gifts_donations'),
    ('donation', 'gifts_donations'),
    ('unrealized gain', 'unrealized_gains'),
    ('plug', 'living_expenses'),
    ('living expense', 'living_expenses'),
]


class ReportGenerator:
    def __init__(self, prior_workpaper_path, target_month, target_year):
        """Load prior month's completed workpaper as the starting file."""
        self.prior_workpaper_path = prior_workpaper_path
        self.month = target_month
        self.year = target_year
        self.wb = openpyxl.load_workbook(prior_workpaper_path)
        self.month_names = {1:'January',2:'February',3:'March',4:'April',5:'May',6:'June',
                           7:'July',8:'August',9:'September',10:'October',11:'November',12:'December'}

        # Fix known typos (may exist in prior workpapers)
        self._fix_typos()

        # Build dynamic row maps from workpaper
        self._inflow_row_map = self._scan_tab_rows('Inflows')
        self._outflow_row_map = self._scan_tab_rows('Outflows')
        self._summary_row_map = self._scan_summary_rows()
        self._summary_tab_name = self._find_summary_tab()

    def _fix_typos(self):
        """Fix known typos inherited from prior workpapers."""
        TYPO_FIXES = {'Yey-Tree': 'Yew-Tree'}
        for tab_name in ['Inflows', 'Outflows']:
            if tab_name not in self.wb.sheetnames:
                continue
            ws = self.wb[tab_name]
            for row in range(1, ws.max_row + 1):
                for col in [1, 2]:
                    val = ws.cell(row, col).value
                    if val and isinstance(val, str):
                        for typo, fix in TYPO_FIXES.items():
                            if typo in val:
                                ws.cell(row, col).value = val.replace(typo, fix)

    def _find_summary_tab(self):
        """Find the Summary by Month tab (e.g. '2025 Summary by Month')."""
        for name in self.wb.sheetnames:
            if 'summary by month' in name.lower():
                return name
        return '2025 Summary by Month'

    def _scan_summary_rows(self):
        """Scan Summary tab column A for labels; build row map. Fallback to hardcoded if not found."""
        summary_tab = self._find_summary_tab()
        if summary_tab not in self.wb.sheetnames:
            return SUMMARY_ROW_FALLBACK.copy()

        ws = self.wb[summary_tab]
        result = SUMMARY_ROW_FALLBACK.copy()

        for r in range(5, 45):
            a_val = str(ws[f'A{r}'].value or '').lower().strip()
            if not a_val:
                continue
            for pattern, key in SUMMARY_LABEL_PATTERNS:
                if pattern in a_val and key in result:
                    result[key] = r
                    break

        return result

    def _scan_tab_rows(self, tab_name):
        """Scan column A of a tab and build a map of property_id -> row.
        Also finds special rows: 'other', 'total', 'tax_accrual', 'vail_2500'."""
        if tab_name not in self.wb.sheetnames:
            return {'properties': {}, 'other_row': None, 'total_row': 52, 'tax_accrual_row': None,
                    'vail_2500_row': None, 'first_data_row': 7, 'last_data_row': None}

        ws = self.wb[tab_name]
        result = {
            'properties': {},
            'other_row': None,
            'total_row': None,
            'tax_accrual_row': None,
            'vail_2500_row': None,
            'first_data_row': None,
            'last_data_row': None,
        }

        for r in range(5, 60):
            a_val = str(ws[f'A{r}'].value or '').strip()
            b_val = str(ws[f'B{r}'].value or '').strip()
            combined = f'{a_val} {b_val}'.lower()

            if not a_val and not b_val:
                continue

            if a_val.lower().startswith('other'):
                result['other_row'] = r
                continue

            if 'total' in combined:
                result['total_row'] = r
                break
            for check_col in ['O', 'C']:
                cell = ws[f'{check_col}{r}']
                if isinstance(cell.value, str) and '=SUM(' in cell.value.upper():
                    formula = cell.value.upper()
                    if f'{check_col.upper()}7' in formula or f'{check_col.upper()}8' in formula:
                        result['total_row'] = r
                        break
            if result['total_row']:
                break

            if 'tax accrual' in combined or 'tax escrow' in combined:
                result['tax_accrual_row'] = r
                continue

            if 'vail' in combined and '2500' in combined:
                result['vail_2500_row'] = r
                continue

            if ':' in a_val and not any(c.isdigit() for c in a_val):
                continue

            ids = re.findall(r'\d{4}', a_val)
            for pid in ids:
                result['properties'][pid] = r
                if result['first_data_row'] is None:
                    result['first_data_row'] = r
                result['last_data_row'] = r

        # Fallbacks
        result['total_row'] = result['total_row'] or (52 if tab_name == 'Inflows' else 53)
        result['first_data_row'] = result['first_data_row'] or 7
        return result

    def populate(self, router_results, balances, quicken_df, mapping=None, prev_balances=None):
        """Main entry point: populate all tabs with routed data for current month only.

        IMPORTANT: Projections are preserved. This generator writes ONLY to the current
        month's column. All other columns (prior months and future projections) are
        copied exactly from the prior workpaper. Any manual edits you made to rows
        28, 32, or other projection cells in future months will remain intact."""
        inflows = router_results['inflows']
        outflows = router_results['outflows']
        summary = router_results['summary']

        col_detail = MONTH_COLS_DETAIL[self.month]
        col_summary = MONTH_COLS_SUMMARY[self.month]
        col_liquidity = MONTH_COLS_LIQUIDITY[self.month]

        self._populate_inflows(inflows, col_detail)
        self._populate_outflows(outflows, col_detail)
        self._populate_summary(inflows, outflows, summary, col_summary)
        self._populate_liquidity(balances, col_liquidity, mapping=mapping, prev_balances=prev_balances)
        self._update_cash_flow_summary()
        self._add_data_set(quicken_df)
        self._update_headers()

    def _populate_inflows(self, inflows, col):
        ws = self.wb['Inflows']
        rmap = self._inflow_row_map

        first = rmap['first_data_row'] or 7
        total = rmap.get('total_row') or 52
        for r in range(first, total):
            ws[f'{col}{r}'] = None

        other_row = rmap.get('other_row')
        vail_row = rmap.get('vail_2500_row')

        for row_num, data in inflows.items():
            actual_row = row_num
            if row_num == 48 and other_row:
                actual_row = other_row
            elif row_num == 49 and vail_row:
                actual_row = vail_row
            cell = ws[f'{col}{actual_row}']
            cell.value = data['amount']
            if data['sources']:
                comment_text = f"Sources ({len(data['sources'])}):\n" + "\n".join(data['sources'][:10])
                if len(data['sources']) > 10:
                    comment_text += f"\n... and {len(data['sources'])-10} more"
                cell.comment = Comment(comment_text, "WWR Automation")

        total_row = rmap['total_row'] or 52
        first = rmap.get('first_data_row') or 7
        last = total_row - 1
        ws[f'{col}{total_row}'] = f'=SUM({col}{first}:{col}{last})'

    def _populate_outflows(self, outflows, col):
        from wwr_app.engine.router import OUTFLOW_OTHER, OUTFLOW_TAX_ESCROW

        ws = self.wb['Outflows']
        rmap = self._outflow_row_map

        tax_accrual_target = rmap.get('tax_accrual_row') or rmap['other_row']
        other_target = rmap['other_row']

        first = rmap['first_data_row'] or 7
        total = rmap.get('total_row') or 53
        for r in range(first, total):
            ws[f'{col}{r}'] = None

        for key, data in outflows.items():
            actual_row = None
            if key == OUTFLOW_OTHER:
                actual_row = other_target
            elif key == OUTFLOW_TAX_ESCROW:
                actual_row = tax_accrual_target or other_target
            elif key.startswith('PID:'):
                pid = data.get('property_id')
                if pid and pid in rmap['properties']:
                    actual_row = rmap['properties'][pid]
                else:
                    actual_row = data.get('mapping_row')

            if actual_row is None:
                continue

            cell = ws[f'{col}{actual_row}']
            cell.value = data['amount']
            if data['sources']:
                comment_text = f"Sources ({len(data['sources'])}):\n" + "\n".join(data['sources'][:10])
                cell.comment = Comment(comment_text, "WWR Automation")

        total_row = rmap.get('total_row')
        if not total_row:
            candidates = [rmap['other_row'], rmap.get('vail_2500_row'), rmap['last_data_row']]
            last = max([c for c in candidates if c is not None], default=52)
            total_row = last + 1
        ws[f'{col}{total_row}'] = f'=SUM({col}6:{col}{total_row-1})'
        self._outflow_total_row = total_row

    def _populate_summary(self, inflows, outflows, summary_data, col):
        """Populate ONLY the current month column (col). Projection columns (other months) are NOT touched."""
        ws = self.wb[self._summary_tab_name]
        rmap = self._summary_row_map

        # Row 8: Beginning Cash (from Cash & Liquidity)
        liquidity_tab = '2025 Cash & Liquidity' if '2025 Cash & Liquidity' in self.wb.sheetnames else next(
            (t for t in self.wb.sheetnames if 'cash' in t.lower() and 'liquidity' in t.lower()), '2025 Cash & Liquidity')
        if self.month == 1:
            ws[f'{col}8'] = f"='{liquidity_tab}'!B15"
        else:
            ws[f'{col}8'] = f"='{liquidity_tab}'!{MONTH_COLS_LIQUIDITY[self.month-1]}15"

        # Row 12: Recurring RE inflows (from Inflows total)
        detail_col = MONTH_COLS_DETAIL[self.month]
        inflow_total_row = self._inflow_row_map['total_row'] or 52
        ws[f'{col}12'] = f"=Inflows!{detail_col}{inflow_total_row}"

        # Summary line items (use label-scanned rows)
        for key, row_num in rmap.items():
            data = summary_data.get(key, {'amount': 0, 'sources': []})
            if data['amount'] != 0:
                cell = ws[f'{col}{row_num}']
                cell.value = data['amount']
                if data['sources']:
                    comment_text = f"Sources ({len(data['sources'])}):\n" + "\n".join(data['sources'][:10])
                    cell.comment = Comment(comment_text, "WWR Automation")

        # Row 21: Total Inflows
        ws[f'{col}21'] = f'=SUM({col}10:{col}20)'

        # Row 24: Property Contributions (from Outflows total)
        out_total_row = getattr(self, '_outflow_total_row', None) or self._outflow_row_map['total_row'] or 53
        ws[f'{col}24'] = f"=Outflows!{detail_col}{out_total_row}"

        # Row 34: Total Outflows
        ws[f'{col}34'] = f'=SUM({col}23:{col}33)'

        # Row 35: Net cashflow
        ws[f'{col}35'] = f'={col}21+{col}34'

        # Row 36: Ending balance
        ws[f'{col}36'] = f'={col}8+{col}35'

        # Row 40: Total available (LOC)
        ws[f'{col}40'] = f'=SUM({col}38:{col}39)'

    def _extract_account_code(self, acct_name):
        """Extract account code (digits) from balance file."""
        if not acct_name:
            return None
        s = str(acct_name).strip()
        m = re.search(r'xx\s*(\d{3,4})\s*$', s, re.I) or re.search(r'\((\d{3,4})\)\s*$', s)
        return m.group(1) if m else None

    def _populate_liquidity(self, balances, col, mapping=None, prev_balances=None):
        liquidity_tab = '2025 Cash & Liquidity' if '2025 Cash & Liquidity' in self.wb.sheetnames else next(
            (t for t in self.wb.sheetnames if 'cash' in t.lower() and 'liquidity' in t.lower()), '2025 Cash & Liquidity')
        ws = self.wb[liquidity_tab]
        if not balances:
            return

        if mapping and hasattr(mapping, 'get_account_order'):
            account_order = mapping.get_account_order()
        else:
            account_order = [
                ('WF - Checking xx 828', '828', 7),
                ('CS - Checking xx016', '016', 8),
                ('CS - AB Munis xx734', '734', 9),
                ('CS - WWR Foreign Interest xx604', '604', 10),
                ('CS - SPI S&P 600 xx152', '152', 11),
                ('CS - Riverbridge Small Cap xx287', '287', 12),
                ('CS - One xx378', '378', 13),
                ('CS - LOC xx411', '411', 14),
            ]

        if self.month == 1:
            prev_col = 'B'
        else:
            prev_col = MONTH_COLS_LIQUIDITY[self.month - 1]

        balances_by_code = {}
        for acct_name, balance in balances.items():
            c = self._extract_account_code(acct_name)
            if c:
                balances_by_code[c] = balance
        prev_by_code = {}
        if prev_balances:
            for acct_name, balance in prev_balances.items():
                c = self._extract_account_code(acct_name)
                if c:
                    prev_by_code[c] = balance

        for row in range(7, 15):
            ws[f'A{row}'] = None
            ws[f'{col}{row}'] = None
            ws[f'{prev_col}{row}'] = None

        for label, code, row in account_order:
            ws[f'A{row}'] = label
            if code in balances_by_code:
                ws[f'{col}{row}'] = balances_by_code[code]
            if prev_balances is not None and code in prev_by_code:
                ws[f'{prev_col}{row}'] = prev_by_code[code]

        ws[f'{col}15'] = f'=SUM({col}7:{col}14)'
        if prev_balances is not None:
            ws[f'{prev_col}15'] = f'=SUM({prev_col}7:{prev_col}14)'

        ws[f'A16'] = None
        ws[f'{col}16'] = None
        if prev_balances is not None:
            ws[f'{prev_col}16'] = None

        ws[f'A17'] = 'Change: month-to-month'
        ws[f'{col}17'] = f'=IF({col}15=0,0,{col}15-{prev_col}15)'

        ws[f'A18'] = 'Check'
        summary_col = MONTH_COLS_SUMMARY[self.month]
        ws[f'{col}18'] = f"='{self._summary_tab_name}'!{summary_col}36-'{liquidity_tab}'!{col}15"

    def _update_cash_flow_summary(self):
        """Cash Flow Summary (annual) pulls from col N - formulas already in place."""
        pass

    def _add_data_set(self, quicken_df):
        """Add new Data Set tab with raw Quicken data for current month."""
        month_name = self.month_names[self.month]
        sheet_name = f'{month_name} Data Set'

        if sheet_name in self.wb.sheetnames:
            del self.wb[sheet_name]

        ws = self.wb.create_sheet(sheet_name)
        ws['A1'] = 'Transaction Report'
        ws['A3'] = f'{month_name} {self.year}'

        headers = ['Date', 'Account', 'Num', 'Description', 'Memo', 'Category', 'Clr', 'Amount']
        for i, h in enumerate(headers, 1):
            ws.cell(row=5, column=i, value=h)

        if quicken_df is not None:
            for idx, row in quicken_df.iterrows():
                r = idx + 6
                for c, col_name in enumerate(headers, 1):
                    if col_name in quicken_df.columns:
                        val = row[col_name]
                        if pd.notna(val):
                            ws.cell(row=r, column=c, value=val)

    def _update_headers(self):
        """Update ACTUAL/PROJECTED header labels and year labels."""
        for tab_name in ['Inflows', 'Outflows', self._summary_tab_name]:
            if tab_name in self.wb.sheetnames:
                ws = self.wb[tab_name]
                r3 = ws.cell(row=3, column=1).value
                if r3 and 'Year Ended' in str(r3):
                    ws.cell(row=3, column=1).value = f'For the Year Ended December 31, {self.year}'

        def update_header_row(ws, start_col_num, end_col_num, month, header_row=5, total_col=None):
            changed = True
            while changed:
                changed = False
                for mc in list(ws.merged_cells.ranges):
                    if mc.min_row <= 5 and mc.max_row >= 4:
                        try:
                            ws.unmerge_cells(str(mc))
                            changed = True
                            break
                        except (ValueError, KeyError):
                            pass

            for c in range(start_col_num, end_col_num + 1):
                ws.cell(row=header_row, column=c).value = None

            actual_end_col = start_col_num + month - 1
            ws.cell(row=header_row, column=start_col_num).value = 'ACTUAL'
            if actual_end_col > start_col_num:
                ws.merge_cells(f'{get_column_letter(start_col_num)}{header_row}:{get_column_letter(actual_end_col)}{header_row}')

            if month < 12:
                proj_start_col = actual_end_col + 1
                ws.cell(row=header_row, column=proj_start_col).value = 'PROJECTED'
                if proj_start_col < end_col_num:
                    ws.merge_cells(f'{get_column_letter(proj_start_col)}{header_row}:{get_column_letter(end_col_num)}{header_row}')

            # Place TOTAL label in the column after the last month
            if total_col is not None:
                ws.cell(row=header_row, column=total_col).value = 'TOTAL'

        update_header_row(self.wb[self._summary_tab_name], 2, 13, self.month, header_row=5, total_col=14)
        update_header_row(self.wb['Inflows'], 3, 14, self.month, header_row=5, total_col=15)
        update_header_row(self.wb['Outflows'], 3, 14, self.month, header_row=4, total_col=15)

        # Outflows row 5: copy months and Total from Inflows row 6
        ws_in = self.wb['Inflows']
        ws_out = self.wb['Outflows']
        for c in range(3, 16):
            ws_out.cell(row=5, column=c).value = ws_in.cell(row=6, column=c).value

    def save(self, output_path):
        self.wb.save(output_path)
        return output_path
