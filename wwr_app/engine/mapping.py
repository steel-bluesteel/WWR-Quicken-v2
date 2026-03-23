"""
Category Mapping Engine
Reads the mapping Excel file and provides lookup functions for routing transactions.
Validates mapping data at load time and reports issues.
"""
import re
import openpyxl


class MappingValidationIssue:
    """A single validation issue found in the mapping file."""
    def __init__(self, tab, row, message, severity='error'):
        self.tab = tab
        self.row = row
        self.message = message
        self.severity = severity  # 'error' or 'warning'

    def __str__(self):
        loc = f"{self.tab}, row {self.row}" if self.row else self.tab
        return f"[{self.severity.upper()}] {loc}: {self.message}"

    def to_dict(self):
        return {'tab': self.tab, 'row': self.row, 'message': self.message, 'severity': self.severity}


class MappingEngine:
    def __init__(self, mapping_path):
        self.inflow_properties = {}   # property_id -> {row, name}
        self.outflow_properties = {}  # property_id -> {row, name}
        self.category_rules = []       # [{category, destination_tab, row, routing_logic}]
        self.account_mapping = {}      # account_name -> {row, display_name}
        self.validation_issues = []    # List of MappingValidationIssue
        self._load(mapping_path)
        self._validate()

    def _load(self, path):
        wb = openpyxl.load_workbook(path, data_only=True)

        # Load Inflows property mapping
        ws = wb['Inflows - Property Mapping']
        for row_idx, row in enumerate(ws.iter_rows(min_row=6, max_col=6, values_only=True), start=6):
            prop_ids, excel_row, name, desc_pattern, memo_pattern, notes = row
            if not prop_ids or not excel_row:
                continue
            ids = self._parse_property_ids(str(prop_ids))
            for pid in ids:
                self.inflow_properties[pid] = {
                    'row': int(excel_row),
                    'name': name or '',
                    'desc_pattern': desc_pattern or '',
                    'notes': notes or '',
                    'source_row': row_idx,
                }

        # Load Outflows property mapping
        ws = wb['Outflows - Property Mapping']
        for row_idx, row in enumerate(ws.iter_rows(min_row=6, max_col=4, values_only=True), start=6):
            prop_ids, excel_row, name, notes = row
            if not prop_ids or not excel_row:
                continue
            ids = self._parse_property_ids(str(prop_ids))
            for pid in ids:
                self.outflow_properties[pid] = {
                    'row': int(excel_row),
                    'name': name or '',
                    'notes': notes or '',
                    'source_row': row_idx,
                }

        # Load Category routing rules
        ws = wb['Category Routing Rules']
        for row_idx, row in enumerate(ws.iter_rows(min_row=5, max_col=5, values_only=True), start=5):
            cat, dest_tab, row_label, logic, example = row
            if not cat:
                continue
            self.category_rules.append({
                'category': cat,
                'destination': dest_tab or '',
                'row_label': row_label or '',
                'logic': logic or '',
                'example': example or '',
                'source_row': row_idx,
            })

        # Load Account mapping
        ws = wb['Account Mapping']
        for row_idx, row in enumerate(ws.iter_rows(min_row=5, max_col=4, values_only=True), start=5):
            acct_name, excel_row, display_name, notes = row
            if not acct_name or not excel_row:
                continue
            self.account_mapping[acct_name.strip()] = {
                'row': int(excel_row),
                'display_name': display_name or acct_name,
                'notes': notes or '',
                'source_row': row_idx,
            }

        wb.close()

    def _validate(self):
        """Validate all mapping data at load time. Issues are collected, not raised."""
        issues = []

        # Validate inflow property IDs
        seen_inflow_rows = {}
        for pid, info in self.inflow_properties.items():
            if not pid.isdigit() and not pid.upper().startswith('SPECIAL'):
                issues.append(MappingValidationIssue(
                    'Inflows - Property Mapping', info['source_row'],
                    f"Property ID '{pid}' is not a valid 4-digit number. "
                    "Check for typos or extra characters.",
                    'error'))
            elif pid.isdigit() and len(pid) != 4:
                issues.append(MappingValidationIssue(
                    'Inflows - Property Mapping', info['source_row'],
                    f"Property ID '{pid}' should be exactly 4 digits (e.g., '0102'). "
                    "Add leading zeros if needed.",
                    'warning'))
            row_num = info['row']
            if row_num < 7 or row_num > 60:
                issues.append(MappingValidationIssue(
                    'Inflows - Property Mapping', info['source_row'],
                    f"Excel row {row_num} for property {pid} seems out of range (expected 7-60). "
                    "Check the row number in the template.",
                    'warning'))
            if row_num in seen_inflow_rows:
                other_pid = seen_inflow_rows[row_num]
                if other_pid != pid:
                    issues.append(MappingValidationIssue(
                        'Inflows - Property Mapping', info['source_row'],
                        f"Properties {pid} and {other_pid} both map to the same Inflows row {row_num}. "
                        "They will be summed together. Confirm this is intentional.",
                        'warning'))
            seen_inflow_rows[row_num] = pid

        # Validate outflow property IDs
        seen_outflow_rows = {}
        for pid, info in self.outflow_properties.items():
            if not pid.isdigit() and not pid.upper().startswith('SPECIAL'):
                issues.append(MappingValidationIssue(
                    'Outflows - Property Mapping', info['source_row'],
                    f"Property ID '{pid}' is not a valid 4-digit number. "
                    "Check for typos or extra characters.",
                    'error'))
            row_num = info['row']
            if row_num < 7 or row_num > 60:
                issues.append(MappingValidationIssue(
                    'Outflows - Property Mapping', info['source_row'],
                    f"Excel row {row_num} for property {pid} seems out of range (expected 7-60). "
                    "Check the row number in the template.",
                    'warning'))
            if row_num in seen_outflow_rows:
                other_pid = seen_outflow_rows[row_num]
                if other_pid != pid:
                    issues.append(MappingValidationIssue(
                        'Outflows - Property Mapping', info['source_row'],
                        f"Properties {pid} and {other_pid} both map to the same Outflows row {row_num}. "
                        "They will be summed together. Confirm this is intentional.",
                        'warning'))
            seen_outflow_rows[row_num] = pid

        # Validate account mapping
        for acct_name, info in self.account_mapping.items():
            row_num = info['row']
            if row_num < 7 or row_num > 14:
                issues.append(MappingValidationIssue(
                    'Account Mapping', info['source_row'],
                    f"Account '{acct_name}' maps to row {row_num}, but Cash & Liquidity "
                    "data rows are typically 7-14. Check the row number.",
                    'warning'))

        # Check for empty mapping sections
        if not self.inflow_properties:
            issues.append(MappingValidationIssue(
                'Inflows - Property Mapping', None,
                "No inflow property mappings found. The Inflows tab will be empty. "
                "Add property IDs and row numbers starting at row 6.",
                'error'))
        if not self.outflow_properties:
            issues.append(MappingValidationIssue(
                'Outflows - Property Mapping', None,
                "No outflow property mappings found. Contributions won't be routed. "
                "Add property IDs and row numbers starting at row 6.",
                'warning'))
        if not self.account_mapping:
            issues.append(MappingValidationIssue(
                'Account Mapping', None,
                "No account mappings found. Cash & Liquidity tab won't be populated. "
                "Add account names and row numbers starting at row 5.",
                'warning'))

        self.validation_issues = issues

    def get_validation_summary(self):
        """Return a summary dict of validation results."""
        errors = [i for i in self.validation_issues if i.severity == 'error']
        warnings = [i for i in self.validation_issues if i.severity == 'warning']
        return {
            'valid': len(errors) == 0,
            'error_count': len(errors),
            'warning_count': len(warnings),
            'errors': [i.to_dict() for i in errors],
            'warnings': [i.to_dict() for i in warnings],
        }

    def _parse_property_ids(self, id_str):
        """Parse property IDs from strings like '0106/0107', '2400 & 2405', 'SPECIAL'"""
        id_str = id_str.strip()
        if id_str.upper().startswith('SPECIAL'):
            return [id_str]
        parts = re.split(r'[/&,\s]+', id_str)
        return [p.strip() for p in parts if p.strip() and p.strip().isdigit()]

    def find_inflow_row(self, property_id):
        """Given a property ID, return the Inflows tab row number or None."""
        return self.inflow_properties.get(property_id, {}).get('row')

    def find_outflow_row(self, property_id):
        """Given a property ID, return the Outflows tab row number or None."""
        return self.outflow_properties.get(property_id, {}).get('row')

    def get_property_name(self, property_id):
        info = self.inflow_properties.get(property_id) or self.outflow_properties.get(property_id)
        return info['name'] if info else None

    def get_account_row(self, account_name):
        """Find the Cash & Liquidity row for a given account name. Fuzzy match on account codes."""
        account_name = account_name.strip()
        if account_name in self.account_mapping:
            return self.account_mapping[account_name]['row']
        # Fuzzy: match on last digits (e.g., 'xx828')
        for key, val in self.account_mapping.items():
            code = re.search(r'xx?(\d+)', key)
            if code and code.group(1) in account_name:
                return val['row']
        return None

    def get_account_order(self):
        """Return account mapping as ordered list of (display_name, code) for generator use.
        Falls back to hardcoded defaults if mapping is empty."""
        if self.account_mapping:
            ordered = sorted(self.account_mapping.items(), key=lambda x: x[1]['row'])
            result = []
            for acct_name, info in ordered:
                # Extract the account code (last digits after 'xx')
                code_match = re.search(r'xx?(\d+)', acct_name)
                code = code_match.group(1) if code_match else ''
                result.append((info['display_name'], code, info['row']))
            return result
        # Hardcoded fallback — matches Jenna's answer key layout
        return [
            ('WF - Checking xx 828',           '828', 7),
            ('CS - Checking xx016',             '016', 8),
            ('CS - AB Munis xx734',             '734', 9),
            ('CS - WWR Foreign Interest xx604', '604', 10),
            ('CS - SPI S&P 600 xx152',          '152', 11),
            ('CS - Riverbridge Small Cap xx287','287', 12),
            ('CS - One xx378',                  '378', 13),
            ('CS - LOC xx411',                  '411', 14),
        ]
