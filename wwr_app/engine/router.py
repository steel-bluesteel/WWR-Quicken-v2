"""
Transaction Router
Routes parsed Quicken transactions to the correct Excel destinations.

The router categorizes transactions and assigns them to:
- Inflows (by property ID → row resolved dynamically by generator from workpaper)
- Outflows (by property ID → row resolved dynamically by generator from workpaper)
- Summary line items (bank interest, taxes, etc.)
- Unmatched (for human review)

The router stores property IDs; the generator scans the workpaper at generation
time to find the actual row for each property.
"""
import re

from wwr_app.engine.workpaper_layout import coerce_property_id

# Special row markers for non-property outflows
OUTFLOW_OTHER = 'OTHER'           # "Other:" row
OUTFLOW_TAX_ESCROW = 'TAX_ESCROW' # "RE Tax accrual" row

# Special row markers for non-property inflows
INFLOW_OTHER = 'INFLOW_OTHER'         # "Other:" row (tax escrow positive, etc.)
INFLOW_VAIL_2500 = 'INFLOW_VAIL_2500' # Vail Lizard 2500 row


class TransactionRouter:
    def __init__(self, mapping_engine, workpaper_property_ids=None):
        """
        mapping_engine: MappingEngine
        workpaper_property_ids: optional {'inflow': set[str], 'outflow': set[str]} of normalized 4-digit IDs
            present in column A of the prior workpaper. When set, transactions that map by property ID but
            lack that ID on the workpaper are sent to unmatched with fix instructions.
        """
        self.mapping = mapping_engine
        self._wp_property_ids = workpaper_property_ids
        self.inflows = {}          # row_num -> {amount, sources:[]}
        self.outflows = {}         # key -> {amount, sources:[], property_id:str}
                                   # key is either a row_num or special marker string
        self.summary = {
            'bank_interest': {'amount': 0, 'sources': []},       # Row 15
            'social_security': {'amount': 0, 'sources': []},     # Row 16
            'vail_lizard_np': {'amount': 0, 'sources': []},      # Row 19
            'income_taxes': {'amount': 0, 'sources': []},        # Row 25
            'property_taxes': {'amount': 0, 'sources': []},      # Row 26
            'investing_activities': {'amount': 0, 'sources': []},# Row 28
            'gifts_donations': {'amount': 0, 'sources': []},     # Row 30
            'unrealized_gains': {'amount': 0, 'sources': []},    # Row 31
            'living_expenses': {'amount': 0, 'sources': []},     # Row 32
        }
        self.unmatched = []
        self.skipped = []   # Internal transfers etc., with reason
        self.warnings = []  # Routed but flagged (e.g. missing category)

    def _workpaper_has_property(self, property_id, flow_kind):
        if not self._wp_property_ids:
            return True
        n = coerce_property_id(property_id)
        if not n:
            return True
        return n in self._wp_property_ids.get(flow_kind, set())

    def _mapping_info_for_pid(self, property_id, flow_kind):
        bucket = self.mapping.inflow_properties if flow_kind == 'inflow' else self.mapping.outflow_properties
        if property_id in bucket:
            return bucket[property_id]
        n = coerce_property_id(property_id)
        if n and n in bucket:
            return bucket[n]
        if n:
            for k, v in bucket.items():
                if k.isdigit() and coerce_property_id(k) == n:
                    return v
        return {}

    def _unmatched_workpaper_row(self, txn, flow_kind, _mapping_row=None):
        tab_label = 'Inflows' if flow_kind == 'inflow' else 'Outflows'
        pid = txn.get('property_id')
        norm = coerce_property_id(pid) or str(pid or '')
        info = self._mapping_info_for_pid(pid, flow_kind)
        name = (info.get('name') or '').strip()
        example = f'{name} ({norm})' if name else f'Description ({norm})'
        cat = txn.get('category', '') or ''
        desc = txn.get('description', '') or ''
        memo = txn.get('memo', '') or ''
        amount = txn.get('amount', 0)
        source_info = f"{txn['date']}: {desc} ({cat}) ${amount:,.2f}"
        self.unmatched.append({
            'date': str(txn['date']),
            'description': desc,
            'category': cat,
            'memo': memo,
            'amount': amount,
            'property_id': pid,
            'source': source_info,
            'reason': '',
            'unmatched_code': 'workpaper_row_missing',
            'workpaper_fix': {
                'flow_kind': flow_kind,
                'tab_label': tab_label,
                'property_id': norm,
                'property_name': name,
                'column_a_example': example,
            },
        })

    def route_all(self, transactions):
        for txn in transactions:
            self._route_one(txn)

    def _route_one(self, txn):
        cat = txn.get('category', '') or ''
        desc = txn.get('description', '') or ''
        memo = txn.get('memo', '') or ''
        amount = txn.get('amount', 0)
        prop_id = txn.get('property_id')

        source_info = f"{txn['date']}: {desc} ({cat}) ${amount:,.2f}"

        # 0. MISSING CATEGORY — try to route by property ID and flag regardless
        if not cat or cat == 'nan':
            # Attempt fuzzy property match from description
            if not prop_id:
                prop_id = self._fuzzy_match_property(desc)
                if prop_id:
                    txn['property_id'] = prop_id
            if prop_id:
                if amount >= 0:
                    if self.mapping.has_inflow_property(prop_id):
                        if not self._workpaper_has_property(prop_id, 'inflow'):
                            self._unmatched_workpaper_row(txn, 'inflow', None)
                            return
                        self._add_inflow_by_pid(prop_id, amount, source_info)
                        self._flag_missing_category(txn, 'Routed by property ID but category is missing in Quicken export')
                        return
                else:
                    if self.mapping.has_outflow_property(prop_id):
                        if not self._workpaper_has_property(prop_id, 'outflow'):
                            self._unmatched_workpaper_row(txn, 'outflow', None)
                            return
                        self._add_outflow_by_pid(prop_id, amount, source_info)
                        self._flag_missing_category(txn, 'Routed by property ID but category is missing in Quicken export')
                        return
            # Could not route — send to unmatched
            self.unmatched.append({
                'date': str(txn['date']),
                'description': desc,
                'category': cat,
                'memo': memo,
                'amount': amount,
                'property_id': prop_id,
                'source': source_info,
                'reason': 'Missing category in Quicken export and no property ID to fall back on',
            })
            return

        # 1. SKIP internal transfers (bracket-enclosed categories)
        if cat.startswith('['):
            self.skipped.append({
                'date': str(txn['date']) if txn.get('date') else '',
                'description': desc,
                'category': cat,
                'amount': amount,
                'reason': 'Internal transfer (excluded by design—nets to zero)',
            })
            return

        # 2. PROPERTY DISTRIBUTIONS (Other Inc with property ID and positive amount)
        # Fallback: try to extract property ID from description text if regex didn't find (XXXX)
        if not prop_id and cat in ('Other Inc', 'Other Income (Business)'):
            prop_id = self._fuzzy_match_property(desc)
            if prop_id:
                txn['property_id'] = prop_id

        if prop_id and cat in ('Other Inc', 'Other Income (Business)'):
            # Special case: Vail Lizard 2500
            if prop_id == '2500' or (prop_id == '2425' and 'vail' in desc.lower()):
                # Other Inc for 2500 goes to Inflows Vail 2500 special row
                self._add_inflow_special(INFLOW_VAIL_2500, amount, source_info)
                return

            if amount >= 0:
                if self.mapping.has_inflow_property(prop_id):
                    if not self._workpaper_has_property(prop_id, 'inflow'):
                        self._unmatched_workpaper_row(txn, 'inflow', None)
                        return
                    self._add_inflow_by_pid(prop_id, amount, source_info)
                    return
            else:
                # Negative amount with property ID = contribution (outflow)
                if self.mapping.has_outflow_property(prop_id):
                    if not self._workpaper_has_property(prop_id, 'outflow'):
                        self._unmatched_workpaper_row(txn, 'outflow', None)
                        return
                    self._add_outflow_by_pid(prop_id, amount, source_info)
                    return

        # 3. INTEREST INCOME
        if 'Interest Inc' in cat:
            if 'vail lizard 2500' in desc.lower():
                # Vail Lizard 2500 interest -> Summary row 19 ONLY (not inflows)
                self.summary['vail_lizard_np']['amount'] += amount
                self.summary['vail_lizard_np']['sources'].append(source_info)
                return
            else:
                # General interest -> Bank Interest (Summary Row 15)
                self.summary['bank_interest']['amount'] += amount
                self.summary['bank_interest']['sources'].append(source_info)
                return

        # 4. INTEREST AND DIVIDENDS (Other Inc without property ID)
        if cat in ('Other Inc', 'Other Income (Business)') and not prop_id:
            if 'interest and dividends' in desc.lower():
                self.summary['bank_interest']['amount'] += amount
                self.summary['bank_interest']['sources'].append(source_info)
                return
            if 'social security' in desc.lower():
                self.summary['social_security']['amount'] += amount
                self.summary['social_security']['sources'].append(source_info)
                return
            if 'vail lizard 2500' in desc.lower():
                self.summary['vail_lizard_np']['amount'] += amount
                self.summary['vail_lizard_np']['sources'].append(source_info)
                return

        # 5. MISC category - complex routing
        if cat == 'Misc.' or cat == 'Misc. Expense (Business)':
            if 'gain/loss on investments' in desc.lower():
                self.summary['unrealized_gains']['amount'] += amount
                self.summary['unrealized_gains']['sources'].append(source_info)
                return
            if 'tax escrow' in desc.lower():
                if amount >= 0:
                    self._add_inflow_special(INFLOW_OTHER, amount, source_info)
                else:
                    self._add_outflow_special(OUTFLOW_TAX_ESCROW, amount, source_info)
                return
            # If the transaction has a property ID, route by property before falling
            # through to living expenses. This catches contributions categorized as
            # "Misc." in Quicken (e.g., 1919 Street $2M contribution in April).
            if prop_id:
                if amount >= 0:
                    if self.mapping.has_inflow_property(prop_id):
                        if not self._workpaper_has_property(prop_id, 'inflow'):
                            self._unmatched_workpaper_row(txn, 'inflow', None)
                            return
                        self._add_inflow_by_pid(prop_id, amount, source_info)
                        self._flag_missing_category(txn, 'Misc. category with property ID — routed by property, verify categorization in Quicken')
                        return
                else:
                    if self.mapping.has_outflow_property(prop_id):
                        if not self._workpaper_has_property(prop_id, 'outflow'):
                            self._unmatched_workpaper_row(txn, 'outflow', None)
                            return
                        self._add_outflow_by_pid(prop_id, amount, source_info)
                        self._flag_missing_category(txn, 'Misc. category with property ID — routed by property, verify categorization in Quicken')
                        return
            # Everything else in Misc = living expenses / plug line
            self.summary['living_expenses']['amount'] += amount
            self.summary['living_expenses']['sources'].append(source_info)
            return

        # 6. TAX categories
        if cat == 'Tax:Fed' or cat == 'Tax:State' or cat == 'Tax':
            # Plain "Tax" with a property ID is likely a contribution mislabeled in
            # Quicken (e.g., Tshoppes "Contribution" categorized as "Tax").
            # Route by property and flag it; Tax:Fed and Tax:State are always income taxes.
            if cat == 'Tax' and prop_id:
                if self.mapping.has_outflow_property(prop_id):
                    if not self._workpaper_has_property(prop_id, 'outflow'):
                        self._unmatched_workpaper_row(txn, 'outflow', None)
                        return
                    self._add_outflow_by_pid(prop_id, amount, source_info)
                    self._flag_missing_category(txn, '"Tax" category with property ID — routed as contribution, verify categorization in Quicken')
                    return
            self.summary['income_taxes']['amount'] += amount
            self.summary['income_taxes']['sources'].append(source_info)
            return

        if cat == 'Tax:Property Tax':
            if 'tax escrow' in desc.lower():
                # Tax Escrow: inflows to Inflows "Other:" row; outflows to Outflows "RE Tax accrual"
                if amount >= 0:
                    self._add_inflow_special(INFLOW_OTHER, amount, source_info)
                else:
                    self._add_outflow_special(OUTFLOW_TAX_ESCROW, amount, source_info)
                return
            self.summary['property_taxes']['amount'] += amount
            self.summary['property_taxes']['sources'].append(source_info)
            return

        # 7. BANK FEES
        if 'Fees & Charges' in cat:
            self.summary['investing_activities']['amount'] += amount
            self.summary['investing_activities']['sources'].append(source_info)
            return

        # 8. LIVING EXPENSES catch-all
        if cat in ('Bills & Utilities:Credit Card Payment', 'Home:Home Insurance',
                   'Travel', 'Health & Fitness:Sports', 'Personal Care',
                   'Personal Residence', 'Prof and Legal Fees', 'Cash & ATM'):
            self.summary['living_expenses']['amount'] += amount
            self.summary['living_expenses']['sources'].append(source_info)
            return

        # 9. GIFTS
        if 'Gifts' in cat or 'Donation' in cat:
            self.summary['gifts_donations']['amount'] += amount
            self.summary['gifts_donations']['sources'].append(source_info)
            return

        # 10. Property ID with unrecognized category
        if prop_id:
            if amount >= 0:
                if self.mapping.has_inflow_property(prop_id):
                    if not self._workpaper_has_property(prop_id, 'inflow'):
                        self._unmatched_workpaper_row(txn, 'inflow', None)
                        return
                    self._add_inflow_by_pid(prop_id, amount, source_info)
                    return
            else:
                if self.mapping.has_outflow_property(prop_id):
                    if not self._workpaper_has_property(prop_id, 'outflow'):
                        self._unmatched_workpaper_row(txn, 'outflow', None)
                        return
                    self._add_outflow_by_pid(prop_id, amount, source_info)
                    return

        # UNMATCHED
        reason = 'No routing rule matched'
        if not memo:
            reason = 'Missing memo in Quicken export'
        elif not prop_id and cat in ('Other Inc', 'Other Income (Business)'):
            reason = f"Category '{cat}' but no property ID found in description"
        self.unmatched.append({
            'date': str(txn['date']),
            'description': desc,
            'category': cat,
            'memo': memo,
            'amount': amount,
            'property_id': prop_id,
            'source': source_info,
            'reason': reason,
        })

    def _fuzzy_match_property(self, description):
        """Try to match a property by name when no (XXXX) ID is present."""
        desc_lower = description.lower().strip()
        for pid, info in self.mapping.inflow_properties.items():
            if not pid.isdigit():
                continue
            name = info['name'].lower()
            if name and len(name) > 3 and name in desc_lower:
                return pid
        for pid, info in self.mapping.inflow_properties.items():
            if not pid.isdigit():
                continue
            pattern = info.get('desc_pattern', '').lower()
            if pattern and len(pattern) > 3 and pattern in desc_lower:
                return pid
        return None

    def _flag_missing_category(self, txn, reason):
        """Record a warning for a transaction that was routed despite missing data."""
        self.warnings.append({
            'date': str(txn.get('date', '')),
            'description': txn.get('description', ''),
            'category': txn.get('category', ''),
            'memo': txn.get('memo', ''),
            'amount': txn.get('amount', 0),
            'property_id': txn.get('property_id'),
            'reason': reason,
        })

    def _add_inflow_by_pid(self, property_id, amount, source):
        """Add inflow for a property. Uses property_id as key so the generator
        can resolve the actual workpaper row dynamically."""
        key = f'PID:{property_id}'
        if key not in self.inflows:
            self.inflows[key] = {'amount': 0, 'sources': [], 'property_id': property_id}
        self.inflows[key]['amount'] += amount
        self.inflows[key]['sources'].append(source)

    def _add_inflow_special(self, marker, amount, source):
        """Add inflow for a special row (Other, Vail 2500, etc.)."""
        if marker not in self.inflows:
            self.inflows[marker] = {'amount': 0, 'sources': [], 'property_id': None}
        self.inflows[marker]['amount'] += amount
        self.inflows[marker]['sources'].append(source)

    def _add_outflow_by_pid(self, property_id, amount, source):
        """Add outflow for a property. Uses property_id as key for generator remapping."""
        key = f'PID:{property_id}'
        if key not in self.outflows:
            self.outflows[key] = {'amount': 0, 'sources': [], 'property_id': property_id}
        self.outflows[key]['amount'] += amount
        self.outflows[key]['sources'].append(source)

    def _add_outflow_special(self, marker, amount, source):
        """Add outflow for a special row (Other, Tax Escrow, etc.)."""
        if marker not in self.outflows:
            self.outflows[marker] = {'amount': 0, 'sources': [], 'property_id': None}
        self.outflows[marker]['amount'] += amount
        self.outflows[marker]['sources'].append(source)

    def get_results(self):
        return {
            'inflows': self.inflows,
            'outflows': self.outflows,
            'summary': self.summary,
            'unmatched': self.unmatched,
            'skipped': self.skipped,
            'warnings': self.warnings,
            'stats': {
                'total_routed': sum(1 for _ in self._all_sources()),
                'total_unmatched': len(self.unmatched),
                'total_skipped': len(self.skipped),
                'total_warnings': len(self.warnings),
                'inflow_total': sum(v['amount'] for v in self.inflows.values()),
                'outflow_total': sum(v['amount'] for v in self.outflows.values()),
            }
        }

    def _all_sources(self):
        for v in self.inflows.values():
            yield from v['sources']
        for v in self.outflows.values():
            yield from v['sources']
        for v in self.summary.values():
            yield from v['sources']
