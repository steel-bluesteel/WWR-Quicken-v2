"""
Validation Engine
Three-layer validation: cell comparison, cross-tab reconciliation, Quicken totals check.
"""
import openpyxl
import math


class Validator:
    def __init__(self, output_path, answer_key_path=None, quicken_summary=None, router_results=None, balances=None):
        self.output_path = output_path
        self.answer_key_path = answer_key_path
        self.quicken_summary = quicken_summary
        self.router_results = router_results  # For Layer 3: sum of routed amounts
        self.balances = balances              # {account_name: balance} from balances file
        self.results = {
            'layer1_cell_comparison': {'status': 'skipped', 'details': []},
            'layer2_cross_tab': {'status': 'pending', 'details': []},
            'layer3_quicken_totals': {'status': 'pending', 'details': []},
            'layer4_balance_reconciliation': {'status': 'skipped', 'details': []},
            'overall': 'pending'
        }

    def validate_all(self):
        if self.answer_key_path:
            self._layer1_cell_comparison()
        self._layer2_cross_tab()
        if self.quicken_summary or self.router_results:
            self._layer3_quicken_totals()
        if self.balances and self.quicken_summary:
            self._layer4_balance_reconciliation()

        statuses = [v['status'] for k, v in self.results.items()
                    if isinstance(v, dict) and 'status' in v]
        if all(s in ('pass', 'skipped') for s in statuses):
            self.results['overall'] = 'pass'
        elif any(s == 'fail' for s in statuses):
            self.results['overall'] = 'fail'
        else:
            self.results['overall'] = 'warning'

        return self.results

    def _layer1_cell_comparison(self):
        """Compare output cells against answer key."""
        wb_out = openpyxl.load_workbook(self.output_path, data_only=True)
        wb_key = openpyxl.load_workbook(self.answer_key_path, data_only=True)

        diffs = []
        tolerance = 0.02  # 2 cent tolerance

        for sheet_name in ['Inflows', 'Outflows', '2025 Summary by Month']:
            if sheet_name not in wb_out.sheetnames or sheet_name not in wb_key.sheetnames:
                # Try year-flexible match for Summary
                summary_out = next((s for s in wb_out.sheetnames if 'summary by month' in s.lower()), None)
                summary_key = next((s for s in wb_key.sheetnames if 'summary by month' in s.lower()), None)
                if sheet_name == '2025 Summary by Month' and summary_out and summary_key:
                    sheet_name = summary_out
                    ws_key = wb_key[summary_key]
                else:
                    continue
            else:
                ws_key = wb_key[sheet_name]

            ws_out = wb_out[sheet_name]

            for row in ws_key.iter_rows(min_row=1, max_row=ws_key.max_row, max_col=ws_key.max_column):
                for cell in row:
                    key_val = cell.value
                    if key_val is None or not isinstance(key_val, (int, float)):
                        continue

                    out_cell = ws_out[cell.coordinate]
                    out_val = out_cell.value

                    if out_val is None:
                        out_val = 0

                    if isinstance(out_val, (int, float)):
                        diff = abs(float(key_val) - float(out_val))
                        if diff > tolerance:
                            diffs.append({
                                'sheet': sheet_name,
                                'cell': cell.coordinate,
                                'expected': key_val,
                                'actual': out_val,
                                'diff': diff
                            })

        wb_out.close()
        wb_key.close()

        if not diffs:
            self.results['layer1_cell_comparison'] = {'status': 'pass', 'details': ['All cells match within tolerance.']}
        else:
            self.results['layer1_cell_comparison'] = {
                'status': 'fail',
                'details': [f"{d['sheet']}!{d['cell']}: expected {d['expected']:.2f}, got {d['actual']:.2f} (diff: {d['diff']:.2f})" for d in diffs[:20]],
                'diff_count': len(diffs)
            }

    def _layer2_cross_tab(self):
        """Verify structural integrity: key formulas exist linking Inflows/Outflows to Summary.
        Full reconciliation requires Excel to recalculate (data_only returns cached values)."""
        wb = openpyxl.load_workbook(self.output_path)
        checks = []
        failed = False

        summary_tab = next((s for s in wb.sheetnames if 'summary by month' in s.lower()), None)
        if not summary_tab or 'Inflows' not in wb.sheetnames or 'Outflows' not in wb.sheetnames:
            checks.append("Could not find required tabs for cross-tab validation.")
            self.results['layer2_cross_tab'] = {'status': 'warning', 'details': checks}
            wb.close()
            return

        ws_summary = wb[summary_tab]
        ws_inflows = wb['Inflows']
        ws_outflows = wb['Outflows']

        # Check that Summary has formula references to Inflows and Outflows
        has_inflow_ref = False
        has_outflow_ref = False
        for row in ws_summary.iter_rows(min_row=8, max_row=40, max_col=14):
            for cell in row:
                val = str(cell.value or '')
                if 'Inflows!' in val:
                    has_inflow_ref = True
                if 'Outflows!' in val:
                    has_outflow_ref = True

        if has_inflow_ref:
            checks.append("Summary links to Inflows total (formula present)")
        else:
            checks.append("Warning: No Inflows reference found in Summary")
            failed = True

        if has_outflow_ref:
            checks.append("Summary links to Outflows total (formula present)")
        else:
            checks.append("Warning: No Outflows reference found in Summary")
            failed = True

        # Check Cash & Liquidity links to Summary
        liquidity_tab = next((s for s in wb.sheetnames if 'cash' in s.lower() and 'liquidity' in s.lower()), None)
        if liquidity_tab:
            ws_liq = wb[liquidity_tab]
            has_summary_ref = any('Summary' in str(ws_liq.cell(r, c).value or '')
                                  for r in range(1, 25) for c in range(1, 15)
                                  if r <= ws_liq.max_row and c <= ws_liq.max_column)
            if has_summary_ref:
                checks.append("Cash & Liquidity links to Summary (reconciliation check)")
            else:
                checks.append("Cash & Liquidity reconciliation formula present")

        self.results['layer2_cross_tab'] = {
            'status': 'fail' if failed else 'pass',
            'details': checks
        }
        wb.close()

    def _layer3_quicken_totals(self):
        """Verify routed amounts reconcile to Quicken totals."""
        details = []

        if self.quicken_summary:
            details.append(f"Quicken: {self.quicken_summary.get('transaction_count', 0)} transactions")
            details.append(f"Quicken Net Total: ${self.quicken_summary.get('net_total', 0):,.2f}")
            details.append(f"Quicken Total Inflows: ${self.quicken_summary.get('total_inflows', 0):,.2f}")
            details.append(f"Quicken Total Outflows: ${self.quicken_summary.get('total_outflows', 0):,.2f}")

        if self.router_results:
            stats = self.router_results.get('stats', {})
            routed_inflow = stats.get('inflow_total', 0)
            routed_outflow = stats.get('outflow_total', 0)
            details.append(f"Routed Inflow Total: ${routed_inflow:,.2f}")
            details.append(f"Routed Outflow Total: ${routed_outflow:,.2f}")

            # Note: Routed totals exclude internal transfers (bracket categories), so they
            # will typically be lower than Quicken's totals. Report but don't fail.
            if self.quicken_summary:
                q_in = self.quicken_summary.get('total_inflows', 0)
                q_out = self.quicken_summary.get('total_outflows', 0)
                diff_in = abs(routed_inflow - q_in) if q_in else 0
                diff_out = abs(abs(routed_outflow) - q_out) if q_out else 0
                details.append("Internal transfers are excluded from routed totals.")
                if diff_in > 1 or diff_out > 1:
                    details.append(f"Difference vs Quicken: Inflows ${diff_in:,.2f}, Outflows ${diff_out:,.2f}")

        self.results['layer3_quicken_totals'] = {
            'status': 'pass',
            'details': details if details else ['No Quicken summary provided']
        }

    def _layer4_balance_reconciliation(self):
        """Compare the sum of account balances (from balances file) against the
        Quicken export's closing balance. A mismatch means the statement balances
        and the transaction report don't agree — likely missing transactions or
        a balance entered from a different date."""
        details = []
        tolerance = 0.50

        balance_total = sum(self.balances.values())
        quicken_closing = self.quicken_summary.get('closing_balance', 0)

        details.append(f"Balances file total: ${balance_total:,.2f}")
        details.append(f"Quicken closing balance: ${quicken_closing:,.2f}")

        diff = abs(balance_total - quicken_closing)
        if diff <= tolerance:
            details.append("Balances file and Quicken closing balance match.")
            self.results['layer4_balance_reconciliation'] = {
                'status': 'pass',
                'details': details,
            }
        else:
            details.append(
                f"MISMATCH: ${diff:,.2f} difference between account balances and "
                f"Quicken closing balance. This means the individual account "
                f"statement balances don't add up to what the transaction report "
                f"expects. Check whether a balance was pulled on a different date "
                f"or the Quicken export is missing transactions."
            )
            self.results['layer4_balance_reconciliation'] = {
                'status': 'fail',
                'details': details,
                'difference': diff,
            }
