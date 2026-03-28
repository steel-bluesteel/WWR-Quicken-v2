"""
Shared workpaper layout detection and light fixes.
Used by ReportGenerator and property_setup so row scans stay in sync.

Template assumptions (no sample xlsx in repo — verify against v1 January):
- Property IDs are four digits in column A (and/or B) before the total row.
- Total row: label contains \"total\" (excluding \"subtotal\") or same-column SUM in C/O
  with span >= MIN_FOOTER_SUM_SPAN (footer grand total, not per-row annual sums).
"""
import re

import openpyxl

TYPO_FIXES = {'Yey-Tree': 'Yew-Tree'}


def coerce_property_id(raw):
    """Return a 4-digit property ID string, or None if not a valid short numeric ID (no exceptions)."""
    s = str(raw or '').strip()
    if not s.isdigit():
        return None
    if len(s) > 4:
        return None
    return s.zfill(4)


def workpaper_property_id_sets(workpaper_path):
    """IDs from prior workpaper column A: {'inflow': set, 'outflow': set} of coerced 4-digit strings."""
    wb = openpyxl.load_workbook(workpaper_path, data_only=True)
    try:
        ins, outs = set(), set()
        for pid in collect_property_ids_from_column_a(wb, 'Inflows'):
            n = coerce_property_id(pid)
            if n:
                ins.add(n)
        for pid in collect_property_ids_from_column_a(wb, 'Outflows'):
            n = coerce_property_id(pid)
            if n:
                outs.add(n)
        return {'inflow': ins, 'outflow': outs}
    finally:
        wb.close()

# Footer grand total uses vertical same-column SUM (e.g. =SUM(O7:O59), =SUM(O6:O55)).
# Per-row annual totals are horizontal (=SUM(C8:N8)) and do not match this pattern.
_GRAND_TOTAL_SAME_COL = re.compile(r'^=SUM\(([A-Z]+)(\d+):\1(\d+)\)\s*$', re.IGNORECASE)
MIN_FOOTER_SUM_SPAN = 8


def apply_workpaper_typo_fixes(wb):
    """Fix known typos inherited from prior workpapers."""
    for tab_name in ['Inflows', 'Outflows']:
        if tab_name not in wb.sheetnames:
            continue
        ws = wb[tab_name]
        for row in range(1, ws.max_row + 1):
            for col in [1, 2]:
                val = ws.cell(row=row, column=col).value
                if val and isinstance(val, str):
                    for typo, fix in TYPO_FIXES.items():
                        if typo in val:
                            ws.cell(row=row, column=col).value = val.replace(typo, fix)


def _same_column_sum_span(formula):
    """If formula is a vertical same-column SUM, return (end_row - start_row); else None."""
    if not isinstance(formula, str):
        return None
    m = _GRAND_TOTAL_SAME_COL.match(formula.strip())
    if not m:
        return None
    r1, r2 = int(m.group(2)), int(m.group(3))
    if r2 <= r1:
        return None
    return r2 - r1


def _row_is_footer_grand_total_pattern(ws, row):
    """True if C or O has a same-column SUM large enough to be the sheet footer total."""
    for col in ('O', 'C'):
        v = ws[f'{col}{row}'].value
        span = _same_column_sum_span(v)
        if span is not None and span >= MIN_FOOTER_SUM_SPAN:
            return True
    return False


def _label_looks_like_grand_total(combined_lower):
    """'total' in label but not a subtotal row."""
    return 'total' in combined_lower and 'subtotal' not in combined_lower


def scan_tab_rows(wb, tab_name):
    """Scan column A of a tab and build a map of property_id -> row.
    Also finds special rows: 'other', 'total', 'tax_accrual', 'vail_2500'."""
    if tab_name not in wb.sheetnames:
        return {'properties': {}, 'other_row': None, 'total_row': 52, 'tax_accrual_row': None,
                'vail_2500_row': None, 'first_data_row': 7, 'last_data_row': None}

    ws = wb[tab_name]
    result = {
        'properties': {},
        'other_row': None,
        'total_row': None,
        'tax_accrual_row': None,
        'vail_2500_row': None,
        'first_data_row': None,
        'last_data_row': None,
    }

    scan_end = max(85, ws.max_row + 1)
    total_candidates = set()

    for r in range(5, scan_end):
        a_val = str(ws[f'A{r}'].value or '').strip()
        b_val = str(ws[f'B{r}'].value or '').strip()
        combined = f'{a_val} {b_val}'.lower()
        empty_ab = not a_val and not b_val

        if empty_ab:
            if _row_is_footer_grand_total_pattern(ws, r):
                total_candidates.add(r)
            continue

        if a_val.lower().startswith('other'):
            result['other_row'] = r
            continue

        if 'tax accrual' in combined or 'tax escrow' in combined:
            result['tax_accrual_row'] = r
            continue

        if 'vail' in combined and '2500' in combined:
            result['vail_2500_row'] = r
            continue

        if _label_looks_like_grand_total(combined):
            total_candidates.add(r)
            continue

        if ':' in a_val and not any(c.isdigit() for c in a_val):
            continue

        if _row_is_footer_grand_total_pattern(ws, r):
            total_candidates.add(r)

        ids = re.findall(r'\d{4}', a_val)
        for pid in ids:
            result['properties'][pid] = r
            if result['first_data_row'] is None:
                result['first_data_row'] = r
            result['last_data_row'] = r

    result['total_row'] = max(total_candidates) if total_candidates else None
    result['total_row'] = result['total_row'] or (52 if tab_name == 'Inflows' else 53)
    result['first_data_row'] = result['first_data_row'] or 7
    return result


def collect_property_ids_from_column_a(wb, tab_name, max_row=60):
    """All four-digit IDs found in column A (used for validation)."""
    if tab_name not in wb.sheetnames:
        return set()
    ws = wb[tab_name]
    found = set()
    for r in range(5, max_row):
        a_val = str(ws.cell(row=r, column=1).value or '')
        for pid in re.findall(r'\d{4}', a_val):
            found.add(pid)
    return found
