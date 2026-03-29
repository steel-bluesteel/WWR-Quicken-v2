"""
Load/save category mapping workbook from structured JSON (Phase A: Excel remains canonical format).
Preserves workbook structure; replaces data rows on each sheet.
"""
import shutil
from copy import copy

import openpyxl

from wwr_app.engine.mapping import MappingEngine

INFLOW_SHEET = 'Inflows - Property Mapping'
OUTFLOW_SHEET = 'Outflows - Property Mapping'
CATEGORY_SHEET = 'Category Routing Rules'
ACCOUNT_SHEET = 'Account Mapping'

INFLOW_START = 6
OUTFLOW_START = 6
CATEGORY_START = 5
ACCOUNT_START = 5


def _snapshot_row_style(ws, row_idx, max_col):
    styles = []
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row_idx, column=col)
        styles.append({
            'font': copy(cell.font) if cell.font else None,
            'fill': copy(cell.fill) if cell.fill else None,
            'border': copy(cell.border) if cell.border else None,
            'alignment': copy(cell.alignment) if cell.alignment else None,
            'number_format': cell.number_format,
        })
    return styles


def _apply_row_style(ws, row_idx, styles):
    for col, st in enumerate(styles, start=1):
        cell = ws.cell(row=row_idx, column=col)
        if st['font']:
            cell.font = st['font']
        if st['fill']:
            cell.fill = st['fill']
        if st['border']:
            cell.border = st['border']
        if st['alignment']:
            cell.alignment = st['alignment']
        cell.number_format = st['number_format']


def _clear_sheet_data(ws, start_row):
    last = start_row - 1
    for r in range(start_row, ws.max_row + 1):
        if ws.cell(r, 1).value is not None or ws.cell(r, 2).value is not None:
            last = r
    for r in range(last, start_row - 1, -1):
        ws.delete_rows(r)


def _first_template_row(ws, start_row, max_scan=400):
    for r in range(start_row, min(start_row + max_scan, ws.max_row + 1)):
        if ws.cell(r, 1).value is not None or ws.cell(r, 2).value is not None:
            return r
    return start_row


def read_mapping_editor_state(mapping_path):
    """Extract editable rows as plain dicts (for GET /api/mapping-editor)."""
    wb = openpyxl.load_workbook(mapping_path, data_only=True)
    out = {'inflow_properties': [], 'outflow_properties': [], 'category_rules': [], 'account_mapping': []}

    ws = wb[INFLOW_SHEET]
    for row_idx, row in enumerate(ws.iter_rows(min_row=INFLOW_START, max_col=6, values_only=True), start=INFLOW_START):
        prop_ids, excel_row, name, desc_pattern, memo_pattern, notes = row
        if prop_ids is None and excel_row is None:
            continue
        if not prop_ids and not excel_row:
            continue
        out['inflow_properties'].append({
            'property_ids': str(prop_ids).strip() if prop_ids is not None else '',
            'excel_row': int(excel_row) if excel_row is not None and str(excel_row).strip() else None,
            'name': str(name or '').strip(),
            'desc_pattern': str(desc_pattern or '').strip(),
            'memo_pattern': str(memo_pattern or '').strip(),
            'notes': str(notes or '').strip(),
        })

    ws = wb[OUTFLOW_SHEET]
    for row_idx, row in enumerate(ws.iter_rows(min_row=OUTFLOW_START, max_col=4, values_only=True), start=OUTFLOW_START):
        prop_ids, excel_row, name, notes = row
        if prop_ids is None and excel_row is None:
            continue
        if not prop_ids and not excel_row:
            continue
        out['outflow_properties'].append({
            'property_ids': str(prop_ids).strip() if prop_ids is not None else '',
            'excel_row': int(excel_row) if excel_row is not None and str(excel_row).strip() else None,
            'name': str(name or '').strip(),
            'notes': str(notes or '').strip(),
        })

    ws = wb[CATEGORY_SHEET]
    for row_idx, row in enumerate(ws.iter_rows(min_row=CATEGORY_START, max_col=5, values_only=True), start=CATEGORY_START):
        cat, dest_tab, row_label, logic, example = row
        if not cat:
            continue
        out['category_rules'].append({
            'category': str(cat or '').strip(),
            'destination_tab': str(dest_tab or '').strip(),
            'row_label': str(row_label or '').strip(),
            'logic': str(logic or '').strip(),
            'example': str(example or '').strip(),
        })

    ws = wb[ACCOUNT_SHEET]
    for row_idx, row in enumerate(ws.iter_rows(min_row=ACCOUNT_START, max_col=4, values_only=True), start=ACCOUNT_START):
        acct_name, excel_row, display_name, notes = row
        if not acct_name and not excel_row:
            continue
        if not acct_name or excel_row is None:
            continue
        out['account_mapping'].append({
            'account_name': str(acct_name).strip(),
            'excel_row': int(excel_row) if str(excel_row).strip() else None,
            'display_name': str(display_name or '').strip(),
            'notes': str(notes or '').strip(),
        })

    wb.close()
    return out


def diff_mapping_states(old_state, new_state):
    """Compare two mapping states and return a human-readable changelog (list of strings).

    Each entry describes one change: added, removed, or modified property/rule/account.
    Returns an empty list if nothing changed.
    """
    changes = []

    # --- Inflow properties (keyed by property_ids string) ---
    old_in = {r.get('property_ids', ''): r for r in (old_state.get('inflow_properties') or []) if r.get('property_ids')}
    new_in = {r.get('property_ids', ''): r for r in (new_state.get('inflow_properties') or []) if r.get('property_ids')}
    for pid in sorted(set(old_in) | set(new_in)):
        if pid not in old_in:
            name = new_in[pid].get('name', '')
            changes.append(f"Added inflow property {pid}" + (f" ({name})" if name else ""))
        elif pid not in new_in:
            name = old_in[pid].get('name', '')
            changes.append(f"Removed inflow property {pid}" + (f" ({name})" if name else ""))
        else:
            diffs = _dict_field_diffs(old_in[pid], new_in[pid], ['name', 'excel_row', 'desc_pattern', 'notes'])
            if diffs:
                changes.append(f"Changed inflow property {pid}: {'; '.join(diffs)}")

    # --- Outflow properties ---
    old_out = {r.get('property_ids', ''): r for r in (old_state.get('outflow_properties') or []) if r.get('property_ids')}
    new_out = {r.get('property_ids', ''): r for r in (new_state.get('outflow_properties') or []) if r.get('property_ids')}
    for pid in sorted(set(old_out) | set(new_out)):
        if pid not in old_out:
            name = new_out[pid].get('name', '')
            changes.append(f"Added outflow property {pid}" + (f" ({name})" if name else ""))
        elif pid not in new_out:
            name = old_out[pid].get('name', '')
            changes.append(f"Removed outflow property {pid}" + (f" ({name})" if name else ""))
        else:
            diffs = _dict_field_diffs(old_out[pid], new_out[pid], ['name', 'excel_row', 'notes'])
            if diffs:
                changes.append(f"Changed outflow property {pid}: {'; '.join(diffs)}")

    # --- Category rules (keyed by category string) ---
    old_cat = {r.get('category', ''): r for r in (old_state.get('category_rules') or []) if r.get('category')}
    new_cat = {r.get('category', ''): r for r in (new_state.get('category_rules') or []) if r.get('category')}
    for cat in sorted(set(old_cat) | set(new_cat)):
        if cat not in old_cat:
            changes.append(f"Added category rule '{cat}'")
        elif cat not in new_cat:
            changes.append(f"Removed category rule '{cat}'")
        else:
            diffs = _dict_field_diffs(old_cat[cat], new_cat[cat], ['destination_tab', 'row_label', 'logic'])
            if diffs:
                changes.append(f"Changed category rule '{cat}': {'; '.join(diffs)}")

    # --- Account mapping (keyed by account_name) ---
    old_acct = {r.get('account_name', ''): r for r in (old_state.get('account_mapping') or []) if r.get('account_name')}
    new_acct = {r.get('account_name', ''): r for r in (new_state.get('account_mapping') or []) if r.get('account_name')}
    for acct in sorted(set(old_acct) | set(new_acct)):
        if acct not in old_acct:
            changes.append(f"Added account '{acct}'")
        elif acct not in new_acct:
            changes.append(f"Removed account '{acct}'")
        else:
            diffs = _dict_field_diffs(old_acct[acct], new_acct[acct], ['excel_row', 'display_name'])
            if diffs:
                changes.append(f"Changed account '{acct}': {'; '.join(diffs)}")

    return changes


def _dict_field_diffs(old, new, fields):
    """Return list of 'field: old_val -> new_val' strings for fields that differ."""
    diffs = []
    for f in fields:
        ov = str(old.get(f) or '').strip()
        nv = str(new.get(f) or '').strip()
        if ov != nv:
            diffs.append(f"{f}: '{ov}' -> '{nv}'" if ov and nv else f"{f}: set to '{nv}'" if nv else f"{f}: cleared")
    return diffs


def write_mapping_editor_state(source_path, data, dest_path):
    """
    Merge data into a copy of source_path, save to dest_path, validate with MappingEngine.
    Returns a changelog (list of human-readable change descriptions).
    Raises ValueError on validation errors from MappingEngine.
    """
    # Read old state for changelog diff
    try:
        old_state = read_mapping_editor_state(source_path)
    except Exception:
        old_state = {}

    shutil.copy2(source_path, dest_path)
    wb = openpyxl.load_workbook(dest_path)

    ws = wb[INFLOW_SHEET]
    tpl = _first_template_row(ws, INFLOW_START)
    inflow_styles = _snapshot_row_style(ws, tpl, 6)
    _clear_sheet_data(ws, INFLOW_START)
    for i, rec in enumerate(data.get('inflow_properties') or []):
        r = INFLOW_START + i
        _apply_row_style(ws, r, inflow_styles)
        ws.cell(r, 1, value=rec.get('property_ids') or None)
        er = rec.get('excel_row')
        ws.cell(r, 2, value=int(er) if er is not None else None)
        ws.cell(r, 3, value=rec.get('name') or None)
        ws.cell(r, 4, value=rec.get('desc_pattern') or None)
        ws.cell(r, 5, value=rec.get('memo_pattern') or None)
        ws.cell(r, 6, value=rec.get('notes') or None)

    ws = wb[OUTFLOW_SHEET]
    two_col_check = lambda row: ws.cell(row, 1).value is not None or ws.cell(row, 2).value is not None
    tpl = OUTFLOW_START
    for r in range(OUTFLOW_START, min(OUTFLOW_START + 400, ws.max_row + 1)):
        if two_col_check(r):
            tpl = r
            break
    outflow_styles = _snapshot_row_style(ws, tpl, 4)
    _clear_sheet_data(ws, OUTFLOW_START)
    for i, rec in enumerate(data.get('outflow_properties') or []):
        r = OUTFLOW_START + i
        _apply_row_style(ws, r, outflow_styles)
        ws.cell(r, 1, value=rec.get('property_ids') or None)
        er = rec.get('excel_row')
        ws.cell(r, 2, value=int(er) if er is not None else None)
        ws.cell(r, 3, value=rec.get('name') or None)
        ws.cell(r, 4, value=rec.get('notes') or None)

    ws = wb[CATEGORY_SHEET]
    tpl = CATEGORY_START
    for r in range(CATEGORY_START, min(CATEGORY_START + 400, ws.max_row + 1)):
        if ws.cell(r, 1).value:
            tpl = r
            break
    cat_styles = _snapshot_row_style(ws, tpl, 5)
    _clear_sheet_data(ws, CATEGORY_START)
    for i, rec in enumerate(data.get('category_rules') or []):
        r = CATEGORY_START + i
        _apply_row_style(ws, r, cat_styles)
        ws.cell(r, 1, value=rec.get('category') or None)
        ws.cell(r, 2, value=rec.get('destination_tab') or None)
        ws.cell(r, 3, value=rec.get('row_label') or None)
        ws.cell(r, 4, value=rec.get('logic') or None)
        ws.cell(r, 5, value=rec.get('example') or None)

    ws = wb[ACCOUNT_SHEET]
    tpl = _first_template_row(ws, ACCOUNT_START)
    acct_styles = _snapshot_row_style(ws, tpl, 4)
    _clear_sheet_data(ws, ACCOUNT_START)
    for i, rec in enumerate(data.get('account_mapping') or []):
        r = ACCOUNT_START + i
        _apply_row_style(ws, r, acct_styles)
        ws.cell(r, 1, value=rec.get('account_name') or None)
        er = rec.get('excel_row')
        ws.cell(r, 2, value=int(er) if er is not None else None)
        ws.cell(r, 3, value=rec.get('display_name') or None)
        ws.cell(r, 4, value=rec.get('notes') or None)

    wb.save(dest_path)
    wb.close()

    m = MappingEngine(dest_path)
    summary = m.get_validation_summary()
    if not summary.get('valid'):
        errs = summary.get('errors') or []
        msg = '; '.join(str(e.get('message', e)) for e in errs[:5])
        raise ValueError(msg or 'Mapping validation failed after save')

    # Compute changelog
    changelog = diff_mapping_states(old_state, data)
    return changelog
