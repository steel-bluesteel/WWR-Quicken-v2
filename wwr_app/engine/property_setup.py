"""
Add a new property to the prior workpaper and Category Mapping file.

Inserts one row directly above the \"Other:\" row on Inflows and Outflows (falls back to
above the grand total if no Other row), patches SUM on the shifted grand-total row, shifts
excel_row in the mapping workbook, and appends new mapping rows. Does not modify Category
Routing Rules or Account Mapping.
"""
import re
from copy import copy
from pathlib import Path

import openpyxl

from wwr_app.engine.mapping import MappingEngine
from wwr_app.engine.workpaper_layout import (
    apply_workpaper_typo_fixes,
    coerce_property_id,
    collect_property_ids_from_column_a,
    scan_tab_rows,
)

INFLOW_MAPPING_SHEET = 'Inflows - Property Mapping'
OUTFLOW_MAPPING_SHEET = 'Outflows - Property Mapping'
# Detail / total columns on Inflows & Outflows (C through O)
DETAIL_COL_MIN = 3
DETAIL_COL_MAX = 15

# Scan Summary sheet for cross-tab formulas (month columns + total col)
SUMMARY_PATCH_MAX_ROW = 80
SUMMARY_PATCH_MAX_COL = 16


class PropertySetupError(Exception):
    """User-facing validation or structural error."""


def normalize_property_id(raw):
    s = str(raw or '').strip()
    if not s.isdigit():
        raise PropertySetupError('Property ID must be digits only (4-digit property number).')
    if len(s) > 4:
        raise PropertySetupError('Property ID must be at most 4 digits.')
    return s.zfill(4)


def _copy_row_style(ws, src_row, dst_row, max_col=15):
    """Copy font, fill, border, alignment, number_format from src to dst; clear dst values."""
    for col in range(1, max_col + 1):
        src = ws.cell(row=src_row, column=col)
        dst = ws.cell(row=dst_row, column=col)
        dst.value = None
        if src.font:
            dst.font = copy(src.font)
        if src.fill:
            dst.fill = copy(src.fill)
        if src.border:
            dst.border = copy(src.border)
        if src.alignment:
            dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format


def _find_summary_tab_name(wb):
    """Match ReportGenerator._find_summary_tab: *summary by month* sheet name."""
    for name in wb.sheetnames:
        if 'summary by month' in name.lower():
            return name
    return None


def _bump_sheet_row_in_formula(formula, sheet_stem, old_row, new_row):
    """Rewrite Inflows!/Outflows! cell refs when row equals old grand-total row (e.g. 60→61)."""
    if old_row == new_row or not isinstance(formula, str) or not formula.startswith('='):
        return formula
    # Inflows / Outflows; optional quotes; col with optional $; row digits not part of 600…
    pat = re.compile(
        rf"(?i)((?:'{sheet_stem}'|{re.escape(sheet_stem)})!)(\$?)([A-Za-z]{{1,3}})(\$?)(\d+)(?!\d)"
    )

    def repl(m):
        prefix, d1, col, d2, rs = m.group(1), m.group(2), m.group(3), m.group(4), int(m.group(5))
        if rs == old_row:
            return f'{prefix}{d1}{col}{d2}{new_row}'
        return m.group(0)

    return pat.sub(repl, formula)


def _patch_summary_grand_total_refs(wb, old_inflow_total_row, old_outflow_total_row):
    """After row inserts, Inflows/Outflows grand-total rows each moved down by 1; fix Summary links."""
    name = _find_summary_tab_name(wb)
    if not name:
        return
    ws = wb[name]
    in_new = old_inflow_total_row + 1
    out_new = old_outflow_total_row + 1
    for r in range(1, SUMMARY_PATCH_MAX_ROW + 1):
        for c in range(1, SUMMARY_PATCH_MAX_COL + 1):
            cell = ws.cell(row=r, column=c)
            v = cell.value
            if isinstance(v, str) and v.startswith('='):
                v2 = _bump_sheet_row_in_formula(v, 'Inflows', old_inflow_total_row, in_new)
                v2 = _bump_sheet_row_in_formula(v2, 'Outflows', old_outflow_total_row, out_new)
                if v2 != v:
                    cell.value = v2


def _patch_sum_end_row_in_row(ws, row_idx, old_end_row, new_end_row):
    """For each SUM(c1r1:c2r2) in row, if r2 == old_end_row, set r2 to new_end_row."""
    if old_end_row == new_end_row:
        return
    pat = re.compile(r'=SUM\(([A-Za-z]+)(\d+):([A-Za-z]+)(\d+)\)', re.I)

    def repl(m):
        c1, r1, c2, r2 = m.group(1), int(m.group(2)), m.group(3), int(m.group(4))
        if r2 == old_end_row:
            r2 = new_end_row
        return f'=SUM({c1}{r1}:{c2}{r2})'

    for col in range(DETAIL_COL_MIN, DETAIL_COL_MAX + 1):
        cell = ws.cell(row=row_idx, column=col)
        v = cell.value
        if isinstance(v, str) and '=SUM(' in v.upper():
            cell.value = pat.sub(repl, v)


def _insert_property_row_on_sheet(wb, tab_name, property_id, property_name, layout):
    """Insert above Other: (or above grand total if no Other); A=property_id, B=name."""
    if tab_name not in wb.sheetnames:
        raise PropertySetupError(f"Workpaper missing '{tab_name}' tab.")
    ws = wb[tab_name]
    total_row = layout['total_row']
    if total_row is None or total_row < 8:
        raise PropertySetupError(f"Could not find a valid total row on {tab_name}.")

    other = layout.get('other_row')
    if other is not None and isinstance(other, int) and other < total_row:
        insert_at = other
    else:
        insert_at = total_row

    # Grand total SUM previously ended at (total_row - 1); one row inserted above total => end at total_row.
    old_sum_end_row = total_row - 1
    new_sum_end_row = total_row

    template_row = layout.get('last_data_row') or max(insert_at - 1, 1)
    if template_row < 1:
        template_row = max(insert_at - 1, 1)

    ws.insert_rows(insert_at, amount=1)
    new_property_row = insert_at
    new_total_row = total_row + 1

    _copy_row_style(ws, template_row, new_property_row)
    ws.cell(row=new_property_row, column=1).value = property_id
    ws.cell(row=new_property_row, column=2).value = property_name.strip()
    for col in range(DETAIL_COL_MIN, DETAIL_COL_MAX + 1):
        ws.cell(row=new_property_row, column=col).value = None

    _patch_sum_end_row_in_row(ws, new_total_row, old_sum_end_row, new_sum_end_row)
    return new_property_row, new_total_row


def _parse_property_ids_from_mapping_cell(id_str):
    """Match MappingEngine._parse_property_ids for column A of property mapping tabs."""
    if id_str is None:
        return []
    id_str = str(id_str).strip()
    if not id_str:
        return []
    if id_str.upper().startswith('SPECIAL'):
        return [id_str]
    parts = re.split(r'[/&,\s]+', id_str)
    return [p.strip() for p in parts if p.strip() and p.strip().isdigit()]


def remove_property_from_mapping_file(mapping_in_path, mapping_out_path, property_id):
    """
    Remove a property ID from Inflows / Outflows property mapping tabs.
    Deletes the row if it is the only ID in column A; for composite IDs, updates column A.
    """
    pid = normalize_property_id(property_id)
    path_in = Path(mapping_in_path)
    path_out = Path(mapping_out_path)
    if not path_in.is_file():
        raise PropertySetupError(f'Mapping file not found: {path_in}')
    wb = openpyxl.load_workbook(str(path_in), data_only=False)
    found = False
    for sheet_name in (INFLOW_MAPPING_SHEET, OUTFLOW_MAPPING_SHEET):
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        for r in range(ws.max_row, 5, -1):
            a_raw = ws.cell(row=r, column=1).value
            ids = _parse_property_ids_from_mapping_cell(a_raw)
            if not ids:
                continue
            digit_ids = [i for i in ids if str(i).isdigit()]
            if not digit_ids:
                continue
            normed_set = {coerce_property_id(i) for i in digit_ids if coerce_property_id(i)}
            if pid not in normed_set:
                continue
            found = True
            remaining_raw = [i for i in digit_ids if coerce_property_id(i) != pid]
            if not remaining_raw:
                ws.delete_rows(r, 1)
            else:
                new_a = ' / '.join(normalize_property_id(x) for x in remaining_raw)
                ws.cell(row=r, column=1).value = new_a
    if not found:
        wb.close()
        raise PropertySetupError(
            f'Property ID {pid} was not found on the Inflows or Outflows property mapping tabs.',
        )
    path_out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(path_out))
    wb.close()


def _shift_mapping_excel_rows(ws, threshold_row):
    """Increment column B (excel row) for all mapping data rows where value >= threshold_row."""
    for r in range(6, ws.max_row + 1):
        b = ws.cell(row=r, column=2).value
        if isinstance(b, (int, float)) and not isinstance(b, bool):
            bi = int(b)
            if bi >= threshold_row:
                ws.cell(row=r, column=2).value = bi + 1


def _next_mapping_append_row(ws, start_row=6):
    last = start_row - 1
    for r in range(start_row, max(ws.max_row, start_row) + 1):
        if ws.cell(row=r, column=1).value is not None or ws.cell(row=r, column=2).value is not None:
            last = r
    return last + 1


def _append_inflow_mapping_row(ws, property_id, excel_row, name):
    r = _next_mapping_append_row(ws)
    ws.cell(row=r, column=1, value=property_id)
    ws.cell(row=r, column=2, value=int(excel_row))
    ws.cell(row=r, column=3, value=name)
    ws.cell(row=r, column=4, value=None)
    ws.cell(row=r, column=5, value=None)
    ws.cell(row=r, column=6, value=None)


def _append_outflow_mapping_row(ws, property_id, excel_row, name):
    r = _next_mapping_append_row(ws)
    ws.cell(row=r, column=1, value=property_id)
    ws.cell(row=r, column=2, value=int(excel_row))
    ws.cell(row=r, column=3, value=name)
    ws.cell(row=r, column=4, value=None)


def _validate_before(mapping_path, wb, pid):
    """Ensure PID absent from mapping and workpaper property lists."""
    m = MappingEngine(str(mapping_path))
    if pid in m.inflow_properties or pid in m.outflow_properties:
        raise PropertySetupError(f'Property ID {pid} already exists in the mapping file.')

    inf = collect_property_ids_from_column_a(wb, 'Inflows')
    out = collect_property_ids_from_column_a(wb, 'Outflows')
    if pid in inf or pid in out:
        raise PropertySetupError(f'Property ID {pid} already appears on the workpaper Inflows or Outflows tab.')


def add_property_to_workpaper_and_mapping(
    prior_path,
    mapping_path,
    property_id,
    property_name,
    workpaper_out_path,
    mapping_out_path,
):
    """
    Read prior workpaper and mapping, insert property rows, write updated files.

    Returns dict with keys: property_id, inflow_row, outflow_row, workpaper_out, mapping_out
    """
    prior_path = Path(prior_path)
    mapping_path = Path(mapping_path)
    workpaper_out_path = Path(workpaper_out_path)
    mapping_out_path = Path(mapping_out_path)

    pid = normalize_property_id(property_id)
    name = (property_name or '').strip()
    if not name:
        raise PropertySetupError('Display name is required.')

    if not prior_path.exists():
        raise PropertySetupError(f'Prior workpaper not found: {prior_path}')
    if not mapping_path.exists():
        raise PropertySetupError(f'Mapping file not found: {mapping_path}')

    wb = openpyxl.load_workbook(str(prior_path))
    apply_workpaper_typo_fixes(wb)
    _validate_before(mapping_path, wb, pid)

    in_layout = scan_tab_rows(wb, 'Inflows')
    out_layout = scan_tab_rows(wb, 'Outflows')
    in_threshold = in_layout['total_row']
    out_threshold = out_layout['total_row']

    in_row, _ = _insert_property_row_on_sheet(wb, 'Inflows', pid, name, in_layout)
    out_row, _ = _insert_property_row_on_sheet(wb, 'Outflows', pid, name, out_layout)
    _patch_summary_grand_total_refs(wb, in_threshold, out_threshold)

    in_map_threshold = in_layout['other_row'] if in_layout.get('other_row') is not None else in_threshold
    out_map_threshold = out_layout['other_row'] if out_layout.get('other_row') is not None else out_threshold

    mwb = openpyxl.load_workbook(str(mapping_path), data_only=False)
    if INFLOW_MAPPING_SHEET not in mwb.sheetnames or OUTFLOW_MAPPING_SHEET not in mwb.sheetnames:
        raise PropertySetupError('Mapping file must contain Inflows and Outflows property mapping tabs.')

    ws_in_map = mwb[INFLOW_MAPPING_SHEET]
    ws_out_map = mwb[OUTFLOW_MAPPING_SHEET]
    _shift_mapping_excel_rows(ws_in_map, in_map_threshold)
    _shift_mapping_excel_rows(ws_out_map, out_map_threshold)
    _append_inflow_mapping_row(ws_in_map, pid, in_row, name)
    _append_outflow_mapping_row(ws_out_map, pid, out_row, name)

    workpaper_out_path.parent.mkdir(parents=True, exist_ok=True)
    mapping_out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(workpaper_out_path))
    wb.close()
    mwb.save(str(mapping_out_path))
    mwb.close()

    m2 = MappingEngine(str(mapping_out_path))
    vs = m2.get_validation_summary()
    if not vs['valid']:
        err = '; '.join(e['message'] for e in vs.get('errors', []))
        raise PropertySetupError(f'Updated mapping failed validation: {err}')

    return {
        'property_id': pid,
        'property_name': name,
        'inflow_row': in_row,
        'outflow_row': out_row,
        'workpaper_out': str(workpaper_out_path),
        'mapping_out': str(mapping_out_path),
    }
