"""
Property hub: merge workpaper + mapping + Quicken property IDs for UI and pre-generate checks.
"""
from pathlib import Path

import openpyxl

from wwr_app.engine.mapping import MappingEngine
from wwr_app.engine.parser import QuickenParser
from wwr_app.engine.workpaper_layout import collect_property_ids_from_column_a, scan_tab_rows


def _norm_pid(raw):
    s = str(raw or '').strip()
    if not s.isdigit():
        return None
    if len(s) > 4:
        return None
    return s.zfill(4)


def collect_quicken_property_ids(quicken_path):
    """All 4-digit property IDs found in Quicken transaction descriptions (parentheses)."""
    parser = QuickenParser(str(quicken_path))
    pids = set()
    for txn in parser.get_transactions():
        pid = txn.get('property_id')
        n = _norm_pid(pid)
        if n:
            pids.add(n)
    return sorted(pids)


def _workpaper_labels_for_pids(workpaper_path):
    """property_id -> {inflow: {row, label}, outflow: {row, label}}"""
    wb = openpyxl.load_workbook(workpaper_path, data_only=True)
    result = {}
    for tab_key, tab in ('inflow', 'Inflows'), ('outflow', 'Outflows'):
        if tab not in wb.sheetnames:
            continue
        scan = scan_tab_rows(wb, tab)
        ws = wb[tab]
        for pid, row in scan.get('properties', {}).items():
            n = _norm_pid(pid)
            if not n:
                continue
            if n not in result:
                result[n] = {'inflow': None, 'outflow': None}
            label = str(ws.cell(row=row, column=1).value or '').strip()
            result[n][tab_key] = {'row': row, 'label': label}
    wb.close()
    return result


def _mapping_entry_for_pid(mapping, pid, kind):
    """Return dict row/name/... for normalized pid from inflow or outflow mapping."""
    if kind == 'inflow':
        bucket = mapping.inflow_properties
    else:
        bucket = mapping.outflow_properties
    if pid in bucket:
        return dict(bucket[pid])
    for k, v in bucket.items():
        if k.isdigit() and _norm_pid(k) == pid:
            return dict(v)
    return {}


def check_property_ids_for_generate(quicken_path, mapping, workpaper_path):
    """
    Pre-generate PID gate. Returns dict with:
      blocking_errors: list[str] — must stop generate
      warnings: list[str]
      quicken_property_ids: list[str]
      missing_in_inflow_mapping: list[str]
      missing_in_outflow_mapping: list[str]
      in_quicken_not_on_workpaper_inflows: list[str]
      in_quicken_not_on_workpaper_outflows: list[str]
    """
    out = {
        'blocking_errors': [],
        'warnings': [],
        'quicken_property_ids': [],
        'missing_in_inflow_mapping': [],
        'missing_in_outflow_mapping': [],
        'in_quicken_not_on_workpaper_inflows': [],
        'in_quicken_not_on_workpaper_outflows': [],
    }
    try:
        qp = sorted(collect_quicken_property_ids(quicken_path))
    except Exception as e:
        out['blocking_errors'].append(f'Could not read Quicken export for property IDs: {e}')
        return out

    out['quicken_property_ids'] = qp
    if not qp:
        return out

    mi = []
    mo = []
    map_in_n = {_norm_pid(k) for k in mapping.inflow_properties if k.isdigit() and _norm_pid(k)}
    map_out_n = {_norm_pid(k) for k in mapping.outflow_properties if k.isdigit() and _norm_pid(k)}

    for pid in qp:
        if pid not in map_in_n:
            mi.append(pid)
        if pid not in map_out_n:
            mo.append(pid)

    out['missing_in_inflow_mapping'] = mi
    out['missing_in_outflow_mapping'] = mo

    if mi or mo:
        if mi:
            out['blocking_errors'].append(
                f"Property IDs in Quicken missing from Inflows property mapping: {', '.join(mi)}. "
                'Add the property or update the mapping before generating.'
            )
        if mo:
            out['blocking_errors'].append(
                f"Property IDs in Quicken missing from Outflows property mapping: {', '.join(mo)}. "
                'Add the property or update the mapping before generating.'
            )

    wb = openpyxl.load_workbook(workpaper_path, data_only=True)
    wp_in_n = {_norm_pid(p) for p in collect_property_ids_from_column_a(wb, 'Inflows') if _norm_pid(p)}
    wp_out_n = {_norm_pid(p) for p in collect_property_ids_from_column_a(wb, 'Outflows') if _norm_pid(p)}
    wb.close()

    for pid in qp:
        if pid not in wp_in_n:
            out['in_quicken_not_on_workpaper_inflows'].append(pid)
        if pid not in wp_out_n:
            out['in_quicken_not_on_workpaper_outflows'].append(pid)

    for pid in out['in_quicken_not_on_workpaper_inflows']:
        out['warnings'].append(
            f'Property {pid} is in Quicken but not on the workpaper Inflows tab—'
            'use Add new property (updates workpaper + mapping) or upload a matching prior.'
        )
    for pid in out['in_quicken_not_on_workpaper_outflows']:
        out['warnings'].append(
            f'Property {pid} is in Quicken but not on the workpaper Outflows tab.'
        )

    return out


def build_property_hub_data(prior_path, mapping_path, quicken_path=None):
    """
    Read-only merged view for the Property & Mapping hub.
    Returns dict: properties[], mapping_validation{}, category_rules_preview[], account_mapping_preview[]
    """
    mapping = MappingEngine(str(mapping_path))
    val = mapping.get_validation_summary()

    wp_labels = _workpaper_labels_for_pids(prior_path)

    quicken_set = set()
    if quicken_path and Path(quicken_path).is_file():
        try:
            quicken_set = set(collect_quicken_property_ids(quicken_path))
        except Exception:
            quicken_set = set()

    all_pids = set(wp_labels.keys())
    for k in mapping.inflow_properties:
        if k.isdigit() and _norm_pid(k):
            all_pids.add(_norm_pid(k))
    for k in mapping.outflow_properties:
        if k.isdigit() and _norm_pid(k):
            all_pids.add(_norm_pid(k))
    all_pids |= quicken_set

    properties = []
    for pid in sorted(all_pids):
        wl = wp_labels.get(pid, {})
        inf_wp = wl.get('inflow') or {}
        out_wp = wl.get('outflow') or {}
        inf_info = _mapping_entry_for_pid(mapping, pid, 'inflow')
        out_info = _mapping_entry_for_pid(mapping, pid, 'outflow')

        properties.append({
            'property_id': pid,
            'workpaper_inflow_row': inf_wp.get('row'),
            'workpaper_inflow_label': inf_wp.get('label'),
            'workpaper_outflow_row': out_wp.get('row'),
            'workpaper_outflow_label': out_wp.get('label'),
            'mapping_inflow_excel_row': inf_info.get('row'),
            'mapping_inflow_name': inf_info.get('name', ''),
            'mapping_outflow_excel_row': out_info.get('row'),
            'mapping_outflow_name': out_info.get('name', ''),
            'seen_in_quicken': pid in quicken_set,
            'flags': _row_flags(pid, inf_wp, out_wp, inf_info, out_info, quicken_set),
        })

    cat_preview = mapping.category_rules[:40]
    acct_preview = [
        {'account': k, **{kk: vv for kk, vv in v.items() if kk != 'source_row'}}
        for k, v in sorted(mapping.account_mapping.items(), key=lambda x: x[1].get('row', 0))[:30]
    ]

    pid_pregate = None
    if quicken_path and Path(quicken_path).is_file():
        try:
            pid_pregate = check_property_ids_for_generate(quicken_path, mapping, prior_path)
        except Exception:
            pid_pregate = None

    return {
        'properties': properties,
        'mapping_validation': val,
        'category_rules_preview': cat_preview,
        'account_mapping_preview': acct_preview,
        'quicken_property_ids': sorted(quicken_set),
        'pid_pregate': pid_pregate,
    }


def _row_flags(pid, inf_wp, out_wp, inf_info, out_info, quicken_set):
    flags = []
    if pid in quicken_set:
        if not inf_wp.get('row'):
            flags.append('quicken_but_missing_workpaper_inflow')
        if not out_wp.get('row'):
            flags.append('quicken_but_missing_workpaper_outflow')
        if not inf_info.get('row'):
            flags.append('quicken_but_missing_mapping_inflow')
        if not out_info.get('row'):
            flags.append('quicken_but_missing_mapping_outflow')
    if inf_wp.get('row') and inf_info.get('row'):
        if inf_wp['row'] != inf_info.get('row'):
            flags.append('inflow_row_mismatch')
    if out_wp.get('row') and out_info.get('row'):
        if out_wp['row'] != out_info.get('row'):
            flags.append('outflow_row_mismatch')
    return flags
