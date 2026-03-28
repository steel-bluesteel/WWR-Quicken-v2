"""Tests for property hub PID checks."""
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
import pytest

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from wwr_app.engine.mapping import MappingEngine  # noqa: E402
from wwr_app.engine.property_hub import (  # noqa: E402
    check_property_ids_for_generate,
    collect_quicken_property_ids,
)
from wwr_app.engine.router import TransactionRouter  # noqa: E402
from wwr_app.engine.property_setup import (  # noqa: E402
    PropertySetupError,
    remove_property_from_mapping_file,
)
from wwr_app.engine.workpaper_layout import workpaper_property_id_sets  # noqa: E402


def _build_minimal_mapping(path, inflow_pid='1111', outflow_pid='1111'):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ws_in = wb.create_sheet('Inflows - Property Mapping')
    ws_out = wb.create_sheet('Outflows - Property Mapping')
    ws_cat = wb.create_sheet('Category Routing Rules')
    ws_acct = wb.create_sheet('Account Mapping')
    ws_in.cell(6, 1, inflow_pid)
    ws_in.cell(6, 2, 7)
    ws_in.cell(6, 3, 'Prop A')
    ws_out.cell(6, 1, outflow_pid)
    ws_out.cell(6, 2, 7)
    ws_out.cell(6, 3, 'Prop A')
    ws_acct.cell(5, 1, 'WF - Checking xx 828')
    ws_acct.cell(5, 2, 7)
    ws_acct.cell(5, 3, 'WF - Checking xx 828')
    wb.save(path)
    wb.close()


def _build_minimal_workpaper(path, inflow_pid='1111', outflow_pid='1111'):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ws = wb.create_sheet('Inflows')
    ws.cell(7, 1, f'Alpha ({inflow_pid})')
    ws.cell(10, 1, 'Total Inflows')
    ws.cell(10, 3, '=SUM(C7:C9)')
    ws2 = wb.create_sheet('Outflows')
    ws2.cell(7, 1, f'Alpha ({outflow_pid})')
    ws2.cell(10, 1, 'Total Outflows')
    ws2.cell(10, 3, '=SUM(C7:C9)')
    wb.save(path)
    wb.close()


def _build_quicken_with_property(path, pid='9999'):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.cell(1, 1, 'January 2025 — Export')
    ws.cell(4, 1, 'Date')
    ws.cell(4, 2, 'Description')
    ws.cell(4, 3, 'Category')
    ws.cell(4, 4, 'Amount')
    ws.cell(5, 1, datetime(2025, 1, 5))
    ws.cell(5, 2, f'Other ({pid})')
    ws.cell(5, 3, 'Other Inc')
    ws.cell(5, 4, 100)
    wb.save(path)
    wb.close()


def test_collect_quicken_property_ids(tmp_path):
    q = tmp_path / 'q.xlsx'
    _build_quicken_with_property(q, '0420')
    assert collect_quicken_property_ids(q) == ['0420']


def test_pid_gate_blocks_when_quicken_has_unknown_pid(tmp_path):
    prior = tmp_path / 'prior.xlsx'
    mapping = tmp_path / 'mapping.xlsx'
    quicken = tmp_path / 'quicken.xlsx'
    _build_minimal_workpaper(prior)
    _build_minimal_mapping(mapping, '1111', '1111')
    _build_quicken_with_property(quicken, '9999')

    m = MappingEngine(str(mapping))
    result = check_property_ids_for_generate(str(quicken), m, str(prior))
    assert result['blocking_errors']
    assert '9999' in result['blocking_errors'][0]


def test_pid_gate_passes_when_aligned(tmp_path):
    prior = tmp_path / 'prior.xlsx'
    mapping = tmp_path / 'mapping.xlsx'
    quicken = tmp_path / 'quicken.xlsx'
    _build_minimal_workpaper(prior)
    _build_minimal_mapping(mapping, '1111', '1111')
    _build_quicken_with_property(quicken, '1111')

    m = MappingEngine(str(mapping))
    result = check_property_ids_for_generate(str(quicken), m, str(prior))
    assert not result['blocking_errors']


def test_router_unmatched_when_mapping_has_pid_not_on_workpaper(tmp_path):
    """Quicken + mapping agree on 1111, but prior workpaper column A only has another property."""
    prior = tmp_path / 'prior.xlsx'
    mapping = tmp_path / 'mapping.xlsx'
    quicken = tmp_path / 'quicken.xlsx'
    _build_minimal_workpaper(prior, inflow_pid='2222', outflow_pid='2222')
    _build_minimal_mapping(mapping, '1111', '1111')
    _build_quicken_with_property(quicken, '1111')

    from wwr_app.engine.parser import QuickenParser

    m = MappingEngine(str(mapping))
    wp_sets = workpaper_property_id_sets(str(prior))
    txns = QuickenParser(str(quicken)).get_transactions()
    router = TransactionRouter(m, workpaper_property_ids=wp_sets)
    router.route_all(txns)
    assert len(router.unmatched) == 1
    assert router.unmatched[0].get('unmatched_code') == 'workpaper_row_missing'
    assert router.unmatched[0].get('reason') == ''
    fix = router.unmatched[0]['workpaper_fix']
    assert fix['property_id'] == '1111'
    assert fix['excel_row'] == 7
    assert fix.get('property_name') == 'Prop A'
    assert 'Prop A' in fix['column_a_example']
    assert sum(v['amount'] for v in router.inflows.values()) == 0


def test_remove_property_from_mapping_deletes_rows(tmp_path):
    src = tmp_path / 'm.xlsx'
    dst = tmp_path / 'm_out.xlsx'
    _build_minimal_mapping(src)
    remove_property_from_mapping_file(str(src), str(dst), '1111')
    m = MappingEngine(str(dst))
    assert '1111' not in m.inflow_properties
    assert '1111' not in m.outflow_properties


def test_remove_property_from_mapping_composite_updates_column_a(tmp_path):
    src = tmp_path / 'm.xlsx'
    dst = tmp_path / 'm_out.xlsx'
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ws_in = wb.create_sheet('Inflows - Property Mapping')
    ws_out = wb.create_sheet('Outflows - Property Mapping')
    wb.create_sheet('Category Routing Rules')
    ws_acct = wb.create_sheet('Account Mapping')
    ws_in.cell(6, 1, '0106/0107')
    ws_in.cell(6, 2, 12)
    ws_in.cell(6, 3, 'Combined')
    ws_out.cell(6, 1, '0106/0107')
    ws_out.cell(6, 2, 12)
    ws_out.cell(6, 3, 'Combined')
    ws_acct.cell(5, 1, 'WF - Checking xx 828')
    ws_acct.cell(5, 2, 7)
    ws_acct.cell(5, 3, 'WF - Checking xx 828')
    wb.save(src)
    wb.close()
    remove_property_from_mapping_file(str(src), str(dst), '0106')
    wb2 = openpyxl.load_workbook(dst)
    assert wb2['Inflows - Property Mapping'].cell(6, 1).value == '0107'
    assert wb2['Outflows - Property Mapping'].cell(6, 1).value == '0107'
    wb2.close()


def test_remove_property_from_mapping_not_found(tmp_path):
    src = tmp_path / 'm.xlsx'
    dst = tmp_path / 'm_out.xlsx'
    _build_minimal_mapping(src)
    with pytest.raises(PropertySetupError, match='not found'):
        remove_property_from_mapping_file(str(src), str(dst), '9999')


def test_router_routes_when_workpaper_matches_mapping(tmp_path):
    prior = tmp_path / 'prior.xlsx'
    mapping = tmp_path / 'mapping.xlsx'
    quicken = tmp_path / 'quicken.xlsx'
    _build_minimal_workpaper(prior)
    _build_minimal_mapping(mapping, '1111', '1111')
    _build_quicken_with_property(quicken, '1111')

    from wwr_app.engine.parser import QuickenParser

    m = MappingEngine(str(mapping))
    wp_sets = workpaper_property_id_sets(str(prior))
    txns = QuickenParser(str(quicken)).get_transactions()
    router = TransactionRouter(m, workpaper_property_ids=wp_sets)
    router.route_all(txns)
    assert len(router.unmatched) == 0
    assert router.inflows.get(7, {}).get('amount') == 100
