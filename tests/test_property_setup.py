"""
Unit tests for property_setup (in-memory workbooks).
Run: pytest tests/test_property_setup.py -v
"""
import sys
from pathlib import Path

import openpyxl
import pytest

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from wwr_app.engine.property_setup import (  # noqa: E402
    PropertySetupError,
    add_property_to_workpaper_and_mapping,
    normalize_property_id,
)
from wwr_app.engine.workpaper_layout import scan_tab_rows  # noqa: E402


def _build_minimal_mapping(path):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ws_in = wb.create_sheet('Inflows - Property Mapping')
    ws_out = wb.create_sheet('Outflows - Property Mapping')
    ws_cat = wb.create_sheet('Category Routing Rules')
    ws_acct = wb.create_sheet('Account Mapping')
    ws_in.cell(6, 1, '1111')
    ws_in.cell(6, 2, 7)
    ws_in.cell(6, 3, 'Prop A')
    ws_out.cell(6, 1, '1111')
    ws_out.cell(6, 2, 7)
    ws_out.cell(6, 3, 'Prop A')
    ws_acct.cell(5, 1, 'WF - Checking xx 828')
    ws_acct.cell(5, 2, 7)
    ws_acct.cell(5, 3, 'WF - Checking xx 828')
    wb.save(path)
    wb.close()


def _build_minimal_workpaper(path):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ws = wb.create_sheet('Inflows')
    ws.cell(7, 1, 'Alpha (1111)')
    ws.cell(8, 1, 'Beta (2222)')
    ws.cell(9, 1, 'Gamma (3333)')
    ws.cell(10, 1, 'Other:')
    ws.cell(11, 1, 'Total Inflows')
    ws.cell(11, 3, '=SUM(C7:C10)')
    ws2 = wb.create_sheet('Outflows')
    ws2.cell(7, 1, 'Alpha (1111)')
    ws2.cell(8, 1, 'Beta (2222)')
    ws2.cell(9, 1, 'Gamma (3333)')
    ws2.cell(10, 1, 'Other:')
    ws2.cell(11, 1, 'Total Outflows')
    ws2.cell(11, 3, '=SUM(C7:C10)')
    ws_sum = wb.create_sheet('2025 Summary by Month')
    ws_sum.cell(12, 3, '=Inflows!C11')
    ws_sum.cell(24, 3, '=Outflows!C11')
    wb.save(path)
    wb.close()


def test_normalize_property_id():
    assert normalize_property_id('42') == '0042'
    assert normalize_property_id('1234') == '1234'
    with pytest.raises(PropertySetupError):
        normalize_property_id('12a')
    with pytest.raises(PropertySetupError):
        normalize_property_id('12345')


def test_add_property_updates_workbook_and_mapping(tmp_path):
    prior = tmp_path / 'prior.xlsx'
    mapping = tmp_path / 'mapping.xlsx'
    wo = tmp_path / 'out_prior.xlsx'
    mo = tmp_path / 'out_mapping.xlsx'
    _build_minimal_workpaper(prior)
    _build_minimal_mapping(mapping)

    result = add_property_to_workpaper_and_mapping(
        str(prior), str(mapping), '9999', 'New Prop', str(wo), str(mo)
    )
    assert result['property_id'] == '9999'
    assert result['inflow_row'] == 10
    assert result['outflow_row'] == 10

    wb = openpyxl.load_workbook(wo)
    assert str(wb['Inflows'].cell(10, 1).value) == '9999'
    assert str(wb['Inflows'].cell(10, 2).value) == 'New Prop'
    assert str(wb['Inflows'].cell(11, 1).value).lower().startswith('other')
    assert str(wb['Outflows'].cell(10, 1).value) == '9999'
    assert str(wb['Outflows'].cell(10, 2).value) == 'New Prop'
    assert str(wb['Outflows'].cell(11, 1).value).lower().startswith('other')
    total_cell = wb['Inflows'].cell(12, 3).value
    assert 'SUM' in str(total_cell).upper()
    assert ':C11)' in str(total_cell).replace('c', 'C') or ':c11)' in str(total_cell).lower()
    assert wb['2025 Summary by Month'].cell(12, 3).value == '=Inflows!C12'
    assert wb['2025 Summary by Month'].cell(24, 3).value == '=Outflows!C12'
    wb.close()

    mwb = openpyxl.load_workbook(mo)
    rows_in = [mwb['Inflows - Property Mapping'].cell(r, 1).value for r in range(6, 10)]
    assert '9999' in [str(x) for x in rows_in if x is not None]
    mwb.close()


def test_add_property_rejects_duplicate(tmp_path):
    prior = tmp_path / 'prior.xlsx'
    mapping = tmp_path / 'mapping.xlsx'
    _build_minimal_workpaper(prior)
    _build_minimal_mapping(mapping)
    with pytest.raises(PropertySetupError, match='already'):
        add_property_to_workpaper_and_mapping(
            str(prior), str(mapping), '1111', 'Dup', str(tmp_path / 'o1.xlsx'), str(tmp_path / 'm1.xlsx')
        )


def test_scan_tab_rows_finds_total_after_insert_style_layout(tmp_path):
    prior = tmp_path / 'prior.xlsx'
    _build_minimal_workpaper(prior)
    wb = openpyxl.load_workbook(prior)
    m = scan_tab_rows(wb, 'Inflows')
    assert m['total_row'] == 11
    assert m['other_row'] == 10
    assert '1111' in m['properties']
    wb.close()


def _build_uniform_style_inflows_extended_total(path):
    """Mirrors shifted uniform workpaper: footer grand total below row 59 (row 60)."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ws = wb.create_sheet('Inflows')
    ws.cell(7, 1, 'Property Draws:')
    for i, r in enumerate(range(8, 55)):
        ws.cell(r, 1, str(2000 + i))
        ws.cell(r, 2, f'Property {i}')
    ws.cell(56, 1, 'Other:')
    ws.cell(56, 2, 'RE Tax accrual')
    ws.cell(57, 2, 'Vail Lizard 2500 LLC Distribution')
    ws.cell(60, 15, '=SUM(O7:O59)')
    ws.cell(60, 3, '=SUM(C7:C59)')
    wb.save(path)
    wb.close()


def _build_uniform_style_outflows_extended_total(path):
    """Footer total on row 56 with O6:O55; Other remains on row 53."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ws = wb.create_sheet('Outflows')
    ws.cell(6, 1, 'Contributions:')
    for i, r in enumerate(range(7, 53)):
        ws.cell(r, 1, str(3000 + i))
        ws.cell(r, 2, f'Out prop {i}')
    ws.cell(53, 1, 'Other:')
    ws.cell(54, 1, '2049')
    ws.cell(54, 2, '6800 Baseline')
    ws.cell(55, 1, '2650')
    ws.cell(55, 2, 'BJ Baseline')
    ws.cell(56, 15, '=SUM(O6:O55)')
    ws.cell(56, 3, '=SUM(C6:C55)')
    wb.save(path)
    wb.close()


def test_scan_tab_rows_uniform_inflows_total_below_row_59(tmp_path):
    p = tmp_path / 'uniform_in.xlsx'
    _build_uniform_style_inflows_extended_total(p)
    wb = openpyxl.load_workbook(p)
    m = scan_tab_rows(wb, 'Inflows')
    assert m['total_row'] == 60
    assert m['other_row'] == 56
    assert m['properties'].get('2000') == 8
    assert m['properties'].get('2046') == 54
    wb.close()


def test_scan_tab_rows_uniform_outflows_total_row_56(tmp_path):
    p = tmp_path / 'uniform_out.xlsx'
    _build_uniform_style_outflows_extended_total(p)
    wb = openpyxl.load_workbook(p)
    m = scan_tab_rows(wb, 'Outflows')
    assert m['total_row'] == 56
    assert m['other_row'] == 53
    assert m['properties'].get('3000') == 7
    assert m['properties'].get('2049') == 54
    wb.close()
