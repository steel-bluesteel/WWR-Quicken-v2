"""
Guardrails Module
Pre-generation checks for prior workpaper + Quicken + balances flow.
Every warning includes a plain-English explanation of what to do about it.
"""
import openpyxl
import re


def check_all(workpaper_path, mapping, balances, target_month, quicken_summary=None):
    """Run all pre-generation checks. Returns list of warning dicts.
    Each warning has: level ('error'|'warning'|'info'), message, action."""
    warnings = []

    warnings.extend(check_mapping_vs_workpaper(workpaper_path, mapping))
    warnings.extend(check_stale_balances(balances, target_month))
    warnings.extend(check_workpaper_drift(workpaper_path))

    if quicken_summary:
        warnings.extend(check_month_detection(quicken_summary))

    if mapping.validation_issues:
        for issue in mapping.validation_issues:
            warnings.append({
                'level': issue.severity,
                'message': str(issue),
                'action': issue.message,
            })

    return warnings


def check_mapping_vs_workpaper(workpaper_path, mapping):
    """Warn when the mapping file references properties not found in the workpaper."""
    warnings = []
    wb = openpyxl.load_workbook(workpaper_path)

    template_inflow_pids = set()
    if 'Inflows' in wb.sheetnames:
        ws = wb['Inflows']
        for r in range(5, 60):
            a_val = str(ws[f'A{r}'].value or '')
            for pid in re.findall(r'\d{4}', a_val):
                template_inflow_pids.add(pid)

    template_outflow_pids = set()
    if 'Outflows' in wb.sheetnames:
        ws = wb['Outflows']
        for r in range(5, 60):
            a_val = str(ws[f'A{r}'].value or '')
            for pid in re.findall(r'\d{4}', a_val):
                template_outflow_pids.add(pid)

    wb.close()

    for pid, info in mapping.inflow_properties.items():
        if not pid.isdigit():
            continue
        if pid not in template_inflow_pids:
            name = info.get('name', 'Unknown')
            warnings.append({
                'level': 'warning',
                'message': f"Property {pid} ({name}) is in the Inflows mapping but not found in the workpaper.",
                'action': f"Add property {pid} ({name}) to the Inflows tab, or update the mapping file. "
                          f"Data will be written to row {info['row']} regardless.",
            })

    for pid, info in mapping.outflow_properties.items():
        if not pid.isdigit():
            continue
        if pid not in template_outflow_pids:
            name = info.get('name', 'Unknown')
            warnings.append({
                'level': 'warning',
                'message': f"Property {pid} ({name}) is in the Outflows mapping but not found in the workpaper.",
                'action': f"Add property {pid} ({name}) to the Outflows tab, or update the mapping file.",
            })

    return warnings


def check_stale_balances(balances, target_month):
    """Warn if balance totals look stale for the target month."""
    warnings = []
    if not balances:
        warnings.append({
            'level': 'warning',
            'message': "No balance data found for this month.",
            'action': "Update the BALANCES AT MONTH END file with this month's ending balances before generating.",
        })
        return warnings

    total = sum(balances.values())
    if total == 0:
        warnings.append({
            'level': 'warning',
            'message': f"All account balances are zero for month {target_month}.",
            'action': "The balances file may not have been updated yet. Enter the month-end balances before generating.",
        })

    return warnings


def check_workpaper_drift(workpaper_path):
    """Check that the prior workpaper structure matches expected layout."""
    warnings = []
    wb = openpyxl.load_workbook(workpaper_path)
    existing_tabs = wb.sheetnames

    expected_bases = ['Summary by Month', 'Inflows', 'Outflows', 'Cash & Liquidity']
    for base in expected_bases:
        found = any(base.lower() in t.lower() for t in existing_tabs)
        if not found:
            warnings.append({
                'level': 'error',
                'message': f"Expected tab containing '{base}' not found in workpaper.",
                'action': f"The workpaper is missing a required tab. Make sure you're using the prior month's completed workpaper.",
            })

    # Check Summary tab labels
    summary_tab = next((t for t in existing_tabs if 'summary by month' in t.lower()), None)
    if summary_tab:
        ws = wb[summary_tab]
        expected_labels = [
            'beginning cash', 'bank interest', 'social security', 'income tax',
            'property tax', 'living expense', 'unrealized'
        ]
        found_labels = []
        for r in range(5, 45):
            a_val = str(ws[f'A{r}'].value or '').lower().strip()
            for label in expected_labels:
                if label in a_val and label not in found_labels:
                    found_labels.append(label)
        missing = [l for l in expected_labels if l not in found_labels]
        if missing:
            warnings.append({
                'level': 'warning',
                'message': f"Summary tab missing expected labels: {', '.join(missing)}.",
                'action': "The Summary tab layout may have changed. The tool will use fallback row numbers, "
                          "but results could be incorrect if rows were inserted or deleted.",
            })

    # Check Inflows/Outflows have property IDs
    for tab_name in ['Inflows', 'Outflows']:
        if tab_name not in existing_tabs:
            continue
        ws = wb[tab_name]
        has_pids = any(re.findall(r'\d{4}', str(ws[f'A{r}'].value or '')) for r in range(5, 60))
        if not has_pids:
            warnings.append({
                'level': 'warning',
                'message': f"No property IDs found in {tab_name} tab column A.",
                'action': f"The {tab_name} tab may have a different layout. Check that property rows have 4-digit IDs.",
            })

    wb.close()
    return warnings


def check_month_detection(quicken_summary):
    """Warn if month/year couldn't be auto-detected from Quicken file."""
    warnings = []
    if not quicken_summary.get('month'):
        warnings.append({
            'level': 'warning',
            'message': "Could not auto-detect the month from the Quicken export.",
            'action': "The file may not have a standard title row. Verify the correct month.",
        })
    if not quicken_summary.get('year'):
        warnings.append({
            'level': 'warning',
            'message': "Could not auto-detect the year from the Quicken export.",
            'action': "The tool will default to 2025. If this is a different year, the output may be incorrect.",
        })
    return warnings
