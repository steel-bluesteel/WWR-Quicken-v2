#!/usr/bin/env python3
"""
WWR Cash Flow Generator — CLI
Usage: python -m wwr_app.main --prior path/to/prior.xlsx --quicken path/to/feb.xlsx --balances path/to/balances.xlsx --output path/to/out.xlsx
"""
import argparse
import sys
from pathlib import Path

from wwr_app.config import resolve_path
from wwr_app.engine.parser import QuickenParser
from wwr_app.engine.router import TransactionRouter
from wwr_app.engine.generator import ReportGenerator
from wwr_app.engine.mapping import MappingEngine
from wwr_app.engine.balances import BalanceParser
from wwr_app.engine.validator import Validator
from wwr_app.engine.formatter import format_workbook
from wwr_app.engine import guardrails
from wwr_app.engine.workpaper_layout import workpaper_property_id_sets
import pandas as pd


def main():
    parser = argparse.ArgumentParser(
        description="WWR Cash Flow Generator: Prior workpaper + Quicken export + balances → new workpaper"
    )
    parser.add_argument("--prior", required=True, help="Path to prior month's completed workpaper (.xlsx)")
    parser.add_argument("--quicken", required=True, help="Path to this month's Quicken export (.xlsx)")
    parser.add_argument("--balances", required=True, help="Path to BALANCES AT MONTH END.xlsx")
    parser.add_argument("--output", required=True, help="Path for output workpaper (.xlsx)")
    parser.add_argument("--mapping", help="Path to Category Mapping file (optional if in default location)")
    parser.add_argument("--answer-key", help="Path to answer key for Layer 1 validation")
    parser.add_argument("--no-format", action="store_true", help="Skip post-generation formatting")
    args = parser.parse_args()

    prior_path = resolve_path(args.prior)
    quicken_path = resolve_path(args.quicken)
    balances_path = resolve_path(args.balances)
    output_path = resolve_path(args.output)

    if not prior_path.exists():
        print(f"Error: Prior workpaper not found: {prior_path}", file=sys.stderr)
        sys.exit(1)
    if not quicken_path.exists():
        print(f"Error: Quicken export not found: {quicken_path}", file=sys.stderr)
        sys.exit(1)
    if not balances_path.exists():
        print(f"Error: Balances file not found: {balances_path}", file=sys.stderr)
        sys.exit(1)

    from wwr_app.config import PROJECT_ROOT, FOLDERS
    mapping_path = resolve_path(args.mapping) if args.mapping else None
    if not mapping_path:
        mapping_path = PROJECT_ROOT / FOLDERS["mapping"] / "Category Mapping - Quicken to Excel.xlsx"
    if not mapping_path.exists():
        print(f"Error: Mapping file not found: {mapping_path}", file=sys.stderr)
        sys.exit(1)

    print("Loading mapping...")
    mapping = MappingEngine(str(mapping_path))

    print("Parsing Quicken export...")
    quicken_parser = QuickenParser(str(quicken_path))
    transactions = quicken_parser.get_transactions()
    summary = quicken_parser.get_summary()

    target_month = summary.get("month")
    target_year = summary.get("year", 2025)
    if not target_month:
        print("Error: Could not detect month from Quicken file.", file=sys.stderr)
        sys.exit(1)
    print(f"Target: {summary.get('month_name', '')} {target_year}")

    print("Loading balances...")
    bal_parser = BalanceParser(str(balances_path))
    balances = bal_parser.get_balances(target_month)
    prev_balances = bal_parser.get_balances(target_month - 1) if target_month > 1 else None
    bal_parser.close()

    print("Running guardrails...")
    warnings = guardrails.check_all(
        str(prior_path), mapping, balances, target_month, summary
    )
    blocking = [w for w in warnings if w["level"] == "error"]
    if blocking:
        for w in blocking:
            print(f"Error: {w['action']}", file=sys.stderr)
        sys.exit(1)
    for w in warnings:
        if w["level"] == "warning":
            print(f"Warning: {w['message']}")

    print("Routing transactions...")
    wp_pid_sets = workpaper_property_id_sets(str(prior_path))
    router = TransactionRouter(mapping, workpaper_property_ids=wp_pid_sets)
    router.route_all(transactions)
    results = router.get_results()

    print(f"Routed: {results['stats']['total_routed']}, Unmatched: {results['stats']['total_unmatched']}")
    if results['unmatched']:
        print("\n  Unmatched transactions:")
        for u in results['unmatched']:
            print(f"    {u['date']}  ${u['amount']:>12,.2f}  {u['description']}")
            if u.get('unmatched_code') == 'workpaper_row_missing' and u.get('workpaper_fix'):
                f = u['workpaper_fix']
                print(
                    f"      Mapping vs prior workpaper: add property {f.get('property_id')} on "
                    f"{f.get('tab_label')} at Excel row {f.get('excel_row')} "
                    f"(column A e.g. {f.get('column_a_example')})."
                )
            else:
                print(f"      Reason: {u.get('reason') or 'No routing rule matched'}")
        print()
    if results.get('warnings'):
        print(f"  Routed with warnings ({len(results['warnings'])}):")
        for w in results['warnings']:
            print(f"    {w['date']}  ${w['amount']:>12,.2f}  {w['description']}")
            print(f"      Warning: {w['reason']}")
        print()

    print("Loading Quicken raw data for Data Set tab...")
    quicken_df = pd.read_excel(str(quicken_path), header=None)
    for i in range(min(10, len(quicken_df))):
        vals = [str(v).strip() for v in quicken_df.iloc[i] if pd.notna(v)]
        if "Date" in vals and "Description" in vals:
            quicken_df = pd.read_excel(str(quicken_path), header=i)
            break

    print("Generating report...")
    gen = ReportGenerator(str(prior_path), target_month, target_year)
    gen.populate(results, balances, quicken_df, mapping=mapping, prev_balances=prev_balances)
    gen.save(str(output_path))

    if not args.no_format:
        print("Applying formatting...")
        import openpyxl
        wb = openpyxl.load_workbook(str(output_path))
        format_workbook(wb)
        wb.save(str(output_path))
        wb.close()

    print("Validating...")
    validator = Validator(
        str(output_path),
        answer_key_path=str(resolve_path(args.answer_key)) if args.answer_key else None,
        quicken_summary=summary,
        router_results=results,
        balances=balances,
    )
    validation = validator.validate_all()

    print(f"Validation: {validation['overall']}")
    for k, v in validation.items():
        if isinstance(v, dict) and "details" in v:
            for d in v["details"]:
                print(f"  {d}")

    if validation["overall"] == "fail":
        sys.exit(1)

    print(f"\nOutput saved to: {output_path}")


if __name__ == "__main__":
    main()
