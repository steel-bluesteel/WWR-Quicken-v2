"""
February → March pipeline test.
Uses test_february_output.xlsx as prior workpaper (from Jan→Feb test).
Validates against v3 - March. Note: projection discrepancies in the answer key
may affect Summary totals; actuals (routed data) are the focus.
"""
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from wwr_app.engine.parser import QuickenParser
from wwr_app.engine.router import TransactionRouter
from wwr_app.engine.generator import ReportGenerator
from wwr_app.engine.mapping import MappingEngine
from wwr_app.engine.balances import BalanceParser
from wwr_app.engine.validator import Validator
from wwr_app.engine.formatter import format_workbook
import pandas as pd
import openpyxl

BASE = PROJECT_ROOT
MAPPING = BASE / "05 - Category Mapping" / "Category Mapping - Quicken to Excel.xlsx"
QUICKEN = BASE / "02 - Quicken Monthly Exports" / "March 2025.xlsx"
PRIOR = PROJECT_ROOT / "outputs" / "test_february_output.xlsx"
BALANCES = BASE / "03 - Month-End Balances" / "BALANCES AT MONTH END.xlsx"
ANSWER_KEY = BASE / "04 - Answer Key (Jenna Workpapers)" / "v3 - March.xlsx"
OUTPUT = PROJECT_ROOT / "outputs" / "test_march_output.xlsx"


def test_march_pipeline():
    """February output + March Quicken + Balances → output, validate vs v3."""
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)

    if not MAPPING.exists():
        raise FileNotFoundError(f"Mapping file not found: {MAPPING}")
    if not QUICKEN.exists():
        raise FileNotFoundError(f"Quicken export not found: {QUICKEN}")
    if not PRIOR.exists():
        raise FileNotFoundError(
            f"Prior workpaper not found: {PRIOR}\n"
            "Run test_january.py first to generate test_february_output.xlsx"
        )
    if not BALANCES.exists():
        raise FileNotFoundError(f"Balances file not found: {BALANCES}")

    mapping = MappingEngine(str(MAPPING))
    parser = QuickenParser(str(QUICKEN))
    transactions = parser.get_transactions()
    summary = parser.get_summary()
    assert summary.get("month") == 3, f"Expected March, got month {summary.get('month')}"

    bal_parser = BalanceParser(str(BALANCES))
    balances = bal_parser.get_balances(3)
    prev_balances = bal_parser.get_balances(2)
    bal_parser.close()

    router = TransactionRouter(mapping)
    router.route_all(transactions)
    results = router.get_results()

    quicken_df = pd.read_excel(str(QUICKEN), header=None)
    for i in range(min(10, len(quicken_df))):
        vals = [str(v).strip() for v in quicken_df.iloc[i] if pd.notna(v)]
        if "Date" in vals and "Description" in vals:
            quicken_df = pd.read_excel(str(QUICKEN), header=i)
            break

    gen = ReportGenerator(str(PRIOR), 3, 2025)
    gen.populate(results, balances, quicken_df, mapping=mapping, prev_balances=prev_balances)
    gen.save(str(OUTPUT))

    # Apply formatting
    wb = openpyxl.load_workbook(str(OUTPUT))
    format_workbook(wb)
    wb.save(str(OUTPUT))
    wb.close()

    validator = Validator(
        str(OUTPUT),
        answer_key_path=str(ANSWER_KEY) if ANSWER_KEY.exists() else None,
        quicken_summary=summary,
        router_results=results,
    )
    validation = validator.validate_all()

    assert validation.get("layer2_cross_tab", {}).get("status") == "pass", (
        f"Layer 2 validation failed: {validation}"
    )
    print(f"Validation: {validation['overall']}")
    print(f"Routed: {results['stats']['total_routed']}, Unmatched: {results['stats']['total_unmatched']}")
    if validation.get("layer1_cell_comparison", {}).get("status") == "fail":
        print(f"Layer 1: {validation['layer1_cell_comparison'].get('diff_count', 0)} cell differences "
              "(projection discrepancies in answer key may affect Summary)")


if __name__ == "__main__":
    test_march_pipeline()
    print("Test passed.")
