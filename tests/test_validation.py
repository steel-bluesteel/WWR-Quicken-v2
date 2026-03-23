"""
Validation unit tests.
"""
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from wwr_app.engine.parser import QuickenParser
from wwr_app.engine.router import TransactionRouter
from wwr_app.engine.mapping import MappingEngine


def test_parser_month_detection():
    """Parser should detect month from Quicken title row."""
    quicken_dir = PROJECT_ROOT / "02 - Quicken Monthly Exports"
    if not quicken_dir.exists():
        return  # Skip if no data
    for f in quicken_dir.glob("*.xlsx"):
        try:
            p = QuickenParser(str(f))
            summary = p.get_summary()
            assert summary.get("month") in range(1, 13), f"Invalid month from {f.name}"
            assert summary.get("year"), f"Missing year from {f.name}"
        except Exception as e:
            raise AssertionError(f"Parser failed on {f.name}: {e}")


def test_router_internal_transfer_skip():
    """Internal transfers (bracket category) should be skipped."""
    # Create minimal mapping
    mapping_path = PROJECT_ROOT / "05 - Category Mapping" / "Category Mapping - Quicken to Excel.xlsx"
    if not mapping_path.exists():
        return
    mapping = MappingEngine(str(mapping_path))
    router = TransactionRouter(mapping)
    txn = {
        "date": None,
        "description": "Transfer",
        "category": "[WF - Checking xx828]",
        "amount": 100,
        "property_id": None,
    }
    router._route_one(txn)
    assert len(router.unmatched) == 0
    assert sum(v["amount"] for v in router.inflows.values()) == 0
    assert sum(v["amount"] for v in router.outflows.values()) == 0
