"""Checkpoint / snapshot recording."""
import json
from pathlib import Path

from wwr_app.engine.snapshots import record_prior_mapping_snapshot


def test_record_snapshot_stores_app_version_in_state_and_meta(tmp_path):
    uploads = tmp_path / "uploads"
    cfg = tmp_path / "config"
    uploads.mkdir()
    prior = uploads / "prior.xlsx"
    mapping = uploads / "mapping.xlsx"
    prior.write_bytes(b"p")
    mapping.write_bytes(b"m")
    state = {
        "prior": {"filename": "prior.xlsx", "path": str(prior)},
        "mapping": {"filename": "mapping.xlsx", "path": str(mapping)},
        "snapshots": [],
    }
    out = record_prior_mapping_snapshot(
        state, str(cfg), str(uploads), app_version="2.2"
    )
    assert len(out["snapshots"]) == 1
    entry = out["snapshots"][0]
    assert entry["app_version"] == "2.2"

    meta_path = Path(cfg) / "snapshots" / entry["id"] / "_snapshot_meta.json"
    meta = json.loads(meta_path.read_text(encoding="utf-8"))
    assert meta["app_version"] == "2.2"
    assert meta["prior_filename"] == "prior.xlsx"
    assert meta["mapping_filename"] == "mapping.xlsx"


def test_record_snapshot_without_app_version_stores_null(tmp_path):
    uploads = tmp_path / "uploads"
    cfg = tmp_path / "config"
    uploads.mkdir()
    prior = uploads / "prior.xlsx"
    mapping = uploads / "mapping.xlsx"
    prior.write_bytes(b"p")
    mapping.write_bytes(b"m")
    state = {
        "prior": {"filename": "prior.xlsx", "path": str(prior)},
        "mapping": {"filename": "mapping.xlsx", "path": str(mapping)},
        "snapshots": [],
    }
    out = record_prior_mapping_snapshot(state, str(cfg), str(uploads))
    assert out["snapshots"][0]["app_version"] is None


def test_snapshot_checkpoint_title_rules():
    """Mirror JS snapshotCheckpointTitle: Checkpoint #k · App v… · Pinned|Working."""

    def checkpoint_title(app_version, index, total, fallback="2.2"):
        av = (app_version and str(app_version).strip()) or fallback
        k = index + 1
        is_pinned = total >= 2 and index >= total - 2
        tier = "Pinned" if is_pinned else "Working"
        title = f"Checkpoint #{k} · App v{av} · {tier}"
        is_working = not is_pinned
        return title, is_working

    # Five items: #1–#3 Working; #4–#5 Pinned
    assert checkpoint_title("2.2", 0, 5) == ("Checkpoint #1 · App v2.2 · Working", True)
    assert checkpoint_title("2.2", 1, 5) == ("Checkpoint #2 · App v2.2 · Working", True)
    assert checkpoint_title("2.2", 2, 5) == ("Checkpoint #3 · App v2.2 · Working", True)
    assert checkpoint_title("2.2", 3, 5) == ("Checkpoint #4 · App v2.2 · Pinned", False)
    assert checkpoint_title("2.2", 4, 5) == ("Checkpoint #5 · App v2.2 · Pinned", False)

    # Two items: both Pinned
    assert checkpoint_title("3.0", 0, 2) == ("Checkpoint #1 · App v3.0 · Pinned", False)
    assert checkpoint_title("3.0", 1, 2) == ("Checkpoint #2 · App v3.0 · Pinned", False)

    # One item: Working only
    assert checkpoint_title("2.2", 0, 1) == ("Checkpoint #1 · App v2.2 · Working", True)
