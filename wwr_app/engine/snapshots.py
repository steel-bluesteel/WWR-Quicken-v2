"""
Retain last N mapping file versions for restore (recovery / undo).
Simplified: only tracks mapping files, not workpapers. The workpaper is the
user's live document — the mapping is the thing you version and roll back.
"""
import json
import shutil
import uuid
from datetime import datetime
from pathlib import Path

MAX_SNAPSHOTS = 5
SNAPSHOT_SUBDIR = "snapshots"
META_FILE = "_snapshot_meta.json"


def _snapshot_root(config_dir):
    root = Path(config_dir) / SNAPSHOT_SUBDIR
    root.mkdir(parents=True, exist_ok=True)
    return root


def record_mapping_snapshot(state, config_dir, uploads_dir, app_version=None, changelog=None):
    """
    After a mapping is present, copy it to snapshots and prepend meta to state['snapshots'].
    Trims to MAX_SNAPSHOTS and removes old snapshot directories.

    app_version: generator release (e.g. '2.2') stored on the checkpoint.
    changelog: optional list of human-readable change descriptions from diff_mapping_states().
    """
    mapping = state.get('mapping')
    if not mapping:
        return state

    root = _snapshot_root(config_dir)
    snap_id = datetime.now().strftime('%Y%m%d_%H%M%S') + '_' + uuid.uuid4().hex[:8]
    snap_dir = root / snap_id
    snap_dir.mkdir(parents=True, exist_ok=True)

    shutil.copy2(mapping['path'], snap_dir / 'mapping.xlsx')
    av = str(app_version).strip() if app_version is not None else None
    cl = list(changelog) if changelog else []
    meta = {
        'mapping_filename': mapping.get('filename') or 'mapping.xlsx',
        'app_version': av,
        'changelog': cl,
    }
    (snap_dir / META_FILE).write_text(json.dumps(meta), encoding='utf-8')

    entry = {
        'id': snap_id,
        'created_at': datetime.now().isoformat(),
        'mapping_filename': meta['mapping_filename'],
        'app_version': av,
        'changelog': cl,
    }
    snaps = list(state.get('snapshots') or [])
    snaps.insert(0, entry)
    for s in snaps[MAX_SNAPSHOTS:]:
        old_dir = root / s['id']
        if old_dir.is_dir():
            shutil.rmtree(old_dir, ignore_errors=True)
    state['snapshots'] = snaps[:MAX_SNAPSHOTS]
    return state


# Keep old name as alias for backward compat during transition
record_prior_mapping_snapshot = record_mapping_snapshot


def restore_mapping_snapshot(snapshot_id, state, config_dir, uploads_dir):
    """Copy snapshot mapping file back to uploads/ and update state."""
    root = _snapshot_root(config_dir)
    snap_dir = root / snapshot_id
    if not snap_dir.is_dir():
        raise FileNotFoundError('Snapshot not found')
    meta_path = snap_dir / META_FILE
    if meta_path.exists():
        meta = json.loads(meta_path.read_text(encoding='utf-8'))
        map_fn = meta.get('mapping_filename', 'mapping.xlsx')
    else:
        map_fn = 'mapping.xlsx'

    now = datetime.now().isoformat()
    map_dest = Path(uploads_dir) / f"mapping_{map_fn}"
    shutil.copy2(snap_dir / 'mapping.xlsx', map_dest)
    state['mapping'] = {
        'filename': map_fn,
        'path': str(map_dest.resolve()),
        'uploaded_at': now,
    }
    try:
        from wwr_app.engine.mapping import MappingEngine
        m = MappingEngine(str(map_dest))
        state['mapping_validation'] = m.get_validation_summary()
    except Exception as e:
        state['mapping_validation'] = {'valid': False, 'error': str(e)}

    return state


# Keep old name as alias
def restore_prior_mapping_snapshot(snapshot_id, state, config_dir, uploads_dir, scope='both'):
    """Backward-compat wrapper — scope is ignored, always restores mapping only."""
    return restore_mapping_snapshot(snapshot_id, state, config_dir, uploads_dir)


def clear_all_snapshots(config_dir):
    root = Path(config_dir) / SNAPSHOT_SUBDIR
    if root.is_dir():
        shutil.rmtree(root, ignore_errors=True)
