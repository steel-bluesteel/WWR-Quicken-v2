"""
Retain last N prior + mapping file pairs for restore (recovery / undo uploads).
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


def record_prior_mapping_snapshot(state, config_dir, uploads_dir, app_version=None, changelog=None):
    """
    After prior + mapping are both present, copy files to snapshots and prepend meta to state['snapshots'].
    Trims to MAX_SNAPSHOTS and removes old snapshot directories.

    app_version: generator release (e.g. '2.2') stored on the checkpoint for accurate UI labels.
    changelog: optional list of human-readable change descriptions from diff_mapping_states().
    """
    prior = state.get('prior')
    mapping = state.get('mapping')
    if not prior or not mapping:
        return state

    root = _snapshot_root(config_dir)
    snap_id = datetime.now().strftime('%Y%m%d_%H%M%S') + '_' + uuid.uuid4().hex[:8]
    snap_dir = root / snap_id
    snap_dir.mkdir(parents=True, exist_ok=True)

    shutil.copy2(prior['path'], snap_dir / 'prior.xlsx')
    shutil.copy2(mapping['path'], snap_dir / 'mapping.xlsx')
    av = str(app_version).strip() if app_version is not None else None
    cl = list(changelog) if changelog else []
    meta = {
        'prior_filename': prior.get('filename') or 'prior.xlsx',
        'mapping_filename': mapping.get('filename') or 'mapping.xlsx',
        'app_version': av,
        'changelog': cl,
    }
    (snap_dir / META_FILE).write_text(json.dumps(meta), encoding='utf-8')

    entry = {
        'id': snap_id,
        'created_at': datetime.now().isoformat(),
        'prior_filename': meta['prior_filename'],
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


def resolve_snapshot_prior_download(config_dir, snapshot_id):
    """Return (absolute path to prior.xlsx, suggested download filename). Raises FileNotFoundError."""
    sid = (snapshot_id or '').strip()
    if not sid or '..' in sid or '/' in sid or '\\' in sid:
        raise FileNotFoundError('Invalid snapshot')
    snap_dir = Path(config_dir) / SNAPSHOT_SUBDIR / sid
    prior_path = snap_dir / 'prior.xlsx'
    if not prior_path.is_file():
        raise FileNotFoundError('Snapshot not found')
    download_name = 'workpaper.xlsx'
    meta_path = snap_dir / META_FILE
    if meta_path.is_file():
        try:
            meta = json.loads(meta_path.read_text(encoding='utf-8'))
            fn = meta.get('prior_filename')
            if fn and isinstance(fn, str) and fn.lower().endswith('.xlsx'):
                download_name = fn
        except (json.JSONDecodeError, OSError):
            pass
    return prior_path.resolve(), download_name


def restore_prior_mapping_snapshot(snapshot_id, state, config_dir, uploads_dir, scope='both'):
    """Copy snapshot files back to uploads/ and update state.

    scope:
      - ``both``: restore workpaper (prior) and mapping
      - ``mapping``: only category mapping (workpaper unchanged)
      - ``workpaper``: only workpaper / prior (mapping unchanged)
    """
    scope = (scope or 'both').strip().lower()
    if scope not in ('both', 'mapping', 'workpaper'):
        scope = 'both'

    root = _snapshot_root(config_dir)
    snap_dir = root / snapshot_id
    if not snap_dir.is_dir():
        raise FileNotFoundError('Snapshot not found')
    meta_path = snap_dir / META_FILE
    if meta_path.exists():
        meta = json.loads(meta_path.read_text(encoding='utf-8'))
        prior_fn = meta.get('prior_filename', 'prior.xlsx')
        map_fn = meta.get('mapping_filename', 'mapping.xlsx')
    else:
        prior_fn, map_fn = 'prior.xlsx', 'mapping.xlsx'

    now = datetime.now().isoformat()
    if scope in ('both', 'workpaper'):
        prior_dest = Path(uploads_dir) / f"prior_{prior_fn}"
        shutil.copy2(snap_dir / 'prior.xlsx', prior_dest)
        state['prior'] = {
            'filename': prior_fn,
            'path': str(prior_dest.resolve()),
            'uploaded_at': now,
        }

    if scope in ('both', 'mapping'):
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


def clear_all_snapshots(config_dir):
    root = Path(config_dir) / SNAPSHOT_SUBDIR
    if root.is_dir():
        shutil.rmtree(root, ignore_errors=True)
