# Category Mapping — Quick Reference Guide

## How It Works Now

The mapping file tells the app **which property IDs exist** and **what they're called**. The workpaper tells the app **where each property lives** (which row). At generation time, the app scans the workpaper's column A, finds each property by its 4-digit ID, and writes data to the correct row automatically.

This means **row numbers in the mapping file are advisory, not load-bearing.** If the workpaper moves a property to a different row, the app finds it. No mapping change needed.

---

## Common Tasks

### Adding a New Property

1. **Add a row to the workpaper** (Inflows and/or Outflows tab) with the property name and 4-digit ID in column A — e.g., `New Property Name (0803)`
2. **Add the property to the mapping file** — property ID, name, and optionally a description pattern for fuzzy matching
3. The app will cross-validate both and confirm the link

### Removing a Property

Just remove the row from the workpaper. The mapping entry becomes inactive — the app will note it's "in mapping but not in workpaper" which is harmless. You can clean up the mapping entry whenever convenient.

### Reordering Workpaper Rows

Move rows around freely. The app scans column A each time and discovers the new layout. No mapping change needed.

### Changing a Property Name

Change the label in column A of the workpaper. As long as the 4-digit ID is still there (e.g., the `(0102)` part), routing still works.

### Editing Category Routing Rules

Edit the Category Routing Rules sheet in the mapping file through the web UI. The changelog will record exactly what you changed.

---

## What Gets Checked Automatically

When you upload the mapping and workpaper, the app runs cross-validation:

- **Property in mapping but missing from workpaper** — "Add a row for 0803 to the Inflows/Outflows tab, or remove it from the mapping."
- **Property in workpaper but missing from mapping** — "Property 0803 exists in the workpaper but isn't in the mapping. Quicken transactions for it won't be routed."
- **Property in Quicken but missing from both** — Shows up as unmatched with clear instructions on what to add.

---

## Checkpoints & Going Back in Time

Every time the mapping is saved, the app creates a checkpoint with a **changelog** — a plain-English summary of what changed:

> *"Added inflow property 0803 (New Vail Property). Changed outflow property 0102: name 'Vail Lizard 1313' → 'Vail Lizard 1313 LLC'."*

The checkpoint list on the Manage page shows these summaries. To roll back, pick the checkpoint whose changes you want to undo. The mapping file gets restored, and it works with whatever workpaper you currently have because rows are resolved at runtime.

---

## What You Don't Need to Worry About

- **Row numbers getting out of sync** — The workpaper is the source of truth for layout. The mapping doesn't control where data lands.
- **Breaking things by reordering** — Scan-based resolution means row position doesn't matter, only the property ID in column A.
- **Cryptic checkpoint names** — Checkpoints now show what changed, not just a timestamp and filename.
- **Forgetting what you changed** — The changelog tracks every edit automatically.

---

## Summary of What Changed (Technical)

For anyone maintaining the code:

1. **Inflows now route by property ID** (like outflows already did). The router stores `PID:0102` keys instead of raw row numbers. The generator resolves them via the workpaper scan at generation time.

2. **Special inflow rows** (Other, Vail 2500) use marker constants (`INFLOW_OTHER`, `INFLOW_VAIL_2500`) instead of hardcoded row numbers 48/49. The generator resolves them from label scans.

3. **Mapping editor saves produce a changelog** — `diff_mapping_states()` compares old vs. new and returns human-readable change descriptions.

4. **Snapshots store the changelog** in their metadata, so the UI can display what changed at each checkpoint.

Files changed: `router.py`, `generator.py`, `mapping_editor.py`, `snapshots.py`, `app.py`
