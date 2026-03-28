// State
let appState = {};
const PAGE = document.body.dataset.page || 'main';

document.addEventListener('DOMContentLoaded', () => {
    if (PAGE === 'manage') {
        setupFileInputs(['mapping']);
    } else if (PAGE === 'add-property') {
        const form = document.getElementById('apw-form');
        if (form) form.addEventListener('submit', submitAddPropertyWizard);
        setupAddPropertyFileChange();
    } else {
        setupFileInputs(['prior', 'balances']);
        const quickenInput = document.getElementById('input-quicken');
        if (quickenInput) {
            quickenInput.addEventListener('change', (e) => {
                if (e.target.files[0]) uploadFile('quicken', e.target.files[0]);
            });
        }
        const useLastOut = document.getElementById('btn-use-last-output');
        if (useLastOut) useLastOut.addEventListener('click', useLastOutputAsPrior);
        setupDropZone();
        const unmatchedRerun = document.getElementById('unmatched-rerun-btn');
        if (unmatchedRerun) {
            unmatchedRerun.addEventListener('click', () => {
                const sel = document.getElementById('month-select');
                const m = sel && sel.value;
                const params = new URLSearchParams();
                if (m) params.set('rerun_month', m);
                const desc = getFirstUnmatchedTableDescription();
                if (desc) params.set('prefill_name', desc);
                const q = params.toString();
                window.location.href = `/add-property${q ? `?${q}` : ''}`;
            });
        }
        const unmatchedWorkpaperBtn = document.getElementById('unmatched-workpaper-prior-btn');
        if (unmatchedWorkpaperBtn) {
            unmatchedWorkpaperBtn.addEventListener('click', () => navigateToAddPropertyRepair());
        }
    }
    fetchState();
});

function getFirstUnmatchedTableDescription() {
    const rows = document.querySelectorAll('#unmatched-table tbody tr');
    for (const tr of rows) {
        if (tr.dataset.unmatchedCode === 'workpaper_row_missing') continue;
        const cells = tr.querySelectorAll('td');
        if (cells.length < 2) continue;
        return cells[1].textContent.trim();
    }
    return '';
}

function navigateToAddPropertyRepair() {
    const tr = document.querySelector('#unmatched-table tbody tr[data-repair-pid]');
    if (!tr || !tr.dataset.repairPid) return;
    const pid = String(tr.dataset.repairPid).trim();
    const name = String(tr.dataset.repairName || '').trim();
    const sel = document.getElementById('month-select');
    const m = sel && sel.value;
    const params = new URLSearchParams();
    params.set('repair_pid', pid);
    if (name) params.set('prefill_name', name);
    if (m) params.set('rerun_month', m);
    window.location.href = `/add-property?${params.toString()}`;
}

function formatWorkpaperUnmatchedHelp(unmatched) {
    const seen = new Set();
    const lines = [];
    for (const u of unmatched) {
        if (u.unmatched_code !== 'workpaper_row_missing' || !u.workpaper_fix) continue;
        const f = u.workpaper_fix;
        const key = `${f.tab_label}|${f.property_id}|${f.excel_row}`;
        if (seen.has(key)) continue;
        seen.add(key);
        lines.push(
            `• ${f.tab_label}: property ${f.property_id} must appear on the prior workpaper at Excel row ${f.excel_row}. Column A example: ${f.column_a_example}`,
        );
    }
    return lines.join('\n');
}

function isValidMonthParam(m) {
    return typeof m === 'string' && /^(1[0-2]|[1-9])$/.test(m);
}

async function maybeAutoGenerateFromUrl() {
    const params = new URLSearchParams(window.location.search);
    if (params.get('auto_generate') !== '1') return;
    const month = params.get('month');
    const sel = document.getElementById('month-select');
    if (month && sel && isValidMonthParam(month)) {
        sel.value = month;
    }
    const cleanPath = window.location.pathname || '/';
    window.history.replaceState({}, '', cleanPath);
    const genBtn = document.getElementById('generate-btn');
    if (genBtn && !genBtn.disabled) {
        await generate();
    } else {
        alert('Couldn\'t run Generate automatically — finish setup (Quicken, balances, etc.) on Cash Flow, then click Generate.');
    }
}

async function fetchState() {
    const res = await fetch('/state');
    appState = await res.json();
    updateUI();
    if (PAGE === 'add-property') await refreshAddPropertyPage();
    if (PAGE === 'main') await maybeAutoGenerateFromUrl();
}

function shortFilename(name, maxLen = 44) {
    if (!name) return '';
    const s = String(name);
    if (s.length <= maxLen) return s;
    const ext = (s.match(/\.[^./\\]+$/) || [''])[0];
    const base = ext ? s.slice(0, -ext.length) : s;
    const budget = maxLen - 1 - ext.length;
    const head = Math.max(6, Math.ceil(budget * 0.55));
    const tail = Math.max(4, budget - head);
    return `${base.slice(0, head)}…${base.slice(-tail)}${ext}`;
}

function setupAddPropertyFileChange() {
    const pairs = [
        ['apw-change-prior', 'input-apw-prior', 'prior'],
        ['apw-change-mapping', 'input-apw-mapping', 'mapping'],
    ];
    pairs.forEach(([btnId, inputId, uploadType]) => {
        const btn = document.getElementById(btnId);
        const input = document.getElementById(inputId);
        if (!btn || !input) return;
        btn.addEventListener('click', () => input.click());
        input.addEventListener('change', (e) => {
            const f = e.target.files && e.target.files[0];
            if (f) uploadFile(uploadType, f);
            e.target.value = '';
        });
    });
}

function updateAddPropertyStatusBar() {
    const el = document.getElementById('apw-status-line');
    if (!el) return;
    const pf = appState.prior && appState.prior.filename;
    const mf = appState.mapping && appState.mapping.filename;
    if (!pf && !mf) {
        el.textContent = 'No files yet — set workpaper and mapping first.';
        return;
    }
    if (!pf) {
        el.innerHTML = `Workpaper missing · ${escapeHtml(shortFilename(mf))}`;
        return;
    }
    if (!mf) {
        el.innerHTML = `${escapeHtml(shortFilename(pf))} · mapping missing`;
        return;
    }
    el.textContent = `${shortFilename(pf)} · ${shortFilename(mf)}`;
}

function updateAddPropertySessionLines() {
    const priorLine = document.getElementById('apw-prior-line');
    const mapLine = document.getElementById('apw-mapping-line');
    if (!priorLine || !mapLine) return;
    const hasPrior = !!(appState.prior && appState.prior.filename);
    const hasMap = !!(appState.mapping && appState.mapping.filename);
    priorLine.textContent = hasPrior ? appState.prior.filename : '—';
    mapLine.textContent = hasMap ? appState.mapping.filename : '—';
}

function refreshAddPropertyGateAndForm() {
    const gate = document.getElementById('apw-gate');
    const submit = document.getElementById('apw-submit');
    const successEl = document.getElementById('apw-success');
    if (successEl && !successEl.classList.contains('hidden')) return;
    const hasPrior = !!(appState.prior && appState.prior.filename);
    const hasMap = !!(appState.mapping && appState.mapping.filename);
    const ready = hasPrior && hasMap;
    if (gate) gate.classList.toggle('hidden', ready);
    if (submit) submit.disabled = !ready;
}

function applyAddPropertyPrefillFromUrl() {
    const params = new URLSearchParams(window.location.search);
    const prefill = params.get('prefill_name');
    if (!prefill) return;
    const nameEl = document.getElementById('apw-property-name');
    if (nameEl) nameEl.value = prefill;
    params.delete('prefill_name');
    const qs = params.toString();
    const next = window.location.pathname + (qs ? `?${qs}` : '') + window.location.hash;
    window.history.replaceState({}, '', next);
}

async function runAddPropertyRepairPrefill() {
    const params = new URLSearchParams(window.location.search);
    const repairPid = (params.get('repair_pid') || '').trim();
    if (!repairPid) return;

    const prefillName = params.get('prefill_name') || '';
    const resultEl = document.getElementById('apw-result');
    const hint = document.getElementById('apw-repair-hint');
    if (hint) hint.classList.remove('hidden');

    const fd = new FormData();
    fd.append('property_id', repairPid);

    const stripRepairFromUrl = (alsoPrefill) => {
        params.delete('repair_pid');
        if (alsoPrefill) params.delete('prefill_name');
        const qs = params.toString();
        window.history.replaceState(
            {},
            '',
            window.location.pathname + (qs ? `?${qs}` : '') + window.location.hash,
        );
    };

    try {
        const res = await fetch('/prepare-add-property-repair', { method: 'POST', body: fd });
        const data = await res.json();
        if (data.status !== 'ok') {
            stripRepairFromUrl(false);
            if (resultEl) {
                resultEl.classList.remove('hidden');
                resultEl.classList.add('error');
                resultEl.textContent = (data.errors || ['Could not update mapping.']).join(' ');
            }
            return;
        }
        stripRepairFromUrl(true);
        const pidEl = document.getElementById('apw-property-id');
        const nameEl = document.getElementById('apw-property-name');
        if (pidEl) pidEl.value = String(data.property_id || repairPid).trim();
        if (nameEl && prefillName) nameEl.value = prefillName;

        const st = await fetch('/state');
        appState = await st.json();
        updateAddPropertyStatusBar();
        updateAddPropertySessionLines();
        refreshAddPropertyGateAndForm();
    } catch (err) {
        stripRepairFromUrl(false);
        if (resultEl) {
            resultEl.classList.remove('hidden');
            resultEl.classList.add('error');
            resultEl.textContent = err.message || 'Request failed.';
        }
    }
}

async function refreshAddPropertyPage() {
    updateAddPropertyStatusBar();
    updateAddPropertySessionLines();
    await runAddPropertyRepairPrefill();
    refreshAddPropertyGateAndForm();
    applyAddPropertyPrefillFromUrl();
    const vBadge = document.getElementById('version-badge');
    if (vBadge && appState.version) vBadge.textContent = `v${appState.version}`;
    const rh = document.getElementById('apw-rerun-hint');
    if (rh) {
        const rm = new URLSearchParams(window.location.search).get('rerun_month');
        rh.classList.toggle('hidden', !rm);
    }
}

async function submitAddPropertyWizard(ev) {
    ev.preventDefault();
    const pidEl = document.getElementById('apw-property-id');
    const nameEl = document.getElementById('apw-property-name');
    const resultEl = document.getElementById('apw-result');
    const btn = document.getElementById('apw-submit');
    const pid = pidEl.value.trim();
    const name = nameEl.value.trim();
    if (!pid || !name) {
        resultEl.classList.remove('hidden');
        resultEl.classList.add('error');
        resultEl.textContent = 'Enter property ID and display name.';
        return;
    }
    btn.disabled = true;
    resultEl.classList.add('hidden');
    resultEl.classList.remove('error');
    const formData = new FormData();
    formData.append('property_id', pid);
    formData.append('property_name', name);
    try {
        const res = await fetch('/add-property', { method: 'POST', body: formData });
        const data = await res.json();
        if (data.status === 'success') {
            const rerunRaw = new URLSearchParams(window.location.search).get('rerun_month');
            if (rerunRaw != null && String(rerunRaw).trim() !== '') {
                const m = String(rerunRaw).trim();
                if (isValidMonthParam(m)) {
                    window.location.href = `/?auto_generate=1&month=${encodeURIComponent(m)}`;
                    return;
                }
            }
            resultEl.classList.add('hidden');
            document.getElementById('apw-workflow')?.classList.add('hidden');
            const leadEl = document.getElementById('apw-success-lead');
            const detailEl = document.getElementById('apw-success-detail');
            if (leadEl) {
                leadEl.textContent =
                    `Confirmed: Property ${data.property_id} (${data.property_name}) added. `
                    + 'New workpaper and new category mapping files are now in this session.';
            }
            if (detailEl) {
                detailEl.textContent =
                    `Workpaper rows — Inflows: ${data.inflow_row}, Outflows: ${data.outflow_row}.`;
            }
            const wp = encodeURIComponent(data.workpaper_file);
            const mp = encodeURIComponent(data.mapping_file);
            document.getElementById('apw-dl-prior').href = `/download/${wp}`;
            document.getElementById('apw-dl-mapping').href = `/download/${mp}`;
            document.getElementById('apw-fn-prior').textContent = data.workpaper_file;
            document.getElementById('apw-fn-mapping').textContent = data.mapping_file;
            document.getElementById('apw-success').classList.remove('hidden');
            await fetchState();
            const vBadge = document.getElementById('version-badge');
            if (vBadge && appState.version) vBadge.textContent = `v${appState.version}`;
        } else {
            resultEl.classList.remove('hidden');
            resultEl.classList.add('error');
            resultEl.textContent = (data.errors || ['Request failed']).join(' ');
            btn.disabled = false;
        }
    } catch (err) {
        resultEl.classList.remove('hidden');
        resultEl.classList.add('error');
        resultEl.textContent = err.message || 'Request failed';
        btn.disabled = false;
    }
}

function setupFileInputs(types) {
    types.forEach(type => {
        const el = document.getElementById(`input-${type}`);
        if (!el) return;
        el.addEventListener('change', (e) => {
            if (e.target.files[0]) uploadFile(type, e.target.files[0]);
        });
    });
}

function setupDropZone() {
    const zone = document.getElementById('drop-zone');
    const input = document.getElementById('input-quicken');
    zone.addEventListener('click', () => input.click());
    zone.addEventListener('dragover', (e) => { e.preventDefault(); zone.classList.add('dragover'); });
    zone.addEventListener('dragleave', () => zone.classList.remove('dragover'));
    zone.addEventListener('drop', (e) => {
        e.preventDefault();
        zone.classList.remove('dragover');
        if (e.dataTransfer.files[0]) uploadFile('quicken', e.dataTransfer.files[0]);
    });
}

async function useLastOutputAsPrior() {
    const btn = document.getElementById('btn-use-last-output');
    if (btn) btn.disabled = true;
    try {
        const res = await fetch('/api/use-last-output-as-prior', { method: 'POST' });
        const data = await res.json();
        if (data.status === 'ok' && data.state) {
            appState = data.state;
            updateUI();
        } else {
            alert((data.errors || ['Could not use latest output']).join(' '));
        }
    } catch (e) {
        alert(e.message || 'Request failed');
    }
    if (btn) btn.disabled = false;
}

async function uploadFile(type, file) {
    const formData = new FormData();
    formData.append('file', file);
    if (type !== 'quicken') {
        const st = document.getElementById(`status-${type}`);
        if (st) st.textContent = 'Uploading...';
    }
    try {
        const res = await fetch(`/upload/${type}`, { method: 'POST', body: formData });
        const data = await res.json();
        appState = data.state;
        updateUI();
        if (PAGE === 'add-property') {
            document.getElementById('apw-success')?.classList.add('hidden');
            document.getElementById('apw-workflow')?.classList.remove('hidden');
            refreshAddPropertyPage();
        }
    } catch (err) {
        console.error('Upload failed:', err);
    }
}

function updateUI() {
    const vBadge = document.getElementById('version-badge');
    if (vBadge && appState.version) vBadge.textContent = `v${appState.version}`;

    const mapSlotLabel = document.getElementById('mapping-slot-label');
    if (mapSlotLabel) {
        const ver = appState.version ? String(appState.version) : '';
        const verSpan = ver
            ? ` <span class="file-hint file-hint-version">App v${escapeHtml(ver)}</span>`
            : '';
        mapSlotLabel.innerHTML = `Category mapping${verSpan} <span class="file-hint">(.xlsx)</span>`;
    }

    ['prior', 'mapping', 'balances'].forEach(type => {
        const slot = document.getElementById(`slot-${type}`);
        const status = document.getElementById(`status-${type}`);
        if (!slot || !status) return;
        if (appState[type]) {
            slot.classList.add('uploaded');
            status.textContent = appState[type].filename;
        } else {
            slot.classList.remove('uploaded');
            status.textContent = 'Not uploaded';
        }
    });

    const lastOutWrap = document.getElementById('prior-last-output-wrap');
    const lastOutName = document.getElementById('prior-last-output-name');
    if (lastOutWrap && lastOutName) {
        const lo = appState.last_output;
        if (lo && lo.filename) {
            lastOutWrap.classList.remove('hidden');
            lastOutName.textContent = lo.filename;
        } else {
            lastOutWrap.classList.add('hidden');
            lastOutName.textContent = '';
        }
    }

    const manageStatus = document.getElementById('mapping-manage-status');
    if (manageStatus) {
        manageStatus.textContent = appState.mapping
            ? `Current file: ${appState.mapping.filename}.`
            : 'No mapping file uploaded yet.';
    }

    const checkpointHeading = document.getElementById('mapping-checkpoint-heading');
    if (checkpointHeading) {
        checkpointHeading.removeAttribute('title');
        checkpointHeading.classList.remove('manage-cta-checkpoint--muted');
        const snaps = appState.snapshots || [];
        const mapFn = appState.mapping && appState.mapping.filename;
        if (!mapFn || !snaps.length) {
            checkpointHeading.textContent = '';
        } else {
            const total = snaps.length;
            const idx = snaps.findIndex((s) => (s.mapping_filename || '') === mapFn);
            if (idx < 0) {
                checkpointHeading.textContent = 'Does not match a saved checkpoint';
                checkpointHeading.classList.add('manage-cta-checkpoint--muted');
                checkpointHeading.title =
                    'Upload or restore on Manage so this file appears in the checkpoint list.';
            } else {
                checkpointHeading.textContent = snapshotCheckpointShortLabel(idx, total);
            }
        }
    }

    const configBadge = document.getElementById('config-badge');
    if (configBadge) {
        const configReady = appState.prior && appState.mapping && appState.balances;
        if (configReady) {
            configBadge.textContent = 'Ready';
            configBadge.classList.add('ready');
        } else {
            configBadge.textContent = 'Setup Required';
            configBadge.classList.remove('ready');
        }
    }

    const zone = document.getElementById('drop-zone');
    if (zone) {
        const detection = document.getElementById('detection-card');
        if (appState.quicken) {
            zone.classList.add('uploaded');
            zone.querySelector('.drop-text').textContent = appState.quicken.filename;
            zone.querySelector('.drop-subtext').textContent = 'Click to replace';
            if (appState.quicken_summary && !appState.quicken_summary.error) {
                const s = appState.quicken_summary;
                detection.classList.remove('hidden');
                document.getElementById('detected-month').textContent = `${s.month_name || '\u2014'} ${s.year || ''}`;
                document.getElementById('detected-txns').textContent = s.transaction_count || 0;
                document.getElementById('detected-opening').textContent = formatCurrency(s.opening_balance || 0);
                document.getElementById('detected-closing').textContent = formatCurrency(s.closing_balance || 0);
                document.getElementById('detected-inflows').textContent = formatCurrency(s.total_inflows || 0);
                document.getElementById('detected-outflows').textContent = formatCurrency(s.total_outflows || 0);
                document.getElementById('detected-net').textContent = formatCurrency(s.net_total || 0);
                if (s.month) document.getElementById('month-select').value = s.month;
            }
        } else {
            zone.classList.remove('uploaded');
            zone.querySelector('.drop-text').textContent = 'Drop your Quicken export here';
            zone.querySelector('.drop-subtext').textContent = 'or click to browse (.xlsx)';
            detection.classList.add('hidden');
        }
    }

    const checks = {
        'check-prior': !!appState.prior,
        'check-mapping': !!appState.mapping,
        'check-balances': !!appState.balances,
        'check-quicken': !!appState.quicken,
    };
    Object.entries(checks).forEach(([id, ok]) => {
        const el = document.getElementById(id);
        if (!el) return;
        el.classList.toggle('ok', ok);
        el.querySelector('.check-icon').innerHTML = ok ? '\u2713' : '\u2610';
    });

    const allReady = Object.values(checks).every(Boolean);
    const genBtn = document.getElementById('generate-btn');
    const monthWrap = document.getElementById('month-selector');
    const forceWrap = document.getElementById('force-generate-wrap');
    if (genBtn && monthWrap) {
        genBtn.disabled = !allReady;
        monthWrap.classList.toggle('hidden', !allReady);
    }
    if (forceWrap) {
        forceWrap.classList.toggle('hidden', !allReady);
    }

    const hubTbody = document.getElementById('hub-properties-tbody');
    if (hubTbody) {
        if (appState.prior && appState.mapping) {
            loadPropertyHub();
        } else {
            clearPropertyHubPlaceholder();
        }
    }

    renderSnapshotList();
}

function clearPropertyHubPlaceholder() {
    const tbody = document.getElementById('hub-properties-tbody');
    if (!tbody) return;
    tbody.innerHTML = '';
    const tr = document.createElement('tr');
    tr.innerHTML = '<td colspan="7" class="cell-warn">Upload prior workpaper and category mapping to see this overview.</td>';
    tbody.appendChild(tr);
    document.getElementById('hub-validation')?.classList.add('hidden');
    document.getElementById('hub-pid-alert')?.classList.add('hidden');
}

async function loadPropertyHub() {
    const tbody = document.getElementById('hub-properties-tbody');
    const valEl = document.getElementById('hub-validation');
    const pidEl = document.getElementById('hub-pid-alert');
    const catEl = document.getElementById('hub-category-preview');
    const acctEl = document.getElementById('hub-account-preview');
    if (!tbody || !appState.prior || !appState.mapping) {
        clearPropertyHubPlaceholder();
        return;
    }
    try {
        const res = await fetch('/api/property-hub');
        const data = await res.json();
        if (data.status !== 'ok') {
            tbody.innerHTML = '';
            const tr = document.createElement('tr');
            tr.innerHTML = `<td colspan="7">${escapeHtml((data.errors || ['Error']).join(' '))}</td>`;
            tbody.appendChild(tr);
            return;
        }
        tbody.innerHTML = '';
        (data.properties || []).forEach(p => {
            const tr = document.createElement('tr');
            const wIn = p.workpaper_inflow_row ? `${p.workpaper_inflow_row}` : '—';
            const wOut = p.workpaper_outflow_row ? `${p.workpaper_outflow_row}` : '—';
            const mIn = p.mapping_inflow_excel_row != null ? `${p.mapping_inflow_excel_row}` : '—';
            const mOut = p.mapping_outflow_excel_row != null ? `${p.mapping_outflow_excel_row}` : '—';
            const winCls = !p.workpaper_inflow_row && p.seen_in_quicken ? 'cell-bad' : '';
            const woutCls = !p.workpaper_outflow_row && p.seen_in_quicken ? 'cell-bad' : '';
            const minCls = (p.flags || []).includes('inflow_row_mismatch') ? 'cell-warn' : '';
            const moutCls = (p.flags || []).includes('outflow_row_mismatch') ? 'cell-warn' : '';
            const q = p.seen_in_quicken ? '<span class="cell-ok">Yes</span>' : '—';
            const flags = (p.flags || []).map(f => `<span class="flag-pill">${escapeHtml(flagLabel(f))}</span>`).join(' ') || '—';
            tr.innerHTML = `
                <td><strong>${escapeHtml(p.property_id)}</strong></td>
                <td class="${winCls}">${escapeHtml(wIn)}</td>
                <td class="${minCls}">${escapeHtml(mIn)}</td>
                <td class="${woutCls}">${escapeHtml(wOut)}</td>
                <td class="${moutCls}">${escapeHtml(mOut)}</td>
                <td>${q}</td>
                <td>${flags}</td>`;
            tbody.appendChild(tr);
        });

        const mv = data.mapping_validation || {};
        valEl.classList.remove('hidden', 'ok', 'warn');
        if (mv.valid) {
            valEl.classList.add('ok');
            valEl.textContent = `Mapping validation: OK (${mv.warning_count || 0} warning(s)).`;
        } else {
            valEl.classList.add('warn');
            const errs = (mv.errors || []).map(e => e.message || e).join('; ');
            valEl.textContent = `Mapping validation issues: ${errs || 'see mapping file'}`;
        }

        const pg = data.pid_pregate;
        pidEl.classList.add('hidden');
        pidEl.className = 'hub-pid-alert';
        if (pg && (pg.blocking_errors || []).length > 0) {
            pidEl.classList.add('hub-pid-block');
            pidEl.classList.remove('hidden');
            pidEl.innerHTML = '<strong>Generate is blocked:</strong> ' + escapeHtml(pg.blocking_errors.join(' '));
        } else if (pg && (pg.warnings || []).length > 0) {
            pidEl.classList.add('hub-pid-note');
            pidEl.classList.remove('hidden');
            pidEl.innerHTML = '<strong>Note:</strong> ' + escapeHtml(pg.warnings.join(' '));
        }

        const cr = data.category_rules_preview || [];
        catEl.textContent = cr.map(r =>
            `${r.category} → ${r.destination || ''} / ${r.row_label || ''}`
        ).join('\n') || '—';

        const am = data.account_mapping_preview || [];
        acctEl.textContent = am.map(a =>
            `${a.account}: row ${a.excel_row} (${a.display_name || ''})`
        ).join('\n') || '—';
    } catch (e) {
        tbody.innerHTML = '';
        const tr = document.createElement('tr');
        tr.innerHTML = `<td colspan="7">${escapeHtml(e.message)}</td>`;
        tbody.appendChild(tr);
    }
}

function flagLabel(f) {
    const map = {
        quicken_but_missing_workpaper_inflow: 'Quicken: no Inflow row',
        quicken_but_missing_workpaper_outflow: 'Quicken: no Outflow row',
        quicken_but_missing_mapping_inflow: 'Quicken: no map Inflow',
        quicken_but_missing_mapping_outflow: 'Quicken: no map Outflow',
        inflow_row_mismatch: 'Inflow row ≠ map',
        outflow_row_mismatch: 'Outflow row ≠ map',
    };
    return map[f] || f;
}

function formatSnapshotDate(iso) {
    if (!iso) return '\u2014';
    try {
        const d = new Date(iso);
        if (Number.isNaN(d.getTime())) return String(iso);
        return d.toLocaleString(undefined, { dateStyle: 'medium', timeStyle: 'short' });
    } catch {
        return String(iso);
    }
}

/** #1 = newest; two oldest checkpoints are Pinned, others Working (same rule as Manage list). */
function snapshotCheckpointShortLabel(index, total) {
    const k = index + 1;
    const isPinned = total >= 2 && index >= total - 2;
    const tier = isPinned ? 'Pinned' : 'Working';
    return `Checkpoint #${k} · ${tier}`;
}

/** #1 = newest; two oldest rows are Pinned, others Working. App release from checkpoint or fallback. */
function snapshotCheckpointTitle(snapshot, index, total, fallbackVersion) {
    const av = (snapshot.app_version && String(snapshot.app_version).trim())
        || (fallbackVersion && String(fallbackVersion).trim())
        || '2.2';
    const k = index + 1;
    const isPinned = total >= 2 && index >= total - 2;
    const tier = isPinned ? 'Pinned' : 'Working';
    const title = `Checkpoint #${k} · App v${av} · ${tier}`;
    return { title, isWorking: !isPinned };
}

function renderSnapshotList() {
    const ul = document.getElementById('snapshot-list');
    const empty = document.getElementById('snapshot-empty');
    if (!ul || !empty) return;
    ul.innerHTML = '';
    const snaps = appState.snapshots || [];
    if (!snaps.length) {
        empty.classList.remove('hidden');
        return;
    }
    empty.classList.add('hidden');
    const total = snaps.length;
    const fbVer = appState.version || '';
    snaps.forEach((s, index) => {
        const li = document.createElement('li');
        li.className = 'snapshot-list-item';
        const verInfo = snapshotCheckpointTitle(s, index, total, fbVer);
        const verCls = `snapshot-checkpoint-title${verInfo.isWorking ? ' snapshot-tier--working' : ' snapshot-tier--pinned'}`;
        const when = formatSnapshotDate(s.created_at);
        const mapFn = escapeHtml(s.mapping_filename || 'mapping.xlsx');
        const priorFn = escapeHtml(s.prior_filename || 'prior.xlsx');
        li.innerHTML = `
            <div class="snapshot-item-body">
                <div class="${verCls}">${escapeHtml(verInfo.title)}</div>
                <div class="snapshot-date">${escapeHtml(when)}</div>
                <div class="snapshot-files">
                    <div class="snapshot-file-line"><span class="snapshot-file-label">Mapping</span> <code class="snapshot-file-code">${mapFn}</code></div>
                    <div class="snapshot-file-line"><span class="snapshot-file-label">Workpaper</span> <code class="snapshot-file-code">${priorFn}</code></div>
                </div>
            </div>`;
        const actions = document.createElement('div');
        actions.className = 'snapshot-actions';
        const btnMap = document.createElement('button');
        btnMap.type = 'button';
        btnMap.className = 'btn btn-sm btn-primary snapshot-action-btn';
        btnMap.textContent = 'Restore mapping';
        btnMap.onclick = () => restoreSnapshot(s.id);
        const dlWp = document.createElement('a');
        dlWp.className = 'btn btn-sm btn-snapshot-secondary snapshot-action-btn';
        dlWp.textContent = 'Download workpaper';
        dlWp.href = `/api/snapshots/${encodeURIComponent(s.id)}/download-workpaper`;
        dlWp.setAttribute('download', '');
        actions.appendChild(btnMap);
        actions.appendChild(dlWp);
        li.appendChild(actions);
        ul.appendChild(li);
    });
}

async function restoreSnapshot(snapshotId) {
    if (!confirm('Replace the active category mapping in this session with this checkpoint’s mapping file? Your current workpaper will not change.')) return;
    const fd = new FormData();
    fd.append('snapshot_id', snapshotId);
    fd.append('scope', 'mapping');
    try {
        const res = await fetch('/api/snapshots/restore', { method: 'POST', body: fd });
        const data = await res.json();
        if (data.status === 'ok' && data.state) {
            appState = data.state;
            updateUI();
        } else {
            alert((data.errors || ['Restore failed']).join(' '));
        }
    } catch (e) {
        alert(e.message || 'Restore failed');
    }
}

function escapeHtml(s) {
    const d = document.createElement('div');
    d.textContent = s;
    return d.innerHTML;
}

function formatResultDate(d) {
    if (d == null || d === '') return '';
    const s = String(d).trim();
    const day = s.split(/\s+/)[0];
    return day || s;
}

function formatResultCategory(cat) {
    const s = (cat != null && String(cat).trim()) || '';
    if (!s || s.toLowerCase() === 'nan') return '—';
    return s;
}

const _STAT_TONE_CLASSES = ['stat-card--ok', 'stat-card--warn', 'stat-card--danger'];

function resetTransactionStatCardTones() {
    ['stat-card-routed-success', 'stat-card-routed-warnings', 'stat-card-unmatched'].forEach(id => {
        const el = document.getElementById(id);
        if (el) _STAT_TONE_CLASSES.forEach(t => el.classList.remove(t));
    });
}

function applyTransactionStatCardTones(totalWarnings, unmatchedCount) {
    resetTransactionStatCardTones();
    const c0 = document.getElementById('stat-card-routed-success');
    const c1 = document.getElementById('stat-card-routed-warnings');
    const c2 = document.getElementById('stat-card-unmatched');
    if (!c0 || !c1 || !c2) return;
    const tw = totalWarnings || 0;
    const u = unmatchedCount || 0;
    if (tw === 0 && u === 0) {
        c0.classList.add('stat-card--ok');
        c1.classList.add('stat-card--ok');
        c2.classList.add('stat-card--ok');
    } else {
        if (tw > 0) c1.classList.add('stat-card--warn');
        if (u > 0) c2.classList.add('stat-card--danger');
    }
}

async function generate() {
    const btn = document.getElementById('generate-btn');
    const resultsSection = document.getElementById('results-section');
    btn.disabled = true;
    btn.textContent = 'Generating...';
    resultsSection.classList.remove('hidden');

    document.getElementById('validation-banner').classList.add('hidden');
    document.getElementById('stats-grid').classList.add('hidden');
    document.getElementById('unmatched-area').classList.add('hidden');
    document.getElementById('routed-warnings-area').classList.add('hidden');
    const skippedDetails = document.getElementById('skipped-details');
    if (skippedDetails) {
        skippedDetails.classList.add('hidden');
        skippedDetails.open = false;
    }
    document.getElementById('download-area').classList.add('hidden');

    const steps = ['prog-parse', 'prog-route', 'prog-write', 'prog-validate'];
    steps.forEach(s => { document.getElementById(s).className = 'progress-step'; });

    for (let i = 0; i < steps.length; i++) {
        document.getElementById(steps[i]).classList.add('active');
        await sleep(300);
        if (i > 0) document.getElementById(steps[i-1]).classList.remove('active');
        if (i > 0) document.getElementById(steps[i-1]).classList.add('done');
    }

    const month = document.getElementById('month-select').value;
    const formData = new FormData();
    formData.append('month', month);
    const forceEl = document.getElementById('force-generate');
    if (forceEl && forceEl.checked) {
        formData.append('force_generate', '1');
    }

    try {
        const res = await fetch('/generate', { method: 'POST', body: formData });
        const data = await res.json();
        steps.forEach(s => { document.getElementById(s).className = 'progress-step done'; });

        if (data.status === 'success') {
            if (forceEl) forceEl.checked = false;
            showResults(data);
            await fetchState();
        } else {
            showError(data.errors || ['Unknown error'], data);
        }
    } catch (err) {
        showError([err.message]);
    }
    btn.disabled = false;
    btn.textContent = 'Generate Report';
}

function showResults(data) {
    const banner = document.getElementById('validation-banner');
    const unmatchedCallout = document.getElementById('unmatched-callout');
    banner.classList.remove('hidden', 'pass', 'fail', 'warning');
    const stats = data.stats || {};
    const unmatchedList = data.unmatched || [];
    const unmatchedCount = stats.total_unmatched || unmatchedList.length;
    const hasWorkpaperUnmatched = unmatchedList.some(u => u.unmatched_code === 'workpaper_row_missing');
    const hasOtherUnmatched = unmatchedList.some(u => u.unmatched_code !== 'workpaper_row_missing');
    const routedWarnings = data.routed_warnings || [];
    const valOverall = data.validation?.overall || 'warning';

    let tier = 'pass';
    let bannerHtml = '';
    if (unmatchedCount > 0) {
        tier = 'fail';
        const n = unmatchedCount;
        bannerHtml =
            n === 1 ? '1 transaction could not be matched.' : `${n} transactions could not be matched.`;
    } else if (valOverall === 'fail') {
        tier = 'fail';
        bannerHtml = '\u2717 Validation issues detected. Review details below.';
    } else if (routedWarnings.length > 0 || valOverall === 'warning') {
        tier = 'warning';
        const parts = [];
        if (routedWarnings.length > 0) {
            parts.push(
                `${routedWarnings.length} routed transaction(s) have data-quality warnings (see table below).`,
            );
        }
        if (valOverall === 'warning') {
            parts.push('Partial Excel validation: some checks need manual review.');
        }
        bannerHtml = '\u26A0 ' + parts.join(' ');
    } else {
        tier = 'pass';
        bannerHtml = '\u2713 All validation checks passed. Report is ready for review.';
    }
    if (unmatchedCount > 0) {
        banner.classList.add('hidden');
        let callout = bannerHtml;
        if (hasWorkpaperUnmatched) {
            const wpHelp = formatWorkpaperUnmatchedHelp(unmatchedList);
            if (wpHelp) callout += `\n\n${wpHelp}`;
        }
        unmatchedCallout.textContent = callout;
    } else {
        banner.classList.add(tier);
        banner.innerHTML = bannerHtml;
        unmatchedCallout.textContent = '';
    }

    const statsGrid = document.getElementById('stats-grid');
    statsGrid.classList.remove('hidden');
    const tw = stats.total_warnings || 0;
    const tr = stats.total_routed || 0;
    const routedSuccess = Math.max(0, tr - tw);
    document.getElementById('stat-routed-success').textContent = routedSuccess;
    document.getElementById('stat-routed-warnings').textContent = tw;
    document.getElementById('stat-unmatched').textContent = unmatchedCount;
    applyTransactionStatCardTones(tw, unmatchedCount);

    const skippedDetails = document.getElementById('skipped-details');
    const skippedSummaryText = document.getElementById('skipped-summary-text');
    if (data.skipped && data.skipped.length > 0) {
        skippedDetails.classList.remove('hidden');
        skippedDetails.open = false;
        const n = data.skipped.length;
        skippedSummaryText.textContent = `Skipped & internal transfers (${n})`;
        const tbody = document.querySelector('#skipped-table tbody');
        tbody.innerHTML = '';
        data.skipped.forEach(s => {
            const tr = document.createElement('tr');
            tr.innerHTML = `<td>${s.date || ''}</td><td>${s.description || '—'}</td><td>${s.category || '—'}</td><td>${formatCurrency(s.amount || 0)}</td><td>${s.reason || '—'}</td>`;
            tbody.appendChild(tr);
        });
    } else {
        skippedDetails.classList.add('hidden');
        skippedDetails.open = false;
        skippedSummaryText.textContent = 'Skipped & internal transfers';
    }

    if (data.unmatched && data.unmatched.length > 0) {
        document.getElementById('unmatched-area').classList.remove('hidden');
        const tbody = document.querySelector('#unmatched-table tbody');
        tbody.innerHTML = '';
        data.unmatched.forEach(u => {
            const tr = document.createElement('tr');
            const desc = u.description || '';
            const isWorkpaperMiss = u.unmatched_code === 'workpaper_row_missing';
            const reason = isWorkpaperMiss ? '' : (u.reason || 'No routing rule matched');
            const catDisp = formatResultCategory(u.category);
            if (u.unmatched_code) tr.dataset.unmatchedCode = u.unmatched_code;
            if (isWorkpaperMiss && u.workpaper_fix) {
                const wf = u.workpaper_fix;
                if (wf.property_id) tr.dataset.repairPid = String(wf.property_id);
                if (wf.property_name) tr.dataset.repairName = String(wf.property_name);
            }
            tr.innerHTML = `<td>${escapeHtml(formatResultDate(u.date))}</td><td>${escapeHtml(desc)}</td><td>${escapeHtml(catDisp)}</td><td>${formatCurrency(u.amount || 0)}</td><td>${escapeHtml(reason)}</td>`;
            tbody.appendChild(tr);
        });
        const wpBtn = document.getElementById('unmatched-workpaper-prior-btn');
        const catBtn = document.getElementById('unmatched-rerun-btn');
        if (wpBtn) {
            wpBtn.classList.toggle('hidden', !hasWorkpaperUnmatched);
        }
        if (catBtn) {
            catBtn.classList.toggle('hidden', !hasOtherUnmatched);
        }
    } else {
        document.getElementById('unmatched-area').classList.add('hidden');
        const wpBtn = document.getElementById('unmatched-workpaper-prior-btn');
        const catBtn = document.getElementById('unmatched-rerun-btn');
        if (wpBtn) wpBtn.classList.add('hidden');
        if (catBtn) catBtn.classList.add('hidden');
    }

    if (data.routed_warnings && data.routed_warnings.length > 0) {
        document.getElementById('routed-warnings-area').classList.remove('hidden');
        const wbody = document.querySelector('#routed-warnings-table tbody');
        wbody.innerHTML = '';
        data.routed_warnings.forEach(w => {
            const tr = document.createElement('tr');
            tr.innerHTML = `<td>${w.date || ''}</td><td>${w.description || ''}</td><td>${formatCurrency(w.amount || 0)}</td><td>${w.reason || ''}</td>`;
            wbody.appendChild(tr);
        });
    } else {
        document.getElementById('routed-warnings-area').classList.add('hidden');
    }

    if (data.output_file) {
        document.getElementById('download-area').classList.remove('hidden');
        const btn = document.getElementById('download-btn');
        btn.href = `/download/${encodeURIComponent(data.output_file)}`;
        btn.textContent = `\u2913 Download ${data.month} ${data.year} Report`;
    }
    document.getElementById('results-section').scrollIntoView({ behavior: 'smooth' });
}

function showError(errors, detail) {
    const banner = document.getElementById('validation-banner');
    banner.classList.remove('hidden', 'pass', 'warning');
    banner.classList.add('fail');
    banner.innerHTML = '\u2717 ' + errors.join('<br>');
    if (detail && detail.pid_pregate && (detail.pid_pregate.blocking_errors || []).length) {
        const hint = document.createElement('div');
        hint.className = 'pid-pregate-hint';
        hint.innerHTML = 'Those property IDs appear in Quicken but are not fully set up in the category mapping. '
            + 'Open <a href="/add-property"><strong>Add new property</strong></a> or fix the mapping file in Excel, then try again.';
        banner.appendChild(hint);
    }
    if (detail && detail.can_force_generate) {
        const hint = document.createElement('div');
        hint.className = 'force-generate-hint';
        hint.innerHTML = 'To run generation anyway, turn on <strong>Generate despite pre-flight errors</strong> under the month selector, then click Generate again.';
        banner.appendChild(hint);
    }
}

function formatCurrency(val) {
    if (val === '\u2014') return '\u2014';
    const num = typeof val === 'number' ? val : parseFloat(val) || 0;
    const abs = Math.abs(num);
    const formatted = '$' + abs.toLocaleString('en-US', { minimumFractionDigits: 0, maximumFractionDigits: 0 });
    return num < 0 ? `(${formatted})` : formatted;
}

function sleep(ms) { return new Promise(r => setTimeout(r, ms)); }
