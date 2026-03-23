// State
let appState = {};

document.addEventListener('DOMContentLoaded', () => {
    fetchState();
    setupFileInputs();
    setupDropZone();
});

async function fetchState() {
    const res = await fetch('/state');
    appState = await res.json();
    updateUI();
}

function setupFileInputs() {
    ['prior', 'mapping', 'balances'].forEach(type => {
        document.getElementById(`input-${type}`).addEventListener('change', (e) => {
            if (e.target.files[0]) uploadFile(type, e.target.files[0]);
        });
    });
    document.getElementById('input-quicken').addEventListener('change', (e) => {
        if (e.target.files[0]) uploadFile('quicken', e.target.files[0]);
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

async function uploadFile(type, file) {
    const formData = new FormData();
    formData.append('file', file);
    if (type !== 'quicken') {
        document.getElementById(`status-${type}`).textContent = 'Uploading...';
    }
    try {
        const res = await fetch(`/upload/${type}`, { method: 'POST', body: formData });
        const data = await res.json();
        appState = data.state;
        updateUI();
    } catch (err) {
        console.error('Upload failed:', err);
    }
}

function updateUI() {
    const vBadge = document.getElementById('version-badge');
    if (appState.version) vBadge.textContent = `v${appState.version}`;

    ['prior', 'mapping', 'balances'].forEach(type => {
        const slot = document.getElementById(`slot-${type}`);
        const status = document.getElementById(`status-${type}`);
        if (appState[type]) {
            slot.classList.add('uploaded');
            status.textContent = appState[type].filename;
        } else {
            slot.classList.remove('uploaded');
            status.textContent = 'Not uploaded';
        }
    });

    const configReady = appState.prior && appState.mapping && appState.balances;
    const badge = document.getElementById('config-badge');
    if (configReady) {
        badge.textContent = 'Ready';
        badge.classList.add('ready');
    } else {
        badge.textContent = 'Setup Required';
        badge.classList.remove('ready');
    }

    const zone = document.getElementById('drop-zone');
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

    const checks = {
        'check-prior': !!appState.prior,
        'check-mapping': !!appState.mapping,
        'check-balances': !!appState.balances,
        'check-quicken': !!appState.quicken,
    };
    Object.entries(checks).forEach(([id, ok]) => {
        const el = document.getElementById(id);
        el.classList.toggle('ok', ok);
        el.querySelector('.check-icon').innerHTML = ok ? '\u2713' : '\u2610';
    });

    const allReady = Object.values(checks).every(Boolean);
    document.getElementById('generate-btn').disabled = !allReady;
    document.getElementById('month-selector').classList.toggle('hidden', !allReady);
}

async function generate() {
    const btn = document.getElementById('generate-btn');
    const resultsSection = document.getElementById('results-section');
    btn.disabled = true;
    btn.textContent = 'Generating...';
    resultsSection.classList.remove('hidden');

    document.getElementById('validation-banner').classList.add('hidden');
    document.getElementById('reconciliation-card').classList.add('hidden');
    document.getElementById('stats-grid').classList.add('hidden');
    document.getElementById('unmatched-area').classList.add('hidden');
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

    try {
        const res = await fetch('/generate', { method: 'POST', body: formData });
        const data = await res.json();
        steps.forEach(s => { document.getElementById(s).className = 'progress-step done'; });

        if (data.status === 'success') {
            showResults(data);
        } else {
            showError(data.errors || ['Unknown error']);
        }
    } catch (err) {
        showError([err.message]);
    }
    btn.disabled = false;
    btn.textContent = 'Generate Report';
}

function showResults(data) {
    const banner = document.getElementById('validation-banner');
    banner.classList.remove('hidden', 'pass', 'fail', 'warning');
    const overall = data.validation?.overall || 'warning';
    banner.classList.add(overall);
    const messages = {
        'pass': '\u2713 All validation checks passed. Report is ready for review.',
        'fail': '\u2717 Validation issues detected. Review details below.',
        'warning': '\u26A0 Partial validation. Some checks require manual review.',
    };
    banner.innerHTML = messages[overall] || messages.warning;

    showReconciliation(data);

    const statsGrid = document.getElementById('stats-grid');
    statsGrid.classList.remove('hidden');
    document.getElementById('stat-routed').textContent = data.stats?.total_routed || 0;
    document.getElementById('stat-unmatched').textContent = data.stats?.total_unmatched || 0;
    document.getElementById('stat-inflows').textContent = formatCurrency(data.stats?.inflow_total || 0);
    document.getElementById('stat-outflows').textContent = formatCurrency(data.stats?.outflow_total || 0);

    if (data.skipped && data.skipped.length > 0) {
        document.getElementById('skipped-area').classList.remove('hidden');
        const tbody = document.querySelector('#skipped-table tbody');
        tbody.innerHTML = '';
        data.skipped.forEach(s => {
            const tr = document.createElement('tr');
            tr.innerHTML = `<td>${s.date || ''}</td><td>${s.description || '—'}</td><td>${s.category || '—'}</td><td>${formatCurrency(s.amount || 0)}</td><td>${s.reason || '—'}</td>`;
            tbody.appendChild(tr);
        });
    } else {
        document.getElementById('skipped-area').classList.add('hidden');
    }

    if (data.unmatched && data.unmatched.length > 0) {
        document.getElementById('unmatched-area').classList.remove('hidden');
        const tbody = document.querySelector('#unmatched-table tbody');
        tbody.innerHTML = '';
        data.unmatched.forEach(u => {
            const tr = document.createElement('tr');
            tr.innerHTML = `<td>${u.date || ''}</td><td>${u.description || ''}</td><td>${u.category || ''}</td><td>${formatCurrency(u.amount || 0)}</td>`;
            tbody.appendChild(tr);
        });
    } else {
        document.getElementById('unmatched-area').classList.add('hidden');
    }

    if (data.output_file) {
        document.getElementById('download-area').classList.remove('hidden');
        const btn = document.getElementById('download-btn');
        btn.href = `/download/${encodeURIComponent(data.output_file)}`;
        btn.textContent = `\u2913 Download ${data.month} ${data.year} Report`;
    }
    document.getElementById('results-section').scrollIntoView({ behavior: 'smooth' });
}

function buildCountMismatchMsg(quickenCount, processedCount, data) {
    const skipped = data.skipped || [];
    if (skipped.length === 0) {
        return `Quicken has ${quickenCount} transactions but router processed ${processedCount}.`;
    }
    const reason = skipped[0].reason || 'skipped';
    const list = skipped.map(s =>
        `${s.date}: ${s.description || '—'} (${s.category || '—'}) ${formatCurrency(s.amount || 0)}`
    ).join('<br>');
    return [
        `Quicken has ${quickenCount} transactions; router processed ${processedCount}.`,
        `${skipped.length} transaction(s) skipped: ${reason}`,
        list
    ].join('<br>');
}

function showReconciliation(data) {
    const card = document.getElementById('reconciliation-card');
    const tbody = document.getElementById('recon-tbody');
    const errorsDiv = document.getElementById('recon-errors');
    card.classList.remove('hidden');
    tbody.innerHTML = '';
    errorsDiv.innerHTML = '';
    errorsDiv.classList.add('hidden');

    const qs = data.quicken_summary || {};
    const stats = data.stats || {};
    const errors = [];
    const rows = [
        {
            label: 'Transaction Count',
            before: qs.transaction_count || 0,
            after: (stats.total_routed || 0) + (stats.total_unmatched || 0),
            formatFn: v => v,
            checkFn: (b, a) => b === a,
            errorMsg: (b, a) => buildCountMismatchMsg(b, a, data),
        },
        {
            label: 'Routed / Unmatched',
            before: '\u2014',
            after: `${stats.total_routed || 0} / ${stats.total_unmatched || 0}`,
            formatFn: v => v,
            checkFn: () => (stats.total_unmatched || 0) === 0,
            errorMsg: () => `${stats.total_unmatched} transaction(s) could not be matched.`
        },
        { label: 'RE Inflows (Routed)', before: '\u2014', after: stats.inflow_total || 0, formatFn: formatCurrency, checkFn: () => true },
        { label: 'RE Outflows (Routed)', before: '\u2014', after: stats.outflow_total || 0, formatFn: formatCurrency, checkFn: () => true },
        { label: 'Quicken Net Total', before: qs.net_total || 0, after: '\u2014', formatFn: formatCurrency, checkFn: () => true },
    ];

    rows.forEach(row => {
        const tr = document.createElement('tr');
        const beforeStr = row.formatFn(row.before);
        const afterStr = row.formatFn(row.after);
        let ok = row.checkFn(row.before, row.after);
        // Don't treat count mismatch as error when fully explained by skipped transactions
        if (row.label === 'Transaction Count' && !ok) {
            const skipped = data.skipped || [];
            const expectedAfter = (stats.total_routed || 0) + (stats.total_unmatched || 0) + skipped.length;
            if (expectedAfter === (qs.transaction_count || 0)) ok = true;
        }
        const isDash = row.before === '\u2014' || row.after === '\u2014';
        const statusIcon = isDash ? '\u2014' : (ok ? '\u2713' : '\u2717');
        const statusClass = isDash ? '' : (ok ? 'recon-ok' : 'recon-err');
        tr.innerHTML = `<td>${row.label}</td><td>${beforeStr}</td><td>${afterStr}</td><td class="${statusClass}">${statusIcon}</td>`;
        tbody.appendChild(tr);
        if (!ok && row.errorMsg) errors.push(row.errorMsg(row.before, row.after));
    });

    if (errors.length > 0) {
        errorsDiv.classList.remove('hidden');
        errorsDiv.innerHTML = errors.map(e => `<div class="recon-error-item">\u26A0 ${e}</div>`).join('');
    }
}

function showError(errors) {
    const banner = document.getElementById('validation-banner');
    banner.classList.remove('hidden', 'pass', 'warning');
    banner.classList.add('fail');
    banner.innerHTML = '\u2717 ' + errors.join('<br>');
}

function formatCurrency(val) {
    if (val === '\u2014') return '\u2014';
    const num = typeof val === 'number' ? val : parseFloat(val) || 0;
    const abs = Math.abs(num);
    const formatted = '$' + abs.toLocaleString('en-US', { minimumFractionDigits: 0, maximumFractionDigits: 0 });
    return num < 0 ? `(${formatted})` : formatted;
}

function sleep(ms) { return new Promise(r => setTimeout(r, ms)); }
