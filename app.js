// AI Requirements Change Analysis V6 — No-Login Frontend
// Backend API: http://localhost:8000/api

const BACKEND = 'http://localhost:8000/api';

// ─── Global state ───────────────────────────────────────
let globalResults = null;
let allHistoryData = [];

// ─── Scroll to section helper ────────────────────────────
function scrollToSection(sectionId) {
    const el = document.getElementById(sectionId);
    if (el) {
        el.scrollIntoView({ behavior: 'smooth', block: 'start' });
        // Update sidebar highlight
        updateSidebarActive(sectionId.replace('-section', ''));
    }
}

// ─── Update sidebar active state ─────────────────────────
function updateSidebarActive(target) {
    document.querySelectorAll('.nav-item').forEach(item => {
        item.classList.remove('active');
        if (item.getAttribute('data-target') === target) {
            item.classList.add('active');
        }
    });
    // Update breadcrumb
    const labels = {
        dashboard: '🏘 Dashboard',
        upload: '📤 Upload & Analyze',
        results: '📊 Analysis Results',
        history: '🕒 Analysis History',
        reports: '📄 Download Reports'
    };
    const bread = document.getElementById('currentBread');
    if (bread && labels[target]) bread.textContent = labels[target];
}

// ─── File name display ────────────────────────────────────
function updateFileName(inputId, displayId) {
    const input = document.getElementById(inputId);
    const display = document.getElementById(displayId);
    if (input && input.files[0]) {
        display.textContent = '📎 ' + input.files[0].name;
    }
}

// ─── Tab switching (results view) ────────────────────────
function switchTab(el) {
    document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
    el.classList.add('active');
    const type = el.getAttribute('data-tab');
    if (globalResults) renderChanges(type);
}

// ─── Backend health check ────────────────────────────────
async function checkBackendStatus() {
    const dot = document.getElementById('statusDot');
    const txt = document.getElementById('statusText');
    try {
        const res = await fetch('http://localhost:8000/', { signal: AbortSignal.timeout(3000) });
        if (res.ok) {
            dot.className = 'status-dot online';
            txt.textContent = 'API Connected';
        } else throw new Error();
    } catch {
        dot.className = 'status-dot offline';
        txt.textContent = 'API Offline';
    }
}

// ─── Upload & Analysis ───────────────────────────────────
async function handleUpload(e) {
    e.preventDefault();

    const oldFile = document.getElementById('oldDoc').files[0];
    const newFile = document.getElementById('newDoc').files[0];
    const projectName = document.getElementById('projectName').value.trim();

    if (!oldFile || !newFile) {
        alert('⚠️ Please select both the Previous and Current SRS documents.');
        return;
    }
    if (!projectName) {
        alert('⚠️ Please enter a Project Name.');
        return;
    }

    const analyzeBtn = document.getElementById('analyzeBtn');
    const loader = document.getElementById('loadingIndicator');
    analyzeBtn.disabled = true;
    analyzeBtn.textContent = '⏳ Analyzing...';
    loader.classList.remove('hidden');

    // Auto-scroll to upload so user sees loading indicator
    scrollToSection('upload-section');

    const formData = new FormData();
    formData.append('project_name', projectName);
    formData.append('old_file', oldFile);
    formData.append('new_file', newFile);
    formData.append('complexity_score', document.getElementById('complexity').value);
    formData.append('module', document.getElementById('moduleName').value || 'Core Logic');
    formData.append('team_size', document.getElementById('teamSize').value);
    formData.append('sprint_velocity', document.getElementById('sprintVelocity').value);

    try {
        const response = await fetch(`${BACKEND}/analysis/analyze_files`, {
            method: 'POST',
            body: formData
        });

        if (!response.ok) {
            const errData = await response.json().catch(() => ({}));
            throw new Error(errData.detail || `Server error ${response.status}`);
        }

        const data = await response.json();
        globalResults = data;

        populateResults(data);

        // Scroll to results
        setTimeout(() => scrollToSection('results-section'), 300);

        // Refresh history & reports in background
        fetchHistory();
        fetchReports();
        loadDashboardStats();

    } catch (error) {
        alert('❌ Analysis failed:\n' + error.message);
        console.error(error);
    } finally {
        analyzeBtn.disabled = false;
        analyzeBtn.textContent = '🔍 Analyze Changes';
        loader.classList.add('hidden');
    }
}

// ─── Populate Results Section ────────────────────────────
function populateResults(data) {
    const placeholder = document.getElementById('noResultsPlaceholder');
    const content = document.getElementById('resultsContent');

    placeholder.classList.add('hidden');
    content.classList.remove('hidden');

    // AI Insight
    document.getElementById('aiInsightText').textContent = data.ai_insights || 'No insights available.';

    // Metrics
    const m = data.metrics;
    const riskEl = document.getElementById('riskValue');
    riskEl.textContent = m.risk_level;
    riskEl.style.color = m.risk_level === 'High' ? 'var(--danger)' :
                         m.risk_level === 'Medium' ? 'var(--warning)' : 'var(--success)';

    document.getElementById('volatilityValue').textContent = (m.volatility || 0).toFixed(1) + '%';
    document.getElementById('delayValue').textContent = (m.time_delay_days || 0).toFixed(1) + ' days';
    document.getElementById('costValue').textContent = '+' + (m.cost_increase_pct || 0).toFixed(2) + '%';

    // Counts
    document.getElementById('addedCount').textContent = data.added_requirements.length;
    document.getElementById('deletedCount').textContent = data.deleted_requirements.length;
    document.getElementById('modifiedCount').textContent = data.modified_requirements.length;

    // Reset tabs
    document.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
    const firstTab = document.querySelector('.tab[data-tab="added"]');
    if (firstTab) firstTab.classList.add('active');

    renderChanges('added');
}

// ─── Render change items ──────────────────────────────────
function renderChanges(type) {
    const box = document.getElementById('changesBox');
    if (!box || !globalResults) return;
    box.innerHTML = '';

    if (type === 'added') {
        const items = globalResults.added_requirements;
        if (!items.length) {
            box.innerHTML = '<p class="text-muted py-4 text-center">No added requirements detected.</p>';
            return;
        }
        items.forEach(req => {
            box.innerHTML += `<div class="req-item added">✅ ${escHtml(req)}</div>`;
        });

    } else if (type === 'deleted') {
        const items = globalResults.deleted_requirements;
        if (!items.length) {
            box.innerHTML = '<p class="text-muted py-4 text-center">No deleted requirements detected.</p>';
            return;
        }
        items.forEach(req => {
            box.innerHTML += `<div class="req-item deleted">🗑 ${escHtml(req)}</div>`;
        });

    } else if (type === 'modified') {
        const items = globalResults.modified_requirements;
        if (!items.length) {
            box.innerHTML = '<p class="text-muted py-4 text-center">No modified requirements detected.</p>';
            return;
        }
        items.forEach(mod => {
            box.innerHTML += `
                <div class="req-item modified">
                    <div class="mod-old">− ${escHtml(mod.old || '')}</div>
                    <div class="mod-new">+ ${escHtml(mod.new || '')}</div>
                    <div class="similarity-badge">${((mod.similarity || 0) * 100).toFixed(1)}% similar</div>
                </div>`;
        });
    }
}

// ─── History ─────────────────────────────────────────────
async function fetchHistory() {
    const tbody = document.getElementById('historyTableBody');
    try {
        const res = await fetch(`${BACKEND}/history`);
        if (!res.ok) throw new Error('Failed to fetch history');
        const data = await res.json();
        allHistoryData = data;

        if (!data.length) {
            tbody.innerHTML = '<tr><td colspan="6" class="text-center text-muted py-4">No analysis history found.</td></tr>';
            return;
        }

        tbody.innerHTML = '';
        data.forEach((item, idx) => {
            const dateStr = new Date(item.created_at).toLocaleDateString();
            const riskClass = item.risk_score === 'High' ? 'status-high' :
                              item.risk_score === 'Medium' ? 'status-medium' : 'status-low';
            const tr = document.createElement('tr');
            tr.innerHTML = `
                <td>${idx + 1}</td>
                <td><strong>${escHtml(item.project_name)}</strong></td>
                <td>${dateStr}</td>
                <td><span class="version-text">${escHtml(item.versions_compared)}</span></td>
                <td><span class="status-badge ${riskClass}">${item.risk_score}</span></td>
                <td>
                    <button class="btn-icon" onclick="viewHistoryItem(${item.id})" title="View Results">👁 View</button>
                    <button class="btn-icon btn-icon-pdf" onclick="downloadReportById(${item.id}, '${escAttr(item.project_name)}')" title="Download PDF">📥 PDF</button>
                </td>`;
            tbody.appendChild(tr);
        });
    } catch (err) {
        console.error(err);
        tbody.innerHTML = '<tr><td colspan="6" class="text-center text-danger py-4">⚠️ Failed to load history. Is the backend running?</td></tr>';
    }
}

// ─── View a past history item in Results section ─────────
async function viewHistoryItem(id) {
    try {
        const res = await fetch(`${BACKEND}/history/${id}`);
        if (!res.ok) throw new Error('Not found');
        const data = await res.json();

        const placeholder = (count, label) =>
            count > 0
                ? Array(count).fill(`(Text not available for this record — re-run analysis to see full ${label})`)
                : [];

        // Use real arrays from DB; fall back to placeholder only for old records with no JSON stored
        globalResults = {
            ai_insights: data.ai_insights,
            added_requirements: (data.added_requirements && data.added_requirements.length)
                ? data.added_requirements
                : placeholder(data.added_count, 'added requirements'),
            deleted_requirements: (data.deleted_requirements && data.deleted_requirements.length)
                ? data.deleted_requirements
                : placeholder(data.deleted_count, 'deleted requirements'),
            modified_requirements: (data.modified_requirements && data.modified_requirements.length)
                ? data.modified_requirements
                : Array(data.modified_count).fill({ old: '(not available)', new: '(not available)', similarity: 0 }),
            metrics: {
                risk_level: data.risk_level,
                volatility: data.volatility,
                time_delay_days: data.time_delay_days,
                cost_increase_pct: data.cost_increase_pct
            }
        };

        populateResults(globalResults);
        setTimeout(() => scrollToSection('results-section'), 200);
    } catch (err) {
        alert('❌ Could not load this analysis: ' + err.message);
    }
}

// ─── Fetch Reports (same data as history) ────────────────
async function fetchReports() {
    const container = document.getElementById('reportsListContainer');
    try {
        const res = await fetch(`${BACKEND}/history`);
        if (!res.ok) throw new Error('Failed');
        const data = await res.json();

        if (!data.length) {
            container.innerHTML = '<p class="text-center text-muted py-4">No reports available. Run an analysis first.</p>';
            return;
        }

        container.innerHTML = '';
        data.forEach(item => {
            const dateStr = new Date(item.created_at).toLocaleDateString();
            const riskClass = item.risk_score === 'High' ? 'status-high' :
                              item.risk_score === 'Medium' ? 'status-medium' : 'status-low';
            const div = document.createElement('div');
            div.className = 'report-item';
            div.innerHTML = `
                <div class="report-info">
                    <h3>${escHtml(item.project_name)} — Analysis Report</h3>
                    <div class="report-meta">
                        <span>📅 ${dateStr}</span>
                        <span>Versions: ${escHtml(item.versions_compared)}</span>
                        <span class="status-badge ${riskClass}">${item.risk_score} Risk</span>
                    </div>
                </div>
                <div class="report-actions">
                    <button class="btn-outline btn-sm" onclick="viewHistoryItem(${item.id})">👁 View</button>
                    <button class="btn-primary btn-sm" onclick="downloadReportById(${item.id}, '${escAttr(item.project_name)}')">📥 Download PDF</button>
                </div>`;
            container.appendChild(div);
        });
    } catch (err) {
        container.innerHTML = '<p class="text-center text-danger py-4">⚠️ Failed to load reports.</p>';
    }
}

// ─── Dashboard Stats ──────────────────────────────────────
async function loadDashboardStats() {
    try {
        const res = await fetch(`${BACKEND}/history`);
        if (!res.ok) throw new Error();
        const data = await res.json();
        allHistoryData = data;

        document.getElementById('totalAnalyses').textContent = data.length;
        document.getElementById('highRiskCount').textContent = data.filter(d => d.risk_score === 'High').length;
        document.getElementById('lowRiskCount').textContent = data.filter(d => d.risk_score === 'Low').length;

        // Recent activity list
        const list = document.getElementById('recentActivityList');
        if (!data.length) {
            list.innerHTML = '<p class="text-center text-muted py-4">No analyses yet. Upload documents to get started.</p>';
            document.getElementById('avgDelay').textContent = '—';
            return;
        }

        list.innerHTML = '';
        const recent = data.slice(0, 5);
        recent.forEach(item => {
            const dateStr = new Date(item.created_at).toLocaleDateString();
            const riskClass = item.risk_score === 'High' ? 'status-high' :
                              item.risk_score === 'Medium' ? 'status-medium' : 'status-low';
            const div = document.createElement('div');
            div.className = 'activity-item';
            div.innerHTML = `
                <span class="activity-name">📁 ${escHtml(item.project_name)}</span>
                <span class="status-badge ${riskClass}">${item.risk_score}</span>
                <span class="activity-date">${dateStr}</span>
                <span class="activity-action" onclick="viewHistoryItem(${item.id})">👁 View</span>`;
            list.appendChild(div);
        });

    } catch {
        document.getElementById('totalAnalyses').textContent = 'N/A';
        document.getElementById('highRiskCount').textContent = 'N/A';
        document.getElementById('lowRiskCount').textContent = 'N/A';
        document.getElementById('avgDelay').textContent = 'N/A';
        document.getElementById('recentActivityList').innerHTML =
            '<p class="text-center text-danger py-4">⚠️ Could not reach backend API at http://localhost:8000</p>';
    }
}

// ─── PDF Report Download ──────────────────────────────────
async function downloadReportById(id, projectName) {
    try {
        const res = await fetch(`${BACKEND}/history/${id}`);
        if (!res.ok) throw new Error('Report not found');
        const d = await res.json();

        const template = document.getElementById('pdf-template');
        template.innerHTML = buildPdfTemplate(d);
        template.classList.remove('hidden');

        const opt = {
            margin: 0.5,
            filename: `${(projectName || 'Report').replace(/\s+/g, '_')}_Analysis.pdf`,
            image: { type: 'jpeg', quality: 0.98 },
            html2canvas: { scale: 2 },
            jsPDF: { unit: 'in', format: 'letter', orientation: 'portrait' }
        };

        await html2pdf().set(opt).from(template).save();
        template.classList.add('hidden');

    } catch (err) {
        alert('❌ PDF generation failed: ' + err.message);
        console.error(err);
    }
}

function buildPdfTemplate(d) {
    const riskColor = d.risk_level === 'High' ? '#e74c3c' : d.risk_level === 'Medium' ? '#f1c40f' : '#2eca71';
    return `
    <div style="font-family:'Inter',sans-serif;padding:30px;color:#2b3b55;max-width:750px;">
        <div style="text-align:center;margin-bottom:30px;border-bottom:3px solid #3354ff;padding-bottom:20px;">
            <h1 style="color:#3354ff;font-size:26px;font-weight:800;margin:0">AI Requirements Analysis Report</h1>
            <p style="color:#7987a1;margin-top:6px;font-size:13px">Generated by AI Change Analysis V6 · ${new Date().toLocaleString()}</p>
        </div>
        <div style="background:#f6f8fb;padding:20px;border-radius:10px;margin-bottom:24px;">
            <h2 style="font-size:16px;color:#3354ff;margin-top:0;margin-bottom:12px">Project Overview</h2>
            <table style="width:100%;font-size:14px;border-collapse:collapse">
                <tr><td style="padding:6px 0;color:#7987a1;font-weight:600;width:160px">Project Name</td><td style="font-weight:700">${escHtml(d.project_name)}</td></tr>
                <tr><td style="padding:6px 0;color:#7987a1;font-weight:600">Analysis Date</td><td>${new Date(d.created_at).toLocaleString()}</td></tr>
                <tr><td style="padding:6px 0;color:#7987a1;font-weight:600">Versions Compared</td><td>${escHtml(d.old_version_name || '—')} → ${escHtml(d.new_version_name || '—')}</td></tr>
            </table>
        </div>
        <h2 style="font-size:16px;color:#3354ff;margin-bottom:12px">Executive Metrics</h2>
        <div style="display:flex;gap:12px;margin-bottom:24px;">
            <div style="flex:1;background:#fff;padding:14px;border:1px solid #eaedf3;border-radius:8px;text-align:center">
                <div style="font-size:11px;color:#7987a1;font-weight:700;text-transform:uppercase">Risk Level</div>
                <div style="font-size:22px;font-weight:800;color:${riskColor};margin-top:6px">${d.risk_level}</div>
            </div>
            <div style="flex:1;background:#fff;padding:14px;border:1px solid #eaedf3;border-radius:8px;text-align:center">
                <div style="font-size:11px;color:#7987a1;font-weight:700;text-transform:uppercase">Volatility</div>
                <div style="font-size:22px;font-weight:800;margin-top:6px">${(d.volatility || 0).toFixed(1)}%</div>
            </div>
            <div style="flex:1;background:#fff;padding:14px;border:1px solid #eaedf3;border-radius:8px;text-align:center">
                <div style="font-size:11px;color:#7987a1;font-weight:700;text-transform:uppercase">Time Delay</div>
                <div style="font-size:22px;font-weight:800;margin-top:6px">${(d.time_delay_days || 0).toFixed(1)} days</div>
            </div>
            <div style="flex:1;background:#fff;padding:14px;border:1px solid #eaedf3;border-radius:8px;text-align:center">
                <div style="font-size:11px;color:#7987a1;font-weight:700;text-transform:uppercase">Cost Impact</div>
                <div style="font-size:22px;font-weight:800;color:#e74c3c;margin-top:6px">+${(d.cost_increase_pct || 0).toFixed(2)}%</div>
            </div>
        </div>
        <h2 style="font-size:16px;color:#3354ff;margin-bottom:12px">Requirement Changes</h2>
        <div style="display:flex;gap:20px;font-size:14px;margin-bottom:24px">
            <span style="color:#2eca71;font-weight:700">✅ Added: ${d.added_count}</span>
            <span style="color:#e74c3c;font-weight:700">🗑 Deleted: ${d.deleted_count}</span>
            <span style="color:#f1c40f;font-weight:700">✏️ Modified: ${d.modified_count}</span>
        </div>
        <h2 style="font-size:16px;color:#3354ff;margin-bottom:12px">AI Insights & Recommendations</h2>
        <div style="background:#f9f4ff;padding:16px;border-left:4px solid #9024f5;border-radius:0 8px 8px 0;font-style:italic;color:#444;line-height:1.7;font-size:14px">
            ${escHtml(d.ai_insights || 'No insights available.')}
        </div>
        <div style="margin-top:30px;text-align:center;font-size:11px;color:#bbb;border-top:1px solid #eee;padding-top:15px">
            AI Requirements Change Analysis System V6 · Confidential Report
        </div>
    </div>`;
}

// ─── Sidebar scroll-spy ───────────────────────────────────
function initScrollSpy() {
    const sections = [
        { id: 'dashboard-section', target: 'dashboard' },
        { id: 'upload-section', target: 'upload' },
        { id: 'results-section', target: 'results' },
        { id: 'history-section', target: 'history' },
        { id: 'reports-section', target: 'reports' }
    ];

    const observer = new IntersectionObserver((entries) => {
        entries.forEach(entry => {
            if (entry.isIntersecting) {
                const sec = sections.find(s => s.id === entry.target.id);
                if (sec) updateSidebarActive(sec.target);
            }
        });
    }, { threshold: 0.3 });

    sections.forEach(s => {
        const el = document.getElementById(s.id);
        if (el) observer.observe(el);
    });
}

// ─── Sidebar click navigation ────────────────────────────
function initSidebarNav() {
    document.querySelectorAll('.sidebar-nav .nav-item').forEach(item => {
        item.addEventListener('click', (e) => {
            e.preventDefault();
            const target = item.getAttribute('data-target');
            scrollToSection(target + '-section');
        });
    });
}

// ─── Escape helpers ───────────────────────────────────────
function escHtml(str) {
    if (str === null || str === undefined) return '';
    return String(str)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}
function escAttr(str) {
    return String(str || '').replace(/'/g, "\\'");
}

// ─── App Init ─────────────────────────────────────────────
document.addEventListener('DOMContentLoaded', () => {
    // Bind form submit
    const form = document.getElementById('uploadForm');
    if (form) form.addEventListener('submit', handleUpload);

    // Sidebar navigation
    initSidebarNav();

    // Scroll-spy
    initScrollSpy();

    // Kick off data loads
    checkBackendStatus();
    loadDashboardStats();
    fetchHistory();
    fetchReports();

    console.log('✅ AI Requirements Analysis V6 loaded. Backend:', BACKEND);
});
