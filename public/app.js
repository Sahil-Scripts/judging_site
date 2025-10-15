// public/app.js — full file with toast & saved-location UI
let CRITERIA = {};
const divisionSelect = document.getElementById('divisionSelect');
const criteriaForm = document.getElementById('criteriaForm');
const candidateName = document.getElementById('candidateName');
const notesEl = document.getElementById('notes');
const submitBtn = document.getElementById('submitBtn');
const leaderList = document.getElementById('leaderList');
const recentList = document.getElementById('recentList');
const totalVal = document.getElementById('totalVal');
const percentVal = document.getElementById('percentVal');
const exportBtn = document.getElementById('exportBtn');
const statsSummary = document.getElementById('statsSummary');
const boardTitle = document.getElementById('boardTitle');

// Toast container (create once)
let toastContainer = document.querySelector('.toast-wrap');
if (!toastContainer) {
  toastContainer = document.createElement('div');
  toastContainer.className = 'toast-wrap';
  document.body.appendChild(toastContainer);
}

function showToast({ title = '', msg = '', type = 'success', autoClose = 4000 }) {
  const t = document.createElement('div');
  t.className = `toast ${type}`;
  t.innerHTML = `<div class="t-left"><div class="t-title">${title}</div><div class="t-msg">${msg}</div></div>
                 <div class="close-x">✕</div>`;
  toastContainer.prepend(t);

  const close = () => {
    t.style.opacity = '0';
    setTimeout(() => t.remove(), 200);
  };
  t.querySelector('.close-x').addEventListener('click', close);
  if (autoClose) setTimeout(close, autoClose);
}

// rest of app (sliders, chart, etc.)
// NOTE: the rest of this file is same as previous app.js code, but with the submit/delete/close-excel handlers updated
// I'll paste the complete code (includes criteria rendering, submit, delete, close) below.

let chart = null;
let currentMaxTotal = 100;

async function fetchCriteria() {
  const res = await fetch('/api/criteria');
  const data = await res.json();
  CRITERIA = data.criteria;
  populateDivisions();
}

function populateDivisions() {
  divisionSelect.innerHTML = '';
  Object.keys(CRITERIA).forEach(div => {
    const opt = document.createElement('option');
    opt.value = div;
    opt.textContent = div.charAt(0).toUpperCase() + div.slice(1);
    divisionSelect.appendChild(opt);
  });
  renderCriteriaForm(divisionSelect.value);
  refreshLeaderboard();
}

function renderCriteriaForm(div) {
  criteriaForm.innerHTML = '';
  const arr = CRITERIA[div];
  let maxTotal = 0;
  arr.forEach(item => {
    const [name, max] = item;
    maxTotal += Number(max || 0);
    const idSafe = name.replace(/\s+/g, '_').replace(/[^\w\-]/g, '');
    const row = document.createElement('div');
    row.className = 'crit-row';
    row.innerHTML = `
      <div class="crit-top">
        <div class="crit-title">${name}</div>
        <div class="crit-sub">max ${max} pts</div>
      </div>
      <div class="crit-slider-row">
        <input type="range" class="crit-slider" min="0" max="${max}" step="0.5" data-crit="${name}" id="s_${idSafe}" value="0" />
        <div class="slider-value"><span id="v_${idSafe}">0</span> / ${max}</div>
      </div>
    `;
    criteriaForm.appendChild(row);
  });
  currentMaxTotal = maxTotal;
  updateTotals();
  criteriaForm.querySelectorAll('.crit-slider').forEach(sl => {
    sl.addEventListener('input', (e) => {
      const key = e.target.dataset.crit;
      const idSafe = key.replace(/\s+/g, '_').replace(/[^\w\-]/g, '');
      const valEl = document.getElementById(`v_${idSafe}`);
      valEl.textContent = e.target.value;
      updateTotals();
    });
  });
  boardTitle.textContent = `${div.charAt(0).toUpperCase() + div.slice(1)} Leaderboard`;
}

function updateTotals() {
  const sliders = criteriaForm.querySelectorAll('.crit-slider');
  let sum = 0;
  sliders.forEach(s => { sum += Number(s.value || 0); });
  const percent = currentMaxTotal ? Math.round((sum / currentMaxTotal) * 100) : 0;
  totalVal.textContent = sum;
  percentVal.textContent = `${percent}%`;
  percentVal.style.color = percent >= 75 ? '#16a34a' : percent >= 50 ? '#f59e0b' : '#ef4444';
}

divisionSelect.addEventListener('change', () => {
  renderCriteriaForm(divisionSelect.value);
  refreshLeaderboard();
});

submitBtn.addEventListener('click', async () => {
  const div = divisionSelect.value;
  const name = candidateName.value.trim();
  if (!name) {
    alert('Please enter candidate name');
    return;
  }
  const sliders = criteriaForm.querySelectorAll('.crit-slider');
  const scores = {};
  sliders.forEach(s => { scores[s.dataset.crit] = Number(s.value || 0); });
  const total = Object.values(scores).reduce((s, v) => s + Number(v || 0), 0);

  const payload = { name, division: div, scores, notes: notesEl.value };
  try {
    submitBtn.disabled = true;
    submitBtn.textContent = 'Saving...';
    const res = await fetch('/api/submit', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify(payload)
    });
    const data = await res.json();
    if (data.ok) {
      candidateName.value = '';
      notesEl.value = '';
      document.querySelectorAll('.crit-slider').forEach(s => {
        s.value = 0;
        const idSafe = s.dataset.crit.replace(/\s+/g, '_').replace(/[^\w\-]/g, '');
        document.getElementById(`v_${idSafe}`).textContent = '0';
      });
      updateTotals();
      renderLeaderboard(data.leaderboard);
      // show saved location toast and attach message to recent UI
      if (data.primary) {
        showToast({ title: 'Saved', msg: 'Saved to judging.xlsx', type: 'success' });
      } else {
        const filename = data.writeTo ? data.writeTo.split(/[\\/]/).pop() : 'backup';
        showToast({ title: 'Saved (backup)', msg: `Saved to backup: ${filename}`, type: 'warn' });
      }
      showRecentSubmission(data.row, div, data.primary, data.writeTo);
    } else {
      showToast({ title: 'Save failed', msg: data.error || 'Server error', type: 'err', autoClose: 6000 });
    }
  } catch (err) {
    console.error(err);
    showToast({ title: 'Save error', msg: 'Server error. See console.', type: 'err', autoClose: 8000 });
  } finally {
    submitBtn.disabled = false;
    submitBtn.textContent = 'Submit';
  }
});

function showRecentSubmission(row, division, primary = true, writePath = '') {
  const el = document.createElement('div');
  el.className = 'recent-row';
  el.dataset.id = row.id;
  const savedLabel = primary ? `<span class="small">Saved: primary</span>` : `<span class="small">Saved: ${writePath.split(/[\\/]/).pop()}</span>`;
  el.innerHTML = `
    <div class="recent-left">
      <div class="avatar">${row.name.split(' ').map(s=>s[0]||'').slice(0,2).join('').toUpperCase()}</div>
    </div>
    <div class="recent-right">
      <div class="rname">${row.name}</div>
      <div class="rmeta">${new Date(row.timestamp).toLocaleString()} • ${savedLabel}</div>
    </div>
    <div class="recent-actions">
      <button class="btn small delete-btn" data-id="${row.id}" data-division="${division}" title="Delete">
        <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor"><path d="M3 6h18"/><path d="M8 6V4h8v2"/><path d="M10 11v6"/><path d="M14 11v6"/></svg>
      </button>
    </div>
  `;
  recentList.prepend(el);

  // attach delete handler
  const btn = el.querySelector('.delete-btn');
  btn.addEventListener('click', async (e) => {
    const id = e.currentTarget.dataset.id;
    const division = e.currentTarget.dataset.division;
    if (!confirm('Delete this submission permanently from Excel? This cannot be undone.')) return;
    try {
      const resp = await fetch(`/api/delete/${division}/${id}`, { method: 'DELETE' });
      const j = await resp.json();
      if (resp.ok && j.ok) {
        el.remove();
        renderLeaderboard(j.leaderboard);
        showToast({ title: 'Deleted', msg: 'Row removed from judging.xlsx', type: 'success' });
      } else {
        showToast({ title: 'Delete failed', msg: j.reason || j.error || 'server error', type: 'err', autoClose: 7000 });
      }
    } catch (err) {
      console.error('Delete error', err);
      showToast({ title: 'Delete error', msg: 'Server error. See console.', type: 'err', autoClose: 7000 });
    }
  });

  while (recentList.children.length > 12) recentList.removeChild(recentList.lastChild);
}

async function refreshLeaderboard() {
  try {
    const res = await fetch('/api/leaderboard');
    const data = await res.json();
    renderLeaderboard(data.leaderboard);
  } catch (err) {
    console.error('Could not fetch leaderboard', err);
  }
}

function renderLeaderboard(board) {
  const div = divisionSelect.value;
  const rows = (board && board[div]) || [];
  const count = rows.length;
  const avg = count ? (rows.reduce((s, r) => s + r.total, 0) / count).toFixed(2) : '0.00';
  statsSummary.textContent = `${count} candidates • Avg ${avg}`;
  leaderList.innerHTML = rows.map((r, idx) => {
    const initials = (r.name.split(' ').map(s=>s[0]||'').slice(0,2).join('') || 'NA').toUpperCase();
    return `<div class="leader-row" data-id="${r.id}">
      <div class="leader-left"><div class="avatar small">${initials}</div></div>
      <div class="leader-mid"><div class="lname">${r.name}</div><div class="lmeta">${new Date(r.timestamp).toLocaleString()}</div></div>
      <div class="leader-right"><div class="score">${r.total}</div></div>
    </div>`;
  }).join('');
  renderChart(rows.slice(0,8));
}

function renderChart(rows) {
  const ctx = document.getElementById('leaderChart').getContext('2d');
  const labels = rows.map(r => r.name.length > 20 ? r.name.slice(0,17) + '…' : r.name);
  const data = rows.map(r => r.total);
  const max = Math.max(...data, 10);
  const g = ctx.createLinearGradient(0,0,0,200);
  g.addColorStop(0,'#7c3aed'); g.addColorStop(1,'#06b6d4');
  const backgroundColors = data.map((v,i) => i===0 ? 'rgba(255,205,86,0.95)' : g);
  if (chart) chart.destroy();
  chart = new Chart(ctx, {
    type: 'bar',
    data: { labels, datasets: [{ label:'Score', data, backgroundColor: backgroundColors, borderRadius: 10, barThickness: 30, maxBarThickness: 36 }] },
    options: {
      responsive:true, maintainAspectRatio:false,
      plugins: {
        legend: { display:false },
        tooltip: {
          callbacks: {
            label: function(context) {
              const score = context.parsed.y;
              const percent = Math.round((score / currentMaxTotal) * 100);
              return `${score} pts — ${percent}%`;
            }
          },
          backgroundColor: '#0b1220', titleColor:'#fff', bodyColor:'#fff', padding:10, cornerRadius:8
        }
      },
      scales: { x:{ grid:{display:false}, ticks:{color:'#dbeafe'} }, y:{ beginAtZero:true, suggestedMax: Math.ceil(max*1.1), grid:{color:'rgba(255,255,255,0.04)'}, ticks:{color:'#dbeafe'} } }
    }
  });
}

// Close Excel button (wired to /api/close-excel)
async function closeExcelOnServer() {
  if (!confirm('This will force-close Excel on the server machine and may cause unsaved changes to be lost. Proceed?')) return;
  try {
    const res = await fetch('/api/close-excel', { method: 'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify({ confirm: true }) });
    const j = await res.json();
    if (j.ok) {
      showToast({ title: 'Closed Excel', msg: 'Excel processes closed on server. Merging backups...', type: 'success' });
      // refresh leaderboard after a short delay so merge may have happened
      setTimeout(refreshLeaderboard, 2200);
    } else {
      showToast({ title: 'Close Failed', msg: j.error || JSON.stringify(j), type: 'err', autoClose: 8000 });
    }
  } catch (err) {
    console.error('Close excel error', err);
    showToast({ title: 'Close error', msg: 'Server error. See console.', type: 'err', autoClose: 8000 });
  }
}

// attach Close Excel button (if not present)
(function attachCloseButton() {
  const topActions = document.querySelector('.top-actions');
  if (!topActions) return;
  if (!document.getElementById('closeExcelBtn')) {
    const closeBtn = document.createElement('button');
    closeBtn.className = 'btn ghost';
    closeBtn.id = 'closeExcelBtn';
    closeBtn.textContent = 'Close Excel';
    closeBtn.title = 'Force-close Excel on server machine (use with caution)';
    topActions.insertBefore(closeBtn, topActions.firstChild);
    closeBtn.addEventListener('click', closeExcelOnServer);
  }
})();

exportBtn.addEventListener('click', async () => {
  exportBtn.disabled = true; exportBtn.textContent = 'Exporting...';
  try {
    const resp = await fetch('/api/export');
    if (!resp.ok) throw new Error('Export failed');
    const blob = await resp.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a'); a.href = url; a.download = `dsc-judging-export-${Date.now()}.xlsx`; document.body.appendChild(a); a.click(); a.remove(); URL.revokeObjectURL(url);
    showToast({ title: 'Export', msg: 'Export downloaded', type: 'success' });
  } catch (err) { console.error('Export error', err); showToast({ title: 'Export error', msg: 'See console', type: 'err' }); }
  finally { exportBtn.disabled = false; exportBtn.textContent = 'Export'; }
});

fetchCriteria().then(refreshLeaderboard);
