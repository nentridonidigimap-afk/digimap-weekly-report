import './styles.css';
import { createIcons, icons } from 'lucide';
import { parseReportFile, formatNumber, formatHours, formatPercent } from './parser.js';
import { exportPdfReport } from './exportPdf.js';
import { exportExcelReport } from './exportExcel.js';

const CATEGORIES = ['OPS', 'EMS', 'PNR', 'SA'];

const CATEGORY_LABELS = {
  OPS: { num: '01', name: 'OPS · Open Studio', unit: 'sesi' },
  EMS: { num: '02', name: 'EMS · Coaching', unit: 'sesi' },
  PNR: { num: '03', name: 'PNR · Training Hours', unit: 'jam' },
  SA: { num: '04', name: 'SA Assessment', unit: 'SA' },
};

const state = {
  datasets: { OPS: null, EMS: null, PNR: null, SA: null },
  activeTab: 'OPS',
  search: '',
  statusFilter: 'all',
  sort: 'pct-desc',
};

// DOM references
const dropzone = document.getElementById('dropzone');
const fileInput = document.getElementById('fileInput');
const btnResetAll = document.getElementById('btnResetAll');
const btnExportPdf = document.getElementById('btnExportPdf');
const btnExportExcel = document.getElementById('btnExportExcel');
const loadedCounter = document.getElementById('loadedCounter');
const inputReportTitle = document.getElementById('inputReportTitle');
const inputPeriod = document.getElementById('inputPeriod');
const kpiGrid = document.getElementById('kpiGrid');
const tableContainer = document.getElementById('tableContainer');
const searchInput = document.getElementById('searchInput');
const statusFilter = document.getElementById('statusFilter');
const sortSelect = document.getElementById('sortSelect');
const toastStack = document.getElementById('toastStack');

function initDefaultPeriod() {
  const now = new Date();
  const weekOfMonth = Math.ceil(now.getDate() / 7);
  const monthYear = new Intl.DateTimeFormat('id-ID', {
    month: 'long',
    year: 'numeric',
  }).format(now);
  inputPeriod.value = `Minggu ${weekOfMonth} · ${monthYear}`;
}

function showToast(message, type = 'info') {
  const el = document.createElement('div');
  el.className = `toast ${type}`;
  el.textContent = message;
  toastStack.appendChild(el);
  setTimeout(() => {
    el.remove();
  }, 3400);
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getReportMeta() {
  return {
    reportTitle:
      inputReportTitle.value.trim() || 'Digimap Weekly Report Area Dharma & Nentri',
    periodText: inputPeriod.value.trim() || 'Weekly Report',
  };
}

async function handleFiles(fileList) {
  const files = Array.from(fileList || []);
  if (!files.length) return;

  let loadedCount = 0;
  let lastCategory = null;

  for (const file of files) {
    try {
      const parsed = await parseReportFile(file);
      state.datasets[parsed.category] = parsed;
      loadedCount += 1;
      lastCategory = parsed.category;
    } catch (err) {
      showToast(err.message || `Gagal membaca file ${file.name}`, 'error');
    }
  }

  if (loadedCount > 0) {
    // If active tab has no data yet, jump to the newly loaded category
    if (!state.datasets[state.activeTab] && lastCategory) {
      state.activeTab = lastCategory;
    }
    showToast(`${loadedCount} file berhasil dibaca (hanya progres toko).`, 'success');
    renderAll();
  }

  fileInput.value = '';
}

function renderSlotsAndControls() {
  const count = CATEGORIES.filter((c) => Boolean(state.datasets[c])).length;
  loadedCounter.textContent = `${count} / ${CATEGORIES.length} file siap`;
  loadedCounter.classList.toggle('complete', count === CATEGORIES.length);

  btnExportPdf.disabled = count === 0;
  btnExportExcel.disabled = count === 0;
  btnResetAll.hidden = count === 0;

  CATEGORIES.forEach((cat) => {
    const data = state.datasets[cat];
    const slotEl = document.querySelector(`.slot[data-slot="${cat}"]`);
    const metaEl = document.getElementById(`slotMeta-${cat}`);
    const removeBtn = document.querySelector(`.slot-remove[data-remove="${cat}"]`);
    const tabDot = document.getElementById(`tabDot-${cat}`);

    if (data) {
      slotEl.classList.add('loaded');
      metaEl.textContent = `${data.stores.length} toko · ${data.fileName}`;
      metaEl.title = data.fileName;
      removeBtn.hidden = false;
      tabDot.classList.add('ready');
    } else {
      slotEl.classList.remove('loaded');
      metaEl.textContent = 'Belum di-upload';
      metaEl.title = '';
      removeBtn.hidden = true;
      tabDot.classList.remove('ready');
    }
  });

  // Update tab active styles
  document.querySelectorAll('.tab').forEach((tab) => {
    const isActive = tab.dataset.tab === state.activeTab;
    tab.classList.toggle('active', isActive);
    tab.setAttribute('aria-selected', String(isActive));
  });
}

function renderKpiCards() {
  kpiGrid.innerHTML = CATEGORIES.map((cat) => {
    const meta = CATEGORY_LABELS[cat];
    const data = state.datasets[cat];
    const isActive = state.activeTab === cat;

    if (!data) {
      return `
        <button class="kpi-card ${isActive ? 'active' : ''}" data-kpi-tab="${cat}" type="button">
          <div class="kpi-top">
            <span class="kpi-cat">${meta.num} · ${meta.name}</span>
            <span class="badge none">Menunggu File</span>
          </div>
          <p class="kpi-empty">Upload file ${cat === 'SA' ? 'SA Assessment' : cat} untuk melihat ringkasan progres toko.</p>
        </button>
      `;
    }

    const s = data.summary || {};
    const m = data.metrics;
    const pct = s.percent ?? 0;
    const clampedPct = Math.max(0, Math.min(100, pct));

    let ratioText = '';
    if (cat === 'OPS') {
      ratioText = `${formatNumber(s.total)} / ${formatNumber(s.target)} sesi`;
    } else if (cat === 'EMS') {
      ratioText = `${formatNumber(s.actual)} / ${formatNumber(s.target)} sesi`;
    } else if (cat === 'PNR') {
      ratioText = `${formatHours(s.delivered)} / ${formatHours(s.target)} jam`;
    } else {
      ratioText = `${formatNumber(s.doneCount)} / ${formatNumber(s.totalSa)} SA · ${formatNumber(s.avgPoint, 1)} Poin`;
    }

    return `
      <button class="kpi-card ${isActive ? 'active' : ''}" data-kpi-tab="${cat}" type="button">
        <div class="kpi-top">
          <span class="kpi-cat">${meta.num} · ${meta.name}</span>
          <span class="badge ${s.statusKey || 'none'}">${escapeHtml(s.status || '-')}</span>
        </div>
        <div class="kpi-main">
          <span class="kpi-percent">${formatPercent(s.percent)}</span>
          <span class="kpi-ratio">${ratioText}</span>
        </div>
        <div class="progress-track">
          <div class="progress-fill ${s.statusKey || 'none'}" style="width: ${clampedPct}%"></div>
        </div>
        <div class="kpi-stats">
          <span class="kpi-stat-item"><span class="dot good"></span>Good: <strong>${m.good}</strong></span>
          <span class="kpi-stat-item"><span class="dot attention"></span>Attention: <strong>${m.attention}</strong></span>
          <span class="kpi-stat-item"><span class="dot bad"></span>Bad: <strong>${m.bad}</strong></span>
          ${
            cat === 'PNR' && m.none > 0
              ? `<span class="kpi-stat-item"><span class="dot none"></span>No Target: <strong>${m.none}</strong></span>`
              : `<span class="kpi-stat-item">0%: <strong>${m.zero}</strong></span>`
          }
        </div>
      </button>
    `;
  }).join('');

  kpiGrid.querySelectorAll('[data-kpi-tab]').forEach((btn) => {
    btn.addEventListener('click', () => {
      state.activeTab = btn.dataset.kpiTab;
      renderAll();
    });
  });
}

function sortStores(stores, sortMode) {
  const list = stores.map((item, idx) => ({ ...item, _origIdx: idx }));

  if (sortMode === 'pct-desc') {
    list.sort((a, b) => {
      const aNull = a.percent === null || a.percent === undefined;
      const bNull = b.percent === null || b.percent === undefined;
      if (aNull && bNull) return a._origIdx - b._origIdx;
      if (aNull) return 1;
      if (bNull) return -1;
      if (b.percent !== a.percent) return b.percent - a.percent;
      const aVal = a.total ?? a.actual ?? a.delivered ?? a.doneCount ?? 0;
      const bVal = b.total ?? b.actual ?? b.delivered ?? b.doneCount ?? 0;
      if (bVal !== aVal) return bVal - aVal;
      return a.store.localeCompare(b.store, 'id');
    });
  } else if (sortMode === 'pct-asc') {
    list.sort((a, b) => {
      const aNull = a.percent === null || a.percent === undefined;
      const bNull = b.percent === null || b.percent === undefined;
      if (aNull && bNull) return a._origIdx - b._origIdx;
      if (aNull) return 1;
      if (bNull) return -1;
      if (a.percent !== b.percent) return a.percent - b.percent;
      const aVal = a.total ?? a.actual ?? a.delivered ?? a.doneCount ?? 0;
      const bVal = b.total ?? b.actual ?? b.delivered ?? b.doneCount ?? 0;
      if (aVal !== bVal) return aVal - bVal;
      return a.store.localeCompare(b.store, 'id');
    });
  } else if (sortMode === 'store-asc') {
    list.sort((a, b) => a.store.localeCompare(b.store, 'id'));
  } else {
    list.sort((a, b) => a._origIdx - b._origIdx);
  }

  return list;
}

function getFilteredStores(data) {
  const q = state.search.trim().toLowerCase();
  let list = sortStores(data.stores, state.sort);

  if (q) {
    list = list.filter((st) => {
      const inStore = st.store.toLowerCase().includes(q);
      const inTrainer = st.trainer ? st.trainer.toLowerCase().includes(q) : false;
      return inStore || inTrainer;
    });
  }

  if (state.statusFilter !== 'all') {
    if (state.statusFilter === 'zero') {
      list = list.filter((st) => st.percent === 0);
    } else {
      list = list.filter((st) => st.statusKey === state.statusFilter);
    }
  }

  return list;
}

function getExportDatasets() {
  const result = {};
  for (const cat of CATEGORIES) {
    const data = state.datasets[cat];
    if (!data) {
      result[cat] = null;
      continue;
    }
    result[cat] = {
      ...data,
      stores: sortStores(data.stores, state.sort),
    };
  }
  return result;
}

function renderPercentCell(percent, statusKey) {
  const clamped = percent !== null ? Math.max(0, Math.min(100, percent)) : 0;
  return `
    <div class="pct-cell">
      <div class="mini-bar"><div class="mini-bar-fill ${statusKey}" style="width: ${clamped}%"></div></div>
      <span class="num">${formatPercent(percent)}</span>
    </div>
  `;
}

function renderTable() {
  const cat = state.activeTab;
  const data = state.datasets[cat];

  if (!data) {
    const label = cat === 'SA' ? 'SA Assessment' : cat;
    tableContainer.innerHTML = `
      <div class="empty-state">
        <i data-lucide="table-2"></i>
        <h3>Belum ada data ${label}</h3>
        <p>Upload file ekspor <strong>${label}</strong> di area atas untuk melihat progres toko dan mengekspor laporan PDF/Excel.</p>
      </div>
    `;
    createIcons({ icons });
    return;
  }

  const filtered = getFilteredStores(data);
  const s = data.summary;

  let thead = '';
  let rowsHtml = '';

  if (cat === 'OPS') {
    thead = `
      <tr>
        <th class="align-center" style="width:48px">#</th>
        <th>Store</th>
        <th class="align-right">13:00</th>
        <th class="align-right">15:00</th>
        <th class="align-right">18:00</th>
        <th class="align-right">Total</th>
        <th class="align-right">Target</th>
        <th class="align-right">%</th>
        <th class="align-center">Status</th>
      </tr>
    `;
    if (s) {
      rowsHtml += `
        <tr class="summary-row">
          <td class="align-center">—</td>
          <td class="store-name">${escapeHtml(s.store)}</td>
          <td class="align-right num">${formatNumber(s.s13)}</td>
          <td class="align-right num">${formatNumber(s.s15)}</td>
          <td class="align-right num">${formatNumber(s.s18)}</td>
          <td class="align-right num">${formatNumber(s.total)}</td>
          <td class="align-right num">${formatNumber(s.target)}</td>
          <td class="align-right">${renderPercentCell(s.percent, s.statusKey)}</td>
          <td class="align-center"><span class="badge ${s.statusKey}">${escapeHtml(s.status)}</span></td>
        </tr>
      `;
    }
    rowsHtml += filtered
      .map(
        (st, i) => `
      <tr>
        <td class="align-center num" style="color:var(--text-muted)">${i + 1}</td>
        <td class="store-name">${escapeHtml(st.store)}</td>
        <td class="align-right num">${formatNumber(st.s13)}</td>
        <td class="align-right num">${formatNumber(st.s15)}</td>
        <td class="align-right num">${formatNumber(st.s18)}</td>
        <td class="align-right num"><strong>${formatNumber(st.total)}</strong></td>
        <td class="align-right num">${formatNumber(st.target)}</td>
        <td class="align-right">${renderPercentCell(st.percent, st.statusKey)}</td>
        <td class="align-center"><span class="badge ${st.statusKey}">${escapeHtml(st.status)}</span></td>
      </tr>
    `
      )
      .join('');
  } else if (cat === 'EMS') {
    thead = `
      <tr>
        <th class="align-center" style="width:48px">#</th>
        <th>Store</th>
        <th class="align-right">Actual (Sesi)</th>
        <th class="align-right">Target (Sesi)</th>
        <th class="align-right">%</th>
        <th class="align-center">Status</th>
      </tr>
    `;
    if (s) {
      rowsHtml += `
        <tr class="summary-row">
          <td class="align-center">—</td>
          <td class="store-name">${escapeHtml(s.store)}</td>
          <td class="align-right num">${formatNumber(s.actual)}</td>
          <td class="align-right num">${formatNumber(s.target)}</td>
          <td class="align-right">${renderPercentCell(s.percent, s.statusKey)}</td>
          <td class="align-center"><span class="badge ${s.statusKey}">${escapeHtml(s.status)}</span></td>
        </tr>
      `;
    }
    rowsHtml += filtered
      .map(
        (st, i) => `
      <tr>
        <td class="align-center num" style="color:var(--text-muted)">${i + 1}</td>
        <td class="store-name">${escapeHtml(st.store)}</td>
        <td class="align-right num"><strong>${formatNumber(st.actual)}</strong></td>
        <td class="align-right num">${formatNumber(st.target)}</td>
        <td class="align-right">${renderPercentCell(st.percent, st.statusKey)}</td>
        <td class="align-center"><span class="badge ${st.statusKey}">${escapeHtml(st.status)}</span></td>
      </tr>
    `
      )
      .join('');
  } else if (cat === 'PNR') {
    thead = `
      <tr>
        <th class="align-center" style="width:48px">#</th>
        <th>Store</th>
        <th>Store Trainer</th>
        <th class="align-right">Target (Hrs)</th>
        <th class="align-right">Delivered (Hrs)</th>
        <th class="align-right">Planning (Hrs)</th>
        <th class="align-right">%</th>
        <th class="align-center">Status</th>
      </tr>
    `;
    if (s) {
      rowsHtml += `
        <tr class="summary-row">
          <td class="align-center">—</td>
          <td class="store-name">${escapeHtml(s.store)}</td>
          <td>—</td>
          <td class="align-right num">${formatHours(s.target)}</td>
          <td class="align-right num">${formatHours(s.delivered)}</td>
          <td class="align-right num">${formatHours(s.planning)}</td>
          <td class="align-right">${renderPercentCell(s.percent, s.statusKey)}</td>
          <td class="align-center"><span class="badge ${s.statusKey}">${escapeHtml(s.status)}</span></td>
        </tr>
      `;
    }
    rowsHtml += filtered
      .map(
        (st, i) => `
      <tr>
        <td class="align-center num" style="color:var(--text-muted)">${i + 1}</td>
        <td class="store-name">${escapeHtml(st.store)}</td>
        <td style="color:${st.trainer === '-' ? 'var(--text-muted)' : 'var(--text-secondary)'}">${escapeHtml(st.trainer)}</td>
        <td class="align-right num">${formatHours(st.target)}</td>
        <td class="align-right num"><strong>${formatHours(st.delivered)}</strong></td>
        <td class="align-right num">${formatHours(st.planning)}</td>
        <td class="align-right">${renderPercentCell(st.percent, st.statusKey)}</td>
        <td class="align-center"><span class="badge ${st.statusKey}">${escapeHtml(st.status)}</span></td>
      </tr>
    `
      )
      .join('');
  } else {
    // SA Assessment
    thead = `
      <tr>
        <th class="align-center" style="width:48px">#</th>
        <th>Nama Store</th>
        <th class="align-right">Jumlah SA</th>
        <th class="align-right">Rata-Rata Poin</th>
        <th class="align-right">Rata-Rata Fase</th>
        <th class="align-right">SA Tuntas</th>
        <th class="align-right">Progres Tuntas</th>
        <th class="align-center">Status</th>
      </tr>
    `;
    if (s) {
      rowsHtml += `
        <tr class="summary-row">
          <td class="align-center">—</td>
          <td class="store-name">${escapeHtml(s.store)}</td>
          <td class="align-right num">${formatNumber(s.jumlahSa)} SA</td>
          <td class="align-right num">${formatNumber(s.avgPoint, 1)}</td>
          <td class="align-right num">${formatPercent(s.avgPhase)}</td>
          <td class="align-right num">${formatNumber(s.doneCount)}/${formatNumber(s.totalSa)}</td>
          <td class="align-right">${renderPercentCell(s.percent, s.statusKey)}</td>
          <td class="align-center"><span class="badge ${s.statusKey}">${escapeHtml(s.status)}</span></td>
        </tr>
      `;
    }
    rowsHtml += filtered
      .map(
        (st, i) => `
      <tr>
        <td class="align-center num" style="color:var(--text-muted)">${i + 1}</td>
        <td class="store-name">${escapeHtml(st.store)}</td>
        <td class="align-right num">${formatNumber(st.jumlahSa)} SA</td>
        <td class="align-right num">${formatNumber(st.avgPoint, 1)}</td>
        <td class="align-right num">${formatPercent(st.avgPhase)}</td>
        <td class="align-right num"><strong>${formatNumber(st.doneCount)}/${formatNumber(st.totalSa)}</strong></td>
        <td class="align-right">${renderPercentCell(st.percent, st.statusKey)}</td>
        <td class="align-center"><span class="badge ${st.statusKey}">${escapeHtml(st.status)}</span></td>
      </tr>
    `
      )
      .join('');
  }

  tableContainer.innerHTML = `
    <table class="data-table">
      <thead>${thead}</thead>
      <tbody>
        ${
          filtered.length
            ? rowsHtml
            : `${rowsHtml}<tr><td colspan="9" class="align-center" style="padding:28px;color:var(--text-muted)">Tidak ada toko yang cocok dengan filter saat ini.</td></tr>`
        }
      </tbody>
    </table>
    <div class="table-footer">
      <span>Menampilkan <strong>${filtered.length}</strong> dari <strong>${data.stores.length}</strong> toko (${cat})</span>
      <span>Tabel Data Entry bawah otomatis diabaikan</span>
    </div>
  `;
}

function renderAll() {
  renderSlotsAndControls();
  renderKpiCards();
  renderTable();
  createIcons({ icons });
}

// Event Listeners
dropzone.addEventListener('click', () => fileInput.click());
dropzone.addEventListener('keydown', (e) => {
  if (e.key === 'Enter' || e.key === ' ') {
    e.preventDefault();
    fileInput.click();
  }
});

dropzone.addEventListener('dragover', (e) => {
  e.preventDefault();
  dropzone.classList.add('dragover');
});
dropzone.addEventListener('dragleave', () => dropzone.classList.remove('dragover'));
dropzone.addEventListener('drop', (e) => {
  e.preventDefault();
  dropzone.classList.remove('dragover');
  handleFiles(e.dataTransfer?.files);
});

fileInput.addEventListener('change', (e) => handleFiles(e.target.files));

document.querySelectorAll('.slot-remove').forEach((btn) => {
  btn.addEventListener('click', (e) => {
    e.stopPropagation();
    const cat = btn.dataset.remove;
    state.datasets[cat] = null;
    showToast(`File ${cat} dihapus.`);
    renderAll();
  });
});

btnResetAll.addEventListener('click', () => {
  state.datasets = { OPS: null, EMS: null, PNR: null, SA: null };
  state.search = '';
  state.statusFilter = 'all';
  state.sort = 'pct-desc';
  searchInput.value = '';
  statusFilter.value = 'all';
  sortSelect.value = 'pct-desc';
  showToast('Semua file telah direset.');
  renderAll();
});

document.querySelectorAll('.tab').forEach((tab) => {
  tab.addEventListener('click', () => {
    state.activeTab = tab.dataset.tab;
    renderAll();
  });
});

searchInput.addEventListener('input', (e) => {
  state.search = e.target.value;
  renderTable();
});

statusFilter.addEventListener('change', (e) => {
  state.statusFilter = e.target.value;
  renderTable();
});

sortSelect.addEventListener('change', (e) => {
  state.sort = e.target.value;
  renderTable();
});

btnExportPdf.addEventListener('click', () => {
  try {
    exportPdfReport(getExportDatasets(), getReportMeta());
    showToast('Laporan PDF berhasil dibuat sesuai urutan aktif.', 'success');
  } catch (err) {
    showToast(err.message || 'Gagal membuat PDF.', 'error');
  }
});

btnExportExcel.addEventListener('click', async () => {
  btnExportExcel.disabled = true;
  try {
    await exportExcelReport(getExportDatasets(), getReportMeta());
    showToast('Laporan Excel (.xlsx) berhasil dibuat sesuai urutan aktif.', 'success');
  } catch (err) {
    showToast(err.message || 'Gagal membuat Excel.', 'error');
  } finally {
    renderSlotsAndControls();
  }
});

// Boot
initDefaultPeriod();
renderAll();
