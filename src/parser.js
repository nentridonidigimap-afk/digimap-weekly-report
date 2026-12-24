import * as XLSX from 'xlsx';

/**
 * Parse numbers formatted in Indonesian locale (e.g., "1.442", "157,5", "39%", "-")
 */
export function parseIndoNumber(raw) {
  if (raw === null || raw === undefined) return null;
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : null;

  const str = String(raw).trim();
  if (!str || str === '-' || str === '—') return null;

  const cleaned = str.replace(/%/g, '').replace(/\s+/g, '');

  // Both dot and comma: dot is thousands, comma is decimal
  if (cleaned.includes('.') && cleaned.includes(',')) {
    const num = Number(cleaned.replace(/\./g, '').replace(',', '.'));
    return Number.isFinite(num) ? num : null;
  }

  // Only comma: Indonesian decimal separator (e.g., 157,5)
  if (cleaned.includes(',')) {
    const num = Number(cleaned.replace(',', '.'));
    return Number.isFinite(num) ? num : null;
  }

  // Only dot: check if Indonesian thousands separator (e.g., 1.442 or 2.666)
  if (/^-?\d{1,3}(\.\d{3})+$/.test(cleaned)) {
    const num = Number(cleaned.replace(/\./g, ''));
    return Number.isFinite(num) ? num : null;
  }

  const num = Number(cleaned);
  return Number.isFinite(num) ? num : null;
}

export function classifyStatus(statusText) {
  const s = String(statusText || '').toLowerCase().trim();
  if (!s || s === '-' || s === '—') return 'none';
  if (s.includes('good')) return 'good';
  if (s.includes('attention') || s.includes('warn')) return 'attention';
  if (s.includes('bad') || s.includes('improve')) return 'bad';
  return 'none';
}

export function formatNumber(val, decimals = 0) {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  }).format(val);
}

export function formatHours(val) {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  const hasDecimal = Math.abs(val % 1) > 0.001;
  return new Intl.NumberFormat('id-ID', {
    minimumFractionDigits: hasDecimal ? 1 : 0,
    maximumFractionDigits: 1,
  }).format(val);
}

export function formatPercent(val) {
  if (val === null || val === undefined || !Number.isFinite(val)) return '-';
  return `${Math.round(val)}%`;
}

/**
 * Extract 2D array of rows from the TOP summary table only.
 * Supports both Excel-HTML (.xls exports) and native .xlsx/.xls/.csv files.
 */
async function extractTopTableRows(file) {
  const buffer = await file.arrayBuffer();
  const textSample = new TextDecoder('utf-8').decode(buffer.slice(0, 4096));
  const looksLikeHtml = /<html|<table|<tr|<td/i.test(textSample);

  if (looksLikeHtml) {
    const fullText = new TextDecoder('utf-8').decode(buffer);
    const parser = new DOMParser();
    const doc = parser.parseFromString(fullText, 'text/html');
    const tables = Array.from(doc.querySelectorAll('table'));

    if (!tables.length) {
      throw new Error(`Tidak ditemukan tabel di file "${file.name}".`);
    }

    // Always pick the top summary table (first table, or the one mentioning "Komparasi")
    const targetTable =
      tables.find((t) => /komparasi|all stores/i.test(t.textContent || '')) || tables[0];

    const rows = [];
    for (const tr of Array.from(targetTable.querySelectorAll('tr'))) {
      const cells = Array.from(tr.querySelectorAll('th, td')).map((cell) =>
        (cell.textContent || '').replace(/\s+/g, ' ').trim()
      );
      if (cells.some((c) => c.length > 0)) {
        rows.push(cells);
      }
    }
    return rows;
  }

  // Fallback: native Excel (.xlsx / .xls / .csv) via SheetJS
  const workbook = XLSX.read(buffer, { type: 'array' });
  const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
  const allRows = XLSX.utils.sheet_to_json(firstSheet, { header: 1, raw: false, defval: '' });

  const topRows = [];
  let started = false;
  for (const rawRow of allRows) {
    const row = rawRow.map((c) => String(c ?? '').replace(/\s+/g, ' ').trim());
    const joined = row.join(' ');

    if (!joined) {
      if (started && topRows.length > 2) break;
      continue;
    }

    // Stop immediately when reaching the bottom Data Entry section
    if (/^data entry/i.test(joined) || /waktu input/i.test(joined)) {
      break;
    }

    started = true;
    topRows.push(row);
  }

  if (!topRows.length) {
    throw new Error(`File "${file.name}" kosong atau tidak dapat dibaca.`);
  }
  return topRows;
}

function detectCategory(titleText, headers) {
  const titleLower = (titleText || '').toLowerCase();
  const headerLower = headers.map((h) => h.toLowerCase()).join(' | ');

  if (titleLower.includes('ops') || (headerLower.includes('13:00') && headerLower.includes('15:00'))) {
    return 'OPS';
  }
  if (titleLower.includes('ems') || headerLower.includes('actual (sesi)') || headerLower.includes('target (sesi)')) {
    return 'EMS';
  }
  if (
    titleLower.includes('pnr') ||
    headerLower.includes('store trainer') ||
    headerLower.includes('delivered (hours)')
  ) {
    return 'PNR';
  }
  return null;
}

function buildMetrics(stores) {
  const counts = { total: stores.length, good: 0, attention: 0, bad: 0, none: 0, zero: 0 };
  for (const s of stores) {
    counts[s.statusKey] = (counts[s.statusKey] || 0) + 1;
    if (s.percent === 0) counts.zero += 1;
  }
  return counts;
}

/**
 * Parse one uploaded report file (OPS, EMS, or PNR)
 */
export async function parseReportFile(file) {
  const rows = await extractTopTableRows(file);

  // Locate header row (the row whose first cell is "Store")
  const headerIdx = rows.findIndex((r) => /^store$/i.test(r[0] || ''));
  if (headerIdx === -1) {
    throw new Error(
      `Format kolom "Store" tidak ditemukan di "${file.name}". Pastikan file merupakan export OPS, EMS, atau PNR.`
    );
  }

  const titleText = headerIdx > 0 ? rows[0].filter(Boolean).join(' ') : '';
  const headers = rows[headerIdx];
  const category = detectCategory(titleText, headers);

  if (!category) {
    throw new Error(
      `Kategori file "${file.name}" tidak dikenali (bukan OPS, EMS, atau PNR).`
    );
  }

  const dataRows = rows.slice(headerIdx + 1).filter((r) => r[0] && r[0].trim().length > 0);

  let summary = null;
  const stores = [];

  for (const r of dataRows) {
    const storeName = r[0].trim();
    const isSummary = /^all stores/i.test(storeName);

    let item;
    if (category === 'OPS') {
      const s13 = parseIndoNumber(r[1]);
      const s15 = parseIndoNumber(r[2]);
      const s18 = parseIndoNumber(r[3]);
      const total = parseIndoNumber(r[4]);
      const target = parseIndoNumber(r[5]);
      const percent = parseIndoNumber(r[6]);
      const status = (r[7] || '-').trim();
      item = {
        store: storeName,
        s13: s13 ?? 0,
        s15: s15 ?? 0,
        s18: s18 ?? 0,
        total: total ?? 0,
        target: target ?? 0,
        percent,
        status,
        statusKey: classifyStatus(status),
      };
    } else if (category === 'EMS') {
      const actual = parseIndoNumber(r[1]);
      const target = parseIndoNumber(r[2]);
      const percent = parseIndoNumber(r[3]);
      const status = (r[4] || '-').trim();
      item = {
        store: storeName,
        actual: actual ?? 0,
        target: target ?? 0,
        percent,
        status,
        statusKey: classifyStatus(status),
      };
    } else {
      // PNR
      const trainer = (r[1] || '-').trim() || '-';
      const target = parseIndoNumber(r[2]);
      const delivered = parseIndoNumber(r[3]);
      const planning = parseIndoNumber(r[4]);
      const percent = parseIndoNumber(r[5]);
      const status = (r[6] || '-').trim();
      item = {
        store: storeName,
        trainer: isSummary ? '' : trainer,
        target,
        delivered: delivered ?? 0,
        planning: planning ?? 0,
        percent,
        status,
        statusKey: classifyStatus(status),
      };
    }

    if (isSummary) {
      summary = item;
    } else {
      stores.push(item);
    }
  }

  return {
    category,
    fileName: file.name,
    title: titleText || `Komparasi Target vs Aktual ${category}`,
    summary,
    stores,
    metrics: buildMetrics(stores),
    loadedAt: new Date(),
  };
}
