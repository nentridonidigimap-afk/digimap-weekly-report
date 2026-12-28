import ExcelJS from 'exceljs';
import { formatNumber, formatHours, formatPercent } from './parser.js';

const STATUS_STYLE = {
  good: { fill: 'FFDCFCE7', font: 'FF15803D' },
  attention: { fill: 'FFFEF9C3', font: 'FFA16207' },
  bad: { fill: 'FFFEE2E2', font: 'FFB91C1C' },
  none: { fill: 'FFF3F4F6', font: 'FF6B7280' },
};

const BORDER_THIN = {
  top: { style: 'thin', color: { argb: 'FFE5E7EB' } },
  left: { style: 'thin', color: { argb: 'FFE5E7EB' } },
  bottom: { style: 'thin', color: { argb: 'FFE5E7EB' } },
  right: { style: 'thin', color: { argb: 'FFE5E7EB' } },
};

function styleStatusCell(cell, statusKey) {
  const st = STATUS_STYLE[statusKey] || STATUS_STYLE.none;
  cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: st.fill } };
  cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: st.font } };
  cell.alignment = { horizontal: 'center', vertical: 'middle' };
}

function addCategorySheet(workbook, data, { reportTitle, periodText }) {
  const sheetName = data.category === 'SA' ? 'SA Assessment' : data.category;
  const sheet = workbook.addWorksheet(sheetName, {
    views: [{ state: 'frozen', ySplit: 5 }],
    pageSetup: {
      paperSize: 9, // A4
      orientation: 'portrait',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
    },
  });

  let columns = [];
  let summaryLine = '';
  const s = data.summary || {};
  const m = data.metrics;

  if (data.category === 'OPS') {
    columns = [
      { header: '#', key: 'no', width: 6 },
      { header: 'Store', key: 'store', width: 42 },
      { header: '13:00', key: 's13', width: 10 },
      { header: '15:00', key: 's15', width: 10 },
      { header: '18:00', key: 's18', width: 10 },
      { header: 'Total', key: 'total', width: 11 },
      { header: 'Target', key: 'target', width: 11 },
      { header: '%', key: 'percent', width: 10 },
      { header: 'Status', key: 'status', width: 22 },
    ];
    summaryLine = `Progres OPS: ${formatPercent(s.percent)} (${formatNumber(s.total)} / ${formatNumber(s.target)} sesi)  |  Good: ${m.good}  ·  Need Attention: ${m.attention}  ·  Bad: ${m.bad}  ·  0%: ${m.zero}`;
  } else if (data.category === 'EMS') {
    columns = [
      { header: '#', key: 'no', width: 6 },
      { header: 'Store', key: 'store', width: 44 },
      { header: 'Actual (Sesi)', key: 'actual', width: 15 },
      { header: 'Target (Sesi)', key: 'target', width: 15 },
      { header: '%', key: 'percent', width: 11 },
      { header: 'Status', key: 'status', width: 24 },
    ];
    summaryLine = `Progres EMS: ${formatPercent(s.percent)} (${formatNumber(s.actual)} / ${formatNumber(s.target)} sesi)  |  Good: ${m.good}  ·  Need Attention: ${m.attention}  ·  Bad: ${m.bad}  ·  0 Sesi: ${m.zero}`;
  } else if (data.category === 'PNR') {
    columns = [
      { header: '#', key: 'no', width: 6 },
      { header: 'Store', key: 'store', width: 38 },
      { header: 'Store Trainer', key: 'trainer', width: 26 },
      { header: 'Target (Hours)', key: 'target', width: 15 },
      { header: 'Delivered (Hours)', key: 'delivered', width: 17 },
      { header: 'Planning (Hours)', key: 'planning', width: 16 },
      { header: '%', key: 'percent', width: 10 },
      { header: 'Status', key: 'status', width: 22 },
    ];
    summaryLine = `Progres PNR: ${formatPercent(s.percent)} (Delivered ${formatHours(s.delivered)} / Target ${formatHours(s.target)} jam · Planning ${formatHours(s.planning)} jam)  |  Good: ${m.good}  ·  Need Attention: ${m.attention}  ·  Bad: ${m.bad}`;
  } else {
    columns = [
      { header: '#', key: 'no', width: 6 },
      { header: 'Nama Store', key: 'store', width: 42 },
      { header: 'Jumlah SA', key: 'jumlahSa', width: 12 },
      { header: 'Rata-Rata Poin', key: 'avgPoint', width: 15 },
      { header: 'Rata-Rata Fase', key: 'avgPhase', width: 15 },
      { header: 'SA Tuntas', key: 'tuntas', width: 13 },
      { header: 'Progres Tuntas', key: 'percent', width: 15 },
      { header: 'Status', key: 'status', width: 22 },
    ];
    summaryLine = `Progres SA Assessment: ${formatPercent(s.percent)} (${formatNumber(s.doneCount)} / ${formatNumber(s.totalSa)} SA tuntas · Rata-rata ${formatNumber(s.avgPoint, 1)} Poin / ${formatPercent(s.avgPhase)})  |  Good: ${m.good}  ·  Need Attention: ${m.attention}  ·  Bad: ${m.bad}`;
  }

  sheet.columns = columns.map((c) => ({ key: c.key, width: c.width }));
  const colCount = columns.length;

  // Row 1: Kop Laporan
  sheet.mergeCells(1, 1, 1, colCount);
  const r1 = sheet.getCell(1, 1);
  r1.value = reportTitle;
  r1.font = { name: 'Calibri', size: 14, bold: true, color: { argb: 'FFFFFFFF' } };
  r1.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF18181B' } };
  r1.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
  sheet.getRow(1).height = 28;

  // Row 2: Category & Period
  sheet.mergeCells(2, 1, 2, colCount);
  const r2 = sheet.getCell(2, 1);
  r2.value = `${data.title}  —  ${periodText}`;
  r2.font = { name: 'Calibri', size: 10.5, bold: true, color: { argb: 'FF374151' } };
  r2.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF3F4F6' } };
  r2.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
  sheet.getRow(2).height = 20;

  // Row 3: Progress KPI line
  sheet.mergeCells(3, 1, 3, colCount);
  const r3 = sheet.getCell(3, 1);
  r3.value = summaryLine;
  r3.font = { name: 'Calibri', size: 9.5, color: { argb: 'FF4B5563' } };
  r3.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF9FAFB' } };
  r3.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
  sheet.getRow(3).height = 19;

  // Row 4: Spacer
  sheet.getRow(4).height = 7;

  // Row 5: Table Headers
  const headerRow = sheet.getRow(5);
  columns.forEach((col, i) => {
    const cell = headerRow.getCell(i + 1);
    cell.value = col.header;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF27272A' } };
    cell.alignment = {
      horizontal: i === 1 || (data.category === 'PNR' && i === 2) ? 'left' : 'center',
      vertical: 'middle',
    };
    cell.border = BORDER_THIN;
  });
  headerRow.height = 22;

  // Helper to append a store/summary row
  const appendRow = (rowObj, statusKey, isSummary = false, rowIdx = 0) => {
    const row = sheet.addRow(rowObj);
    row.height = 19;
    row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
      cell.border = BORDER_THIN;
      cell.font = {
        name: 'Calibri',
        size: 10,
        bold: isSummary,
        color: { argb: 'FF111827' },
      };

      if (isSummary) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE5E7EB' } };
      } else if (rowIdx % 2 === 1) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFAFAFB' } };
      }

      if (colNumber === 1) {
        cell.alignment = { horizontal: 'center', vertical: 'middle' };
      } else if (colNumber === 2 || (data.category === 'PNR' && colNumber === 3)) {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      } else if (colNumber === colCount) {
        styleStatusCell(cell, statusKey);
      } else {
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      }
    });

    // Apply numeric formats
    if (data.category === 'OPS') {
      [3, 4, 5, 6, 7].forEach((c) => {
        if (typeof row.getCell(c).value === 'number') row.getCell(c).numFmt = '#,##0';
      });
      if (typeof row.getCell(8).value === 'number') row.getCell(8).numFmt = '0%';
      row.getCell(6).font = { ...row.getCell(6).font, bold: true };
      row.getCell(8).font = { ...row.getCell(8).font, bold: true };
    } else if (data.category === 'EMS') {
      [3, 4].forEach((c) => {
        if (typeof row.getCell(c).value === 'number') row.getCell(c).numFmt = '#,##0';
      });
      if (typeof row.getCell(5).value === 'number') row.getCell(5).numFmt = '0%';
      row.getCell(3).font = { ...row.getCell(3).font, bold: true };
      row.getCell(5).font = { ...row.getCell(5).font, bold: true };
    } else if (data.category === 'PNR') {
      [4, 5, 6].forEach((c) => {
        if (typeof row.getCell(c).value === 'number') row.getCell(c).numFmt = '#,##0.#';
      });
      if (typeof row.getCell(7).value === 'number') row.getCell(7).numFmt = '0%';
      row.getCell(5).font = { ...row.getCell(5).font, bold: true };
      row.getCell(7).font = { ...row.getCell(7).font, bold: true };
    } else {
      // SA Assessment
      if (typeof row.getCell(3).value === 'number') row.getCell(3).numFmt = '#,##0';
      if (typeof row.getCell(4).value === 'number') row.getCell(4).numFmt = '0.0';
      if (typeof row.getCell(5).value === 'number') row.getCell(5).numFmt = '0%';
      if (typeof row.getCell(7).value === 'number') row.getCell(7).numFmt = '0%';
      row.getCell(6).alignment = { horizontal: 'right', vertical: 'middle' };
      row.getCell(6).font = { ...row.getCell(6).font, bold: true };
      row.getCell(7).font = { ...row.getCell(7).font, bold: true };
    }
  };

  if (data.summary) {
    const sum = data.summary;
    if (data.category === 'OPS') {
      appendRow(
        {
          no: '',
          store: sum.store,
          s13: sum.s13,
          s15: sum.s15,
          s18: sum.s18,
          total: sum.total,
          target: sum.target,
          percent: sum.percent !== null ? sum.percent / 100 : '-',
          status: sum.status,
        },
        sum.statusKey,
        true
      );
    } else if (data.category === 'EMS') {
      appendRow(
        {
          no: '',
          store: sum.store,
          actual: sum.actual,
          target: sum.target,
          percent: sum.percent !== null ? sum.percent / 100 : '-',
          status: sum.status,
        },
        sum.statusKey,
        true
      );
    } else if (data.category === 'PNR') {
      appendRow(
        {
          no: '',
          store: sum.store,
          trainer: '-',
          target: sum.target ?? '-',
          delivered: sum.delivered,
          planning: sum.planning,
          percent: sum.percent !== null ? sum.percent / 100 : '-',
          status: sum.status,
        },
        sum.statusKey,
        true
      );
    } else {
      appendRow(
        {
          no: '',
          store: sum.store,
          jumlahSa: sum.jumlahSa,
          avgPoint: sum.avgPoint,
          avgPhase: sum.avgPhase !== null ? sum.avgPhase / 100 : '-',
          tuntas: `${sum.doneCount}/${sum.totalSa}`,
          percent: sum.percent !== null ? sum.percent / 100 : '-',
          status: sum.status,
        },
        sum.statusKey,
        true
      );
    }
  }

  data.stores.forEach((st, idx) => {
    if (data.category === 'OPS') {
      appendRow(
        {
          no: idx + 1,
          store: st.store,
          s13: st.s13,
          s15: st.s15,
          s18: st.s18,
          total: st.total,
          target: st.target,
          percent: st.percent !== null ? st.percent / 100 : '-',
          status: st.status,
        },
        st.statusKey,
        false,
        idx
      );
    } else if (data.category === 'EMS') {
      appendRow(
        {
          no: idx + 1,
          store: st.store,
          actual: st.actual,
          target: st.target,
          percent: st.percent !== null ? st.percent / 100 : '-',
          status: st.status,
        },
        st.statusKey,
        false,
        idx
      );
    } else if (data.category === 'PNR') {
      appendRow(
        {
          no: idx + 1,
          store: st.store,
          trainer: st.trainer,
          target: st.target ?? '-',
          delivered: st.delivered,
          planning: st.planning,
          percent: st.percent !== null ? st.percent / 100 : '-',
          status: st.status,
        },
        st.statusKey,
        false,
        idx
      );
    } else {
      appendRow(
        {
          no: idx + 1,
          store: st.store,
          jumlahSa: st.jumlahSa,
          avgPoint: st.avgPoint,
          avgPhase: st.avgPhase !== null ? st.avgPhase / 100 : '-',
          tuntas: `${st.doneCount}/${st.totalSa}`,
          percent: st.percent !== null ? st.percent / 100 : '-',
          status: st.status,
        },
        st.statusKey,
        false,
        idx
      );
    }
  });
}

export async function exportExcelReport(datasets, { reportTitle, periodText }) {
  const orderedKeys = ['OPS', 'EMS', 'PNR', 'SA'].filter((k) => Boolean(datasets[k]));
  if (!orderedKeys.length) {
    throw new Error('Belum ada data yang di-upload untuk diekspor ke Excel.');
  }

  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Digimap Weekly Report Generator';
  workbook.created = new Date();

  orderedKeys.forEach((key) => {
    addCategorySheet(workbook, datasets[key], { reportTitle, periodText });
  });

  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });

  const safeSlug = (periodText || 'Weekly')
    .replace(/[^a-zA-Z0-9\s-]/g, '')
    .trim()
    .replace(/\s+/g, '_');

  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = `Digimap_Weekly_Report_Area_Dharma_Nentri_${safeSlug}.xlsx`;
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}
