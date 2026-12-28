import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import { formatNumber, formatHours, formatPercent } from './parser.js';

const CATEGORY_META = {
  OPS: {
    index: '01',
    label: 'OPS — Open Studio',
    subtitle: 'Komparasi Target vs Aktual Sesi Open Studio per Toko',
  },
  EMS: {
    index: '02',
    label: 'EMS — Coaching Session',
    subtitle: 'Komparasi Target vs Aktual Sesi EMS per Toko',
  },
  PNR: {
    index: '03',
    label: 'PNR — Training Hours',
    subtitle: 'Komparasi Target vs Delivered & Planning Hours per Toko',
  },
  SA: {
    index: '04',
    label: 'SA Assessment',
    subtitle: 'Komparasi Progres Tuntas & Rata-Rata Skor SA Assessment per Toko',
  },
};

function getStatusColors(statusKey) {
  switch (statusKey) {
    case 'good':
      return { fill: [220, 252, 231], text: [21, 128, 61] };
    case 'attention':
      return { fill: [254, 249, 195], text: [161, 98, 7] };
    case 'bad':
      return { fill: [254, 226, 226], text: [185, 28, 28] };
    default:
      return { fill: [243, 244, 246], text: [107, 114, 128] };
  }
}

function drawHeaderAndKpi(doc, data, { reportTitle, periodText }) {
  const pageWidth = doc.internal.pageSize.getWidth();
  const marginX = 11;
  const meta = CATEGORY_META[data.category];

  // Top dark accent bar
  doc.setFillColor(24, 24, 27);
  doc.rect(marginX, 9, pageWidth - marginX * 2, 1.2, 'F');

  // Kop Laporan
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(12.5);
  doc.setTextColor(17, 24, 39);
  doc.text(reportTitle, marginX, 15.5);

  // Period on right
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8.5);
  doc.setTextColor(75, 85, 99);
  doc.text(periodText, pageWidth - marginX, 15.5, { align: 'right' });

  // Category badge & subtitle
  doc.setFillColor(24, 24, 27);
  doc.roundedRect(marginX, 18.5, 44, 5.5, 1, 1, 'F');
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(7.5);
  doc.setTextColor(255, 255, 255);
  doc.text(`${meta.index}  ${meta.label.toUpperCase()}`, marginX + 2.2, 22.2);

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8.5);
  doc.setTextColor(75, 85, 99);
  doc.text(meta.subtitle, marginX + 47, 22.2);

  // KPI Cards Strip (4 compact boxes)
  const kpiY = 26.5;
  const kpiH = 14.5;
  const gap = 2.5;
  const totalW = pageWidth - marginX * 2;
  const boxW = (totalW - gap * 3) / 4;

  const s = data.summary || {};
  const m = data.metrics;

  let kpis = [];
  if (data.category === 'OPS') {
    kpis = [
      {
        label: 'PENCAPAIAN TOTAL',
        value: formatPercent(s.percent),
        sub: `${formatNumber(s.total)} / ${formatNumber(s.target)} sesi`,
        statusKey: s.statusKey,
      },
      {
        label: 'DISTRIBUSI SESI',
        value: `${formatNumber(s.s13)} · ${formatNumber(s.s15)} · ${formatNumber(s.s18)}`,
        sub: '13:00  |  15:00  |  18:00',
      },
      {
        label: 'GOOD / ATTENTION',
        value: `${m.good} / ${m.attention}`,
        sub: `dari ${m.total} toko`,
      },
      {
        label: 'BAD / BELUM INPUT (0%)',
        value: `${m.bad} / ${m.zero}`,
        sub: 'perlu tindak lanjut',
      },
    ];
  } else if (data.category === 'EMS') {
    kpis = [
      {
        label: 'PENCAPAIAN TOTAL',
        value: formatPercent(s.percent),
        sub: `${formatNumber(s.actual)} / ${formatNumber(s.target)} sesi`,
        statusKey: s.statusKey,
      },
      {
        label: 'TOKO GOOD',
        value: `${m.good} toko`,
        sub: 'mencapai target',
      },
      {
        label: 'NEED ATTENTION',
        value: `${m.attention} toko`,
        sub: 'mendekati target',
      },
      {
        label: 'BAD / 0 SESI',
        value: `${m.bad} / ${m.zero}`,
        sub: `dari ${m.total} toko`,
      },
    ];
  } else if (data.category === 'PNR') {
    kpis = [
      {
        label: 'DELIVERED VS TARGET',
        value: formatPercent(s.percent),
        sub: `${formatHours(s.delivered)} / ${formatHours(s.target)} jam`,
        statusKey: s.statusKey,
      },
      {
        label: 'PLANNING HOURS',
        value: `${formatHours(s.planning)} jam`,
        sub: 'terjadwal di sistem',
      },
      {
        label: 'GOOD / ATTENTION',
        value: `${m.good} / ${m.attention}`,
        sub: `dari ${m.total - m.none} toko bertarget`,
      },
      {
        label: 'BAD / TANPA TARGET',
        value: `${m.bad} / ${m.none}`,
        sub: 'status toko PNR',
      },
    ];
  } else {
    // SA Assessment
    kpis = [
      {
        label: 'PROGRES TUNTAS',
        value: formatPercent(s.percent),
        sub: `${formatNumber(s.doneCount)} / ${formatNumber(s.totalSa)} SA tuntas`,
        statusKey: s.statusKey,
      },
      {
        label: 'RATA-RATA SKOR',
        value: `${formatNumber(s.avgPoint, 1)} Poin`,
        sub: `Rata-rata fase ${formatPercent(s.avgPhase)}`,
      },
      {
        label: 'GOOD / ATTENTION',
        value: `${m.good} / ${m.attention}`,
        sub: `dari ${m.total} toko`,
      },
      {
        label: 'BAD / BELUM TUNTAS (0%)',
        value: `${m.bad} / ${m.zero}`,
        sub: 'perlu tindak lanjut',
      },
    ];
  }

  kpis.forEach((kpi, idx) => {
    const x = marginX + idx * (boxW + gap);
    doc.setFillColor(248, 249, 250);
    doc.setDrawColor(229, 231, 235);
    doc.setLineWidth(0.25);
    doc.roundedRect(x, kpiY, boxW, kpiH, 1.2, 1.2, 'FD');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(6.2);
    doc.setTextColor(107, 114, 128);
    doc.text(kpi.label, x + 2.5, kpiY + 4);

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(10.5);
    if (kpi.statusKey) {
      const col = getStatusColors(kpi.statusKey).text;
      doc.setTextColor(col[0], col[1], col[2]);
    } else {
      doc.setTextColor(17, 24, 39);
    }
    doc.text(kpi.value, x + 2.5, kpiY + 9.4);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(6.5);
    doc.setTextColor(107, 114, 128);
    doc.text(kpi.sub, x + 2.5, kpiY + 13);
  });

  return kpiY + kpiH + 3;
}

function buildTableConfig(data) {
  const rows = [];
  const statusKeys = [];

  if (data.category === 'OPS') {
    if (data.summary) {
      const s = data.summary;
      rows.push([
        '',
        s.store,
        formatNumber(s.s13),
        formatNumber(s.s15),
        formatNumber(s.s18),
        formatNumber(s.total),
        formatNumber(s.target),
        formatPercent(s.percent),
        s.status,
      ]);
      statusKeys.push(s.statusKey);
    }
    data.stores.forEach((st, i) => {
      rows.push([
        String(i + 1),
        st.store,
        formatNumber(st.s13),
        formatNumber(st.s15),
        formatNumber(st.s18),
        formatNumber(st.total),
        formatNumber(st.target),
        formatPercent(st.percent),
        st.status,
      ]);
      statusKeys.push(st.statusKey);
    });

    return {
      head: [['#', 'Store', '13:00', '15:00', '18:00', 'Total', 'Target', '%', 'Status']],
      body: rows,
      statusColIndex: 8,
      statusKeys,
      columnStyles: {
        0: { halign: 'center', cellWidth: 7 },
        1: { halign: 'left', cellWidth: 'auto' },
        2: { halign: 'right', cellWidth: 13 },
        3: { halign: 'right', cellWidth: 13 },
        4: { halign: 'right', cellWidth: 13 },
        5: { halign: 'right', cellWidth: 14, fontStyle: 'bold' },
        6: { halign: 'right', cellWidth: 14 },
        7: { halign: 'right', cellWidth: 13, fontStyle: 'bold' },
        8: { halign: 'center', cellWidth: 32 },
      },
    };
  }

  if (data.category === 'EMS') {
    if (data.summary) {
      const s = data.summary;
      rows.push([
        '',
        s.store,
        formatNumber(s.actual),
        formatNumber(s.target),
        formatPercent(s.percent),
        s.status,
      ]);
      statusKeys.push(s.statusKey);
    }
    data.stores.forEach((st, i) => {
      rows.push([
        String(i + 1),
        st.store,
        formatNumber(st.actual),
        formatNumber(st.target),
        formatPercent(st.percent),
        st.status,
      ]);
      statusKeys.push(st.statusKey);
    });

    return {
      head: [['#', 'Store', 'Actual (Sesi)', 'Target (Sesi)', '%', 'Status']],
      body: rows,
      statusColIndex: 5,
      statusKeys,
      columnStyles: {
        0: { halign: 'center', cellWidth: 8 },
        1: { halign: 'left', cellWidth: 'auto' },
        2: { halign: 'right', cellWidth: 25, fontStyle: 'bold' },
        3: { halign: 'right', cellWidth: 25 },
        4: { halign: 'right', cellWidth: 16, fontStyle: 'bold' },
        5: { halign: 'center', cellWidth: 36 },
      },
    };
  }

  if (data.category === 'PNR') {
    if (data.summary) {
      const s = data.summary;
      rows.push([
        '',
        s.store,
        '-',
        formatHours(s.target),
        formatHours(s.delivered),
        formatHours(s.planning),
        formatPercent(s.percent),
        s.status,
      ]);
      statusKeys.push(s.statusKey);
    }
    data.stores.forEach((st, i) => {
      rows.push([
        String(i + 1),
        st.store,
        st.trainer,
        formatHours(st.target),
        formatHours(st.delivered),
        formatHours(st.planning),
        formatPercent(st.percent),
        st.status,
      ]);
      statusKeys.push(st.statusKey);
    });

    return {
      head: [['#', 'Store', 'Store Trainer', 'Target (Hrs)', 'Delivered', 'Planning', '%', 'Status']],
      body: rows,
      statusColIndex: 7,
      statusKeys,
      columnStyles: {
        0: { halign: 'center', cellWidth: 7 },
        1: { halign: 'left', cellWidth: 53 },
        2: { halign: 'left', cellWidth: 34 },
        3: { halign: 'right', cellWidth: 18 },
        4: { halign: 'right', cellWidth: 16, fontStyle: 'bold' },
        5: { halign: 'right', cellWidth: 16 },
        6: { halign: 'right', cellWidth: 12, fontStyle: 'bold' },
        7: { halign: 'center', cellWidth: 31 },
      },
    };
  }

  // SA Assessment
  if (data.summary) {
    const s = data.summary;
    rows.push([
      '',
      s.store,
      `${formatNumber(s.jumlahSa)} SA`,
      formatNumber(s.avgPoint, 1),
      formatPercent(s.avgPhase),
      `${formatNumber(s.doneCount)}/${formatNumber(s.totalSa)}`,
      formatPercent(s.percent),
      s.status,
    ]);
    statusKeys.push(s.statusKey);
  }
  data.stores.forEach((st, i) => {
    rows.push([
      String(i + 1),
      st.store,
      `${formatNumber(st.jumlahSa)} SA`,
      formatNumber(st.avgPoint, 1),
      formatPercent(st.avgPhase),
      `${formatNumber(st.doneCount)}/${formatNumber(st.totalSa)}`,
      formatPercent(st.percent),
      st.status,
    ]);
    statusKeys.push(st.statusKey);
  });

  return {
    head: [['#', 'Nama Store', 'Jml SA', 'Poin', 'Fase', 'Tuntas', '%', 'Status']],
    body: rows,
    statusColIndex: 7,
    statusKeys,
    columnStyles: {
      0: { halign: 'center', cellWidth: 7 },
      1: { halign: 'left', cellWidth: 'auto' },
      2: { halign: 'right', cellWidth: 16 },
      3: { halign: 'right', cellWidth: 13 },
      4: { halign: 'right', cellWidth: 13 },
      5: { halign: 'right', cellWidth: 16, fontStyle: 'bold' },
      6: { halign: 'right', cellWidth: 13, fontStyle: 'bold' },
      7: { halign: 'center', cellWidth: 32 },
    },
  };
}

export function exportPdfReport(datasets, { reportTitle, periodText }) {
  const orderedKeys = ['OPS', 'EMS', 'PNR', 'SA'].filter((k) => Boolean(datasets[k]));
  if (!orderedKeys.length) {
    throw new Error('Belum ada data yang di-upload untuk diekspor ke PDF.');
  }

  const doc = new jsPDF({
    orientation: 'portrait',
    unit: 'mm',
    format: 'a4',
  });

  const marginX = 11;

  orderedKeys.forEach((key, sectionIdx) => {
    if (sectionIdx > 0) {
      doc.addPage();
    }

    const data = datasets[key];
    const startY = drawHeaderAndKpi(doc, data, { reportTitle, periodText });
    const tableCfg = buildTableConfig(data);
    const hasSummaryRow = Boolean(data.summary);

    autoTable(doc, {
      startY,
      margin: { left: marginX, right: marginX, bottom: 11 },
      head: tableCfg.head,
      body: tableCfg.body,
      theme: 'grid',
      styles: {
        font: 'helvetica',
        fontSize: 6.8,
        cellPadding: { top: 1.05, right: 1.8, bottom: 1.05, left: 1.8 },
        lineColor: [229, 231, 235],
        lineWidth: 0.18,
        textColor: [31, 41, 55],
        overflow: 'ellipsize',
        valign: 'middle',
      },
      headStyles: {
        fillColor: [24, 24, 27],
        textColor: [255, 255, 255],
        fontStyle: 'bold',
        fontSize: 6.8,
        cellPadding: { top: 1.6, right: 1.8, bottom: 1.6, left: 1.8 },
      },
      alternateRowStyles: {
        fillColor: [250, 250, 251],
      },
      columnStyles: tableCfg.columnStyles,
      didParseCell(hookData) {
        if (hookData.section !== 'body') return;

        // Highlight All Stores summary row (index 0)
        if (hasSummaryRow && hookData.row.index === 0) {
          hookData.cell.styles.fillColor = [243, 244, 246];
          hookData.cell.styles.fontStyle = 'bold';
          hookData.cell.styles.textColor = [17, 24, 39];
        }

        // Color status column
        if (hookData.column.index === tableCfg.statusColIndex) {
          const sk = tableCfg.statusKeys[hookData.row.index];
          const colors = getStatusColors(sk);
          hookData.cell.styles.fillColor = colors.fill;
          hookData.cell.styles.textColor = colors.text;
          hookData.cell.styles.fontStyle = 'bold';
          hookData.cell.styles.fontSize = 6.3;
        }
      },
    });
  });

  // Add subtle footer with page numbers across all pages
  const totalPages = doc.getNumberOfPages();
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const generatedLabel = `Dicetak ${new Intl.DateTimeFormat('id-ID', {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  }).format(new Date())}`;

  for (let p = 1; p <= totalPages; p++) {
    doc.setPage(p);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7);
    doc.setTextColor(156, 163, 175);
    doc.text(`${reportTitle}  ·  ${generatedLabel}`, marginX, pageHeight - 5.5);
    doc.text(`Halaman ${p} dari ${totalPages}`, pageWidth - marginX, pageHeight - 5.5, {
      align: 'right',
    });
  }

  const safeSlug = (periodText || 'Weekly')
    .replace(/[^a-zA-Z0-9\s-]/g, '')
    .trim()
    .replace(/\s+/g, '_');
  doc.save(`Digimap_Weekly_Report_Area_Dharma_Nentri_${safeSlug}.pdf`);
}
