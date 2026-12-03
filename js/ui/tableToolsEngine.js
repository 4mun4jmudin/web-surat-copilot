/**
 * tableToolsEngine.js - Mesin Pengeditan Tabel Penuh ala Microsoft Word (Word Pro & Lembar Kerja)
 *
 * Mendukung:
 * 1. Garis & Bingkai bebas: 6 preset tabel (Grid, SPPD, Kotak Luar, Horizontal, Header, Tanpa Garis),
 *    gaya garis (Solid, Putus-putus, Titik, Ganda), ketebalan (1–3px), warna garis, serta
 *    toggle garis per sisi sel terpilih (Atas/Bawah/Kiri/Kanan/Luar/Ganda Bawah/Hapus).
 * 2. Posisi, Lebar & Tata Letak Tabel: Rata Kiri/Tengah/Kanan, lebar 35%–100%, padding Rapat/Standar/Lega,
 *    pindah posisi Naik/Turun, dan duplikat tabel.
 * 3. Kolom & Baris Penuh: +Baris Atas/Bawah, −Baris, +Kolom Kiri/Kanan, −Kolom, Bagi Rata Kolom,
 *    AutoFit Isi, input tepat lebar kolom (%) & tinggi baris (cm).
 * 4. Gabung & Pecah Sel: Seleksi multi-sel (Drag mouse & Shift+Klik), Gabung Seleksi (1D/2D),
 *    Gabung Kanan, Gabung Bawah, Unmerge, serta Bagi 1 Sel menjadi 2 Kolom atau 2 Baris.
 * 5. Perataan Horizontal + Vertikal (Atas/Tengah/Bawah) & Warna Latar Sel (Shading).
 * 6. Builder Custom Tabel Combo dengan pemilih grid visual 10×8 & 9 template combo siap pakai.
 */

import { uiIcon } from './icons.js';
import { showToast } from './notification.js';
import { toggleFixedRibbonPopover, closeFixedRibbonPopover } from './workspaceShellHelper.js';

export const TABLE_BORDER_PRESETS = [
  { id: 'grid', label: 'Semua Garis (Grid)' },
  { id: 'sppd', label: 'Garis SPPD (Tanpa Samping)' },
  { id: 'box', label: 'Bingkai Luar Saja (Box)' },
  { id: 'horizontal', label: 'Garis Horizontal Saja' },
  { id: 'header-only', label: 'Garis Header & Bawah' },
  { id: 'none', label: 'Tanpa Garis (Layout Bebas)' }
];

export const TABLE_LINE_STYLES = [
  { id: 'solid', label: 'Garis Penuh (Solid)' },
  { id: 'dashed', label: 'Putus-putus (Dashed)' },
  { id: 'dotted', label: 'Titik-titik (Dotted)' },
  { id: 'double', label: 'Garis Ganda (Double)' }
];

export const TABLE_SHADE_SWATCHES = [
  { hex: '', label: 'Transparan' },
  { hex: '#F1F5F9', label: 'Abu Header' },
  { hex: '#F8FAFC', label: 'Abu Lembut' },
  { hex: '#EFF6FF', label: 'Biru Muda' },
  { hex: '#F0FDF4', label: 'Hijau Muda' },
  { hex: '#FEFCE8', label: 'Kuning Lembut' },
  { hex: '#FEF2F2', label: 'Merah Muda' },
  { hex: '#E2E8F0', label: 'Abu Gelap' }
];

export const TABLE_COMBO_TEMPLATES = [
  {
    id: 'grid',
    label: 'Grid Standar',
    desc: 'Tabel berbingkai penuh fleksibel sesuai pilihan baris & kolom',
    defaultRows: 4,
    defaultCols: 3,
    borderStyle: 'grid',
    headerShading: true
  },
  {
    id: 'staff',
    label: 'Daftar Pegawai / Peserta',
    desc: 'No | Nama | NIP / NUPTK | Jabatan (lebar proporsional)',
    defaultRows: 4,
    defaultCols: 4,
    borderStyle: 'grid',
    headerShading: false
  },
  {
    id: 'merged_header',
    label: 'Header Bertingkat (Merge)',
    desc: 'Header 2 baris dengan gabungan kolom & baris (seperti SPPD/Laporan)',
    defaultRows: 5,
    defaultCols: 6,
    borderStyle: 'grid',
    headerShading: true
  },
  {
    id: 'budget',
    label: 'Rincian Anggaran & Total',
    desc: 'No | Uraian | Vol | Satuan | Jumlah + baris TOTAL bergaris ganda',
    defaultRows: 5,
    defaultCols: 5,
    borderStyle: 'grid',
    headerShading: true
  },
  {
    id: 'schedule',
    label: 'Jadwal / Rundown Acara',
    desc: 'No | Hari/Tanggal | Waktu | Kegiatan | Tempat | PJ',
    defaultRows: 4,
    defaultCols: 6,
    borderStyle: 'grid',
    headerShading: true
  },
  {
    id: 'sppd',
    label: 'SPPD (2 Kolom Resmi)',
    desc: 'Garis horizontal & pembatas tengah tanpa garis samping kiri-kanan',
    defaultRows: 5,
    defaultCols: 2,
    borderStyle: 'sppd',
    headerShading: false
  },
  {
    id: 'layout_2col',
    label: 'Layout 2 Kolom Bebas',
    desc: 'Tanpa garis cetak (cocok untuk Catatan + TTD / 2 pejabat sejajar)',
    defaultRows: 2,
    defaultCols: 2,
    borderStyle: 'none',
    headerShading: false
  },
  {
    id: 'layout_3col',
    label: 'Layout 3 Kolom Bebas',
    desc: 'Tanpa garis cetak untuk 3 blok tanda tangan / ringkasan sejajar',
    defaultRows: 2,
    defaultCols: 3,
    borderStyle: 'none',
    headerShading: false
  },
  {
    id: 'identity',
    label: 'Biodata (Label : Nilai)',
    desc: 'Rincian identitas tanpa garis dengan titik dua lurus rapi',
    defaultRows: 4,
    defaultCols: 2,
    borderStyle: 'none',
    headerShading: false
  }
];

function escHtml(v = '') {
  return String(v ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export function normalizeHexColor(raw = '', fallback = '#000000') {
  const s = String(raw || '').trim();
  if (/^#[0-9a-fA-F]{6}$/.test(s)) return s.toUpperCase();
  if (/^#[0-9a-fA-F]{3}$/.test(s)) {
    return `#${s[1]}${s[1]}${s[2]}${s[2]}${s[3]}${s[3]}`.toUpperCase();
  }
  const rgb = s.match(/^rgb\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})\s*\)$/i);
  if (rgb) {
    const h = (n) => Math.max(0, Math.min(255, Number(n))).toString(16).padStart(2, '0');
    return `#${h(rgb[1])}${h(rgb[2])}${h(rgb[3])}`.toUpperCase();
  }
  return fallback;
}

function normalizePctSum(pctList = []) {
  if (!pctList.length) return [];
  const rounded = pctList.map(p => Math.max(3, Math.round(p * 10) / 10));
  const sum = rounded.reduce((a, b) => a + b, 0);
  if (sum <= 0) return rounded;
  const scaled = rounded.map(p => Math.round((p / sum) * 1000) / 10);
  const diff = Math.round((100 - scaled.reduce((a, b) => a + b, 0)) * 10) / 10;
  if (Math.abs(diff) > 0 && scaled.length > 0) {
    scaled[scaled.length - 1] = Math.max(3, Math.round((scaled[scaled.length - 1] + diff) * 10) / 10);
  }
  return scaled;
}

/**
 * Menghasilkan model blok tabel `DocumentModel` dari pilihan Custom Tabel Combo Builder.
 * Dapat langsung dipakai oleh Lembar Kerja (`wordCanvas.js`) maupun Word Pro (`smartWordCanvas.js`).
 */
export function buildCustomTableBlockModel({
  combo = 'grid',
  rows = 4,
  cols = 3,
  borderStyle = 'grid',
  borderLine = 'solid',
  borderWidthPx = 1,
  borderColor = '#000000',
  tableAlign = 'left',
  tableWidthPct = 100,
  cellPadding = 'normal',
  headerShading = true,
  headerBold = true
} = {}) {
  const nRows = Math.max(1, Math.min(30, parseInt(rows, 10) || 4));
  const nCols = Math.max(1, Math.min(12, parseInt(cols, 10) || 3));
  const commonProps = {
    borderStyle: borderStyle || 'grid',
    ...(borderLine && borderLine !== 'solid' ? { borderLine } : {}),
    ...(Number(borderWidthPx) > 0 && Number(borderWidthPx) !== 1 ? { borderWidthPx: Number(borderWidthPx) } : {}),
    ...(borderColor && borderColor.toUpperCase() !== '#000000' ? { borderColor: normalizeHexColor(borderColor) } : {}),
    ...(tableAlign && tableAlign !== 'left' ? { tableAlign } : {}),
    ...(Number(tableWidthPct) >= 30 && Number(tableWidthPct) < 100 ? { tableWidthPct: Number(tableWidthPct) } : {}),
    ...(cellPadding && cellPadding !== 'normal' ? { cellPadding } : {})
  };

  if (combo === 'identity') {
    return {
      type: 'identityTable',
      rows: Array.from({ length: nRows }, (_, i) => ({
        label: i === 0 ? 'Nama' : i === 1 ? 'Jabatan' : i === 2 ? 'Unit Kerja' : `Rincian ${i + 1}`,
        value: ': ........................................'
      }))
    };
  }

  if (combo === 'staff') {
    const bodyCount = Math.max(1, nRows - 1);
    return {
      type: 'table',
      ...commonProps,
      headerRow: true,
      headerShading,
      headerBold,
      colWidthsPct: [8, 38, 26, 28],
      rows: [
        {
          isHeader: true,
          cells: [
            { text: 'No', align: 'center', vAlign: 'center', bold: true },
            { text: 'Nama Lengkap', align: 'center', vAlign: 'center', bold: true },
            { text: 'NIP / NUPTK', align: 'center', vAlign: 'center', bold: true },
            { text: 'Jabatan / Keterangan', align: 'center', vAlign: 'center', bold: true }
          ]
        },
        ...Array.from({ length: bodyCount }, (_, i) => [
          { text: String(i + 1), align: 'center', vAlign: 'top' },
          { text: '...', align: 'left', vAlign: 'top' },
          { text: '-', align: 'center', vAlign: 'top' },
          { text: 'Guru', align: 'left', vAlign: 'top' }
        ])
      ]
    };
  }

  if (combo === 'merged_header') {
    const bodyCount = Math.max(1, nRows - 2);
    return {
      type: 'table',
      ...commonProps,
      headerRow: true,
      headerShading,
      headerBold,
      colWidthsPct: [8, 30, 15, 15, 16, 16],
      rows: [
        {
          isHeader: true,
          cells: [
            { text: 'No', rowspan: 2, align: 'center', vAlign: 'center', bold: true },
            { text: 'Uraian / Instansi Tujuan', rowspan: 2, align: 'center', vAlign: 'center', bold: true },
            { text: 'Berangkat / Datang', colspan: 2, align: 'center', vAlign: 'center', bold: true },
            { text: 'Kembali / Selesai', colspan: 2, align: 'center', vAlign: 'center', bold: true }
          ]
        },
        {
          isHeader: true,
          cells: [
            { text: 'Tanggal', align: 'center', vAlign: 'center', bold: true },
            { text: 'Paraf', align: 'center', vAlign: 'center', bold: true },
            { text: 'Tanggal', align: 'center', vAlign: 'center', bold: true },
            { text: 'Paraf', align: 'center', vAlign: 'center', bold: true }
          ]
        },
        ...Array.from({ length: bodyCount }, (_, i) => [
          { text: String(i + 1), align: 'center', vAlign: 'center' },
          { text: '...', align: 'left', vAlign: 'top' },
          { text: '...', align: 'center', vAlign: 'top' },
          { text: '', align: 'center', vAlign: 'top' },
          { text: '...', align: 'center', vAlign: 'top' },
          { text: '', align: 'center', vAlign: 'top' }
        ])
      ]
    };
  }

  if (combo === 'budget') {
    const bodyCount = Math.max(1, nRows - 2);
    return {
      type: 'table',
      ...commonProps,
      headerRow: true,
      headerShading,
      headerBold,
      colWidthsPct: [8, 40, 12, 18, 22],
      rows: [
        {
          isHeader: true,
          cells: [
            { text: 'No', align: 'center', vAlign: 'center', bold: true },
            { text: 'Uraian Kebutuhan / Biaya', align: 'center', vAlign: 'center', bold: true },
            { text: 'Vol', align: 'center', vAlign: 'center', bold: true },
            { text: 'Harga Satuan', align: 'center', vAlign: 'center', bold: true },
            { text: 'Jumlah (Rp)', align: 'center', vAlign: 'center', bold: true }
          ]
        },
        ...Array.from({ length: bodyCount }, (_, i) => [
          { text: String(i + 1), align: 'center' },
          { text: `Item kegiatan ${i + 1}`, align: 'left' },
          { text: '1', align: 'center' },
          { text: 'Rp 0', align: 'right' },
          { text: 'Rp 0', align: 'right' }
        ]),
        [
          {
            text: 'JUMLAH TOTAL',
            colspan: 4,
            align: 'right',
            bold: true,
            shade: '#F1F5F9',
            borders: { bottom: '3px double #000000' }
          },
          {
            text: 'Rp 0',
            align: 'right',
            bold: true,
            shade: '#F1F5F9',
            borders: { bottom: '3px double #000000' }
          }
        ]
      ]
    };
  }

  if (combo === 'schedule') {
    const bodyCount = Math.max(1, nRows - 1);
    return {
      type: 'table',
      ...commonProps,
      headerRow: true,
      headerShading,
      headerBold,
      colWidthsPct: [7, 18, 15, 28, 18, 14],
      rows: [
        {
          isHeader: true,
          cells: [
            { text: 'No', align: 'center', vAlign: 'center', bold: true },
            { text: 'Hari / Tanggal', align: 'center', vAlign: 'center', bold: true },
            { text: 'Waktu', align: 'center', vAlign: 'center', bold: true },
            { text: 'Agenda / Kegiatan', align: 'center', vAlign: 'center', bold: true },
            { text: 'Tempat', align: 'center', vAlign: 'center', bold: true },
            { text: 'PJ', align: 'center', vAlign: 'center', bold: true }
          ]
        },
        ...Array.from({ length: bodyCount }, (_, i) => [
          { text: String(i + 1), align: 'center' },
          { text: '...', align: 'left' },
          { text: '08.00 - 10.00', align: 'center' },
          { text: '...', align: 'left' },
          { text: 'Aula Sekolah', align: 'left' },
          { text: 'Panitia', align: 'center' }
        ])
      ]
    };
  }

  if (combo === 'sppd') {
    return {
      type: 'table',
      ...commonProps,
      borderStyle: commonProps.borderStyle || 'sppd',
      headerRow: false,
      headerShading: false,
      headerBold: false,
      colWidthsPct: [46, 54],
      rows: Array.from({ length: nRows }, (_, i) => [
        { text: `${i + 1}.  Uraian poin SPPD` },
        { text: 'Isi rincian...' }
      ])
    };
  }

  if (combo === 'layout_2col' || combo === 'layout_3col') {
    const cCount = combo === 'layout_3col' ? 3 : 2;
    const widths = cCount === 3 ? [33.3, 33.4, 33.3] : [50, 50];
    return {
      type: 'table',
      ...commonProps,
      borderStyle: 'none',
      headerRow: false,
      headerShading: false,
      headerBold: false,
      colWidthsPct: widths,
      rows: Array.from({ length: nRows }, (_, r) =>
        Array.from({ length: cCount }, (_, c) => ({
          text: r === 0 ? `Kolom ${c + 1}` : 'Isi teks...',
          align: cCount === 3 ? 'center' : 'left'
        }))
      )
    };
  }

  // Default: Grid Standar sesuai ukuran rows × cols pilihan pengguna
  const colWidthsPct = normalizePctSum(Array.from({ length: nCols }, () => 100 / nCols));
  const bodyCount = Math.max(1, nRows - 1);
  return {
    type: 'table',
    ...commonProps,
    headerRow: nRows > 1,
    headerShading,
    headerBold,
    colWidthsPct,
    rows: [
      ...(nRows > 1 ? [{
        isHeader: true,
        cells: Array.from({ length: nCols }, (_, c) => ({
          text: c === 0 && nCols >= 3 ? 'No' : `Kolom ${c + 1}`,
          align: 'center',
          vAlign: 'center',
          bold: headerBold
        }))
      }] : []),
      ...Array.from({ length: nRows > 1 ? bodyCount : 1 }, (_, r) =>
        Array.from({ length: nCols }, (_, c) => ({
          text: c === 0 && nCols >= 3 && nRows > 1 ? String(r + 1) : '',
          align: c === 0 && nCols >= 3 && nRows > 1 ? 'center' : 'left'
        }))
      )
    ]
  };
}

// =========================================================================
// LOGICAL GRID & CELL MUTATIONS (BEKERJA IDENTIK DI WORD PRO & LEMBAR KERJA)
// =========================================================================

export function buildLogicalTableGrid(tableEl) {
  const trList = [...tableEl.querySelectorAll('tr')];
  const occ = [];
  const cellMap = new Map();
  let totalCols = 0;

  trList.forEach((tr, r) => {
    occ[r] = occ[r] || [];
    let c = 0;
    const cells = [...tr.children].filter(
      el => (el.tagName === 'TD' || el.tagName === 'TH') && !el.classList.contains('id-row-action-cell')
    );
    for (const cell of cells) {
      while (occ[r][c]) c++;
      const cs = Math.max(1, parseInt(cell.getAttribute('colspan') || '1', 10) || 1);
      const rs = Math.max(1, parseInt(cell.getAttribute('rowspan') || '1', 10) || 1);
      const info = { cell, tr, startR: r, startC: c, colspan: cs, rowspan: rs };
      cellMap.set(cell, info);
      for (let dr = 0; dr < rs; dr++) {
        occ[r + dr] = occ[r + dr] || [];
        for (let dc = 0; dc < cs; dc++) {
          occ[r + dr][c + dc] = info;
        }
      }
      c += cs;
      totalCols = Math.max(totalCols, c);
    }
  });
  return { trList, occ, totalCols, cellMap };
}

export function readTableColWidthsPct(tableEl, expectedCols = 0) {
  const raw = (tableEl.getAttribute('data-col-widths') || '').trim();
  if (raw) {
    const nums = raw.split(',').map(n => parseFloat(n)).filter(n => Number.isFinite(n) && n > 0);
    if (!expectedCols || nums.length === expectedCols) return normalizePctSum(nums);
  }
  const cols = [...tableEl.querySelectorAll(':scope > colgroup > col')].filter(c => !c.classList.contains('id-action-col'));
  if (cols.length > 0 && (!expectedCols || cols.length === expectedCols)) {
    const nums = cols.map(c => parseFloat(c.style?.width || '0')).filter(n => Number.isFinite(n) && n > 0);
    if (nums.length === cols.length) return normalizePctSum(nums);
  }
  const count = expectedCols || buildLogicalTableGrid(tableEl).totalCols || 1;
  return normalizePctSum(Array.from({ length: count }, () => 100 / count));
}

export function writeTableColWidthsPct(tableEl, widthsPct = []) {
  if (!tableEl || !Array.isArray(widthsPct) || widthsPct.length === 0) return;
  const clean = normalizePctSum(widthsPct);
  const hasActionCol = Boolean(tableEl.querySelector('.id-row-action-cell'));
  tableEl.setAttribute('data-col-widths', clean.join(','));
  let colgroup = [...tableEl.children].find(ch => ch.tagName === 'COLGROUP');
  if (!colgroup) {
    colgroup = document.createElement('colgroup');
    tableEl.insertBefore(colgroup, tableEl.firstChild);
  }
  const colsHtml = clean.map(w => `<col style="width: ${w}%;">`).join('');
  colgroup.innerHTML = hasActionCol ? `${colsHtml}<col class="id-action-col" style="width: 38px;">` : colsHtml;
}

function createEmptyCell(tag, makeEditable = false) {
  const el = document.createElement(tag);
  if (makeEditable) {
    el.contentEditable = 'true';
    el.spellcheck = false;
  } else {
    el.innerHTML = '<br>';
  }
  return el;
}

export function insertRowRelative(tableEl, trEl, position = 'below', { makeCellsEditable = false } = {}) {
  if (!tableEl || !trEl) return null;
  const { trList, occ, totalCols } = buildLogicalTableGrid(tableEl);
  const rIdx = trList.indexOf(trEl);
  if (rIdx < 0) return null;

  const boundaryTop = position === 'above' ? rIdx - 1 : rIdx;
  const spannedCols = new Set();
  if (boundaryTop >= 0 && occ[boundaryTop] && occ[boundaryTop + 1]) {
    for (let c = 0; c < totalCols; c++) {
      const upper = occ[boundaryTop][c];
      if (upper && upper.startR + upper.rowspan - 1 > boundaryTop) {
        if (!spannedCols.has(c)) {
          upper.cell.setAttribute('rowspan', String(upper.rowspan + 1));
          for (let dc = 0; dc < upper.colspan; dc++) spannedCols.add(upper.startC + dc);
        }
      }
    }
  }

  const useHeaderTag = Boolean(trEl.closest('thead')) && !(position === 'below' && !trEl.nextElementSibling && tableEl.querySelector('tbody'));
  const cellTag = useHeaderTag ? 'th' : 'td';
  const neededCols = Math.max(1, totalCols - spannedCols.size);
  const newTr = document.createElement('tr');
  if (useHeaderTag) newTr.setAttribute('data-header', 'true');
  for (let i = 0; i < neededCols; i++) {
    newTr.appendChild(createEmptyCell(cellTag, makeCellsEditable));
  }

  if (position === 'above') {
    trEl.parentElement.insertBefore(newTr, trEl);
  } else if (trEl.closest('thead') && !trEl.nextElementSibling && tableEl.querySelector('tbody')) {
    const tbody = tableEl.querySelector('tbody');
    tbody.insertBefore(newTr, tbody.firstChild);
  } else {
    trEl.parentElement.insertBefore(newTr, trEl.nextSibling);
  }
  return newTr;
}

export function deleteRowAt(tableEl, trEl) {
  if (!tableEl || !trEl) return { deletedTable: false };
  const { trList, occ, totalCols } = buildLogicalTableGrid(tableEl);
  const rIdx = trList.indexOf(trEl);
  if (rIdx < 0) return { deletedTable: false };

  if (trList.length <= 1) {
    return { deletedTable: true };
  }

  const handled = new Set();
  for (let c = 0; c < totalCols; c++) {
    const slot = occ[rIdx]?.[c];
    if (!slot || handled.has(slot.cell)) continue;
    handled.add(slot.cell);
    if (slot.startR < rIdx) {
      const nextRs = slot.rowspan - 1;
      if (nextRs <= 1) slot.cell.removeAttribute('rowspan');
      else slot.cell.setAttribute('rowspan', String(nextRs));
    } else if (slot.startR === rIdx && slot.rowspan > 1 && trList[rIdx + 1]) {
      const nextTr = trList[rIdx + 1];
      const nextRs = slot.rowspan - 1;
      if (nextRs <= 1) slot.cell.removeAttribute('rowspan');
      else slot.cell.setAttribute('rowspan', String(nextRs));
      let anchorAfter = null;
      for (let k = slot.startC + slot.colspan; k < totalCols; k++) {
        const cand = occ[rIdx + 1]?.[k];
        if (cand && cand.startR === rIdx + 1) {
          anchorAfter = cand.cell;
          break;
        }
      }
      nextTr.insertBefore(slot.cell, anchorAfter);
    }
  }
  trEl.remove();
  return { deletedTable: false };
}

export function insertColRelative(tableEl, cellEl, side = 'right', { makeCellsEditable = false } = {}) {
  if (!tableEl || !cellEl) return false;
  const { trList, occ, totalCols, cellMap } = buildLogicalTableGrid(tableEl);
  const info = cellMap.get(cellEl);
  if (!info) return false;

  const insertAtCol = side === 'left' ? info.startC : info.startC + info.colspan;
  const handledSpan = new Set();

  trList.forEach((tr, r) => {
    // Jika ada sel yang membentang melewati batas sisip, perlebar colspan-nya
    if (insertAtCol > 0 && insertAtCol < totalCols) {
      const prevSlot = occ[r]?.[insertAtCol - 1];
      const curSlot = occ[r]?.[insertAtCol];
      if (prevSlot && curSlot && prevSlot.cell === curSlot.cell) {
        if (!handledSpan.has(prevSlot.cell)) {
          handledSpan.add(prevSlot.cell);
          prevSlot.cell.setAttribute('colspan', String(prevSlot.colspan + 1));
        }
        return;
      }
    }

    const tag = (tr.closest('thead') || tr.dataset.header === 'true' || Boolean(tr.querySelector('th'))) ? 'th' : 'td';
    const newCell = createEmptyCell(tag, makeCellsEditable);
    let nextAnchor = null;
    for (let k = insertAtCol; k < totalCols; k++) {
      const cand = occ[r]?.[k];
      if (cand && cand.startR === r) {
        nextAnchor = cand.cell;
        break;
      }
    }
    tr.insertBefore(newCell, nextAnchor);
  });

  const curWidths = readTableColWidthsPct(tableEl, totalCols);
  const newColW = Math.max(8, Math.round((100 / (totalCols + 1)) * 10) / 10);
  const nextWidths = [...curWidths];
  nextWidths.splice(Math.min(insertAtCol, nextWidths.length), 0, newColW);
  writeTableColWidthsPct(tableEl, nextWidths);
  return true;
}

export function deleteColAt(tableEl, cellEl) {
  if (!tableEl || !cellEl) return { deletedTable: false };
  const { trList, occ, totalCols, cellMap } = buildLogicalTableGrid(tableEl);
  if (totalCols <= 1) return { deletedTable: true };
  const info = cellMap.get(cellEl);
  if (!info) return { deletedTable: false };

  const targetCol = info.startC;
  const curWidths = readTableColWidthsPct(tableEl, totalCols);
  const handled = new Set();
  trList.forEach((_, r) => {
    const slot = occ[r]?.[targetCol];
    if (!slot || handled.has(slot.cell)) return;
    handled.add(slot.cell);
    if (slot.colspan > 1) {
      const nextCs = slot.colspan - 1;
      if (nextCs <= 1) slot.cell.removeAttribute('colspan');
      else slot.cell.setAttribute('colspan', String(nextCs));
    } else {
      slot.cell.remove();
    }
  });

  curWidths.splice(targetCol, 1);
  if (curWidths.length > 0) writeTableColWidthsPct(tableEl, curWidths);
  return { deletedTable: false };
}

export function mergeCellRange(tableEl, targetCells) {
  if (!tableEl || !Array.isArray(targetCells) || targetCells.length < 2) return null;
  const { occ, cellMap } = buildLogicalTableGrid(tableEl);
  const infos = targetCells.map(c => cellMap.get(c)).filter(Boolean);
  if (infos.length < 2) return null;

  let minR = Math.min(...infos.map(i => i.startR));
  let maxR = Math.max(...infos.map(i => i.startR + i.rowspan - 1));
  let minC = Math.min(...infos.map(i => i.startC));
  let maxC = Math.max(...infos.map(i => i.startC + i.colspan - 1));

  let expanded = true;
  let guard = 0;
  while (expanded && guard < 20) {
    expanded = false;
    guard++;
    for (let r = minR; r <= maxR; r++) {
      for (let c = minC; c <= maxC; c++) {
        const s = occ[r]?.[c];
        if (!s) continue;
        if (s.startR < minR) { minR = s.startR; expanded = true; }
        if (s.startR + s.rowspan - 1 > maxR) { maxR = s.startR + s.rowspan - 1; expanded = true; }
        if (s.startC < minC) { minC = s.startC; expanded = true; }
        if (s.startC + s.colspan - 1 > maxC) { maxC = s.startC + s.colspan - 1; expanded = true; }
      }
    }
  }

  const uniqueCells = [];
  const seen = new Set();
  for (let r = minR; r <= maxR; r++) {
    for (let c = minC; c <= maxC; c++) {
      const s = occ[r]?.[c];
      if (s && !seen.has(s.cell)) {
        seen.add(s.cell);
        uniqueCells.push(s.cell);
      }
    }
  }
  if (uniqueCells.length < 2) return null;

  const anchor = uniqueCells[0];
  const parts = [];
  uniqueCells.forEach((cell) => {
    const txt = (cell.innerText || cell.textContent || '').trim();
    if (txt) parts.push(cell.innerHTML.replace(/<br>\s*$/i, ''));
  });
  if (parts.length > 0) anchor.innerHTML = parts.join('<br>');
  uniqueCells.slice(1).forEach(c => c.remove());

  const cs = maxC - minC + 1;
  const rs = maxR - minR + 1;
  if (cs > 1) anchor.setAttribute('colspan', String(cs));
  else anchor.removeAttribute('colspan');
  if (rs > 1) anchor.setAttribute('rowspan', String(rs));
  else anchor.removeAttribute('rowspan');

  return anchor;
}

export function unmergeCell(tableEl, cellEl, { makeCellsEditable = false } = {}) {
  if (!tableEl || !cellEl) return false;
  const { trList, occ, totalCols, cellMap } = buildLogicalTableGrid(tableEl);
  const info = cellMap.get(cellEl);
  if (!info || (info.colspan <= 1 && info.rowspan <= 1)) return false;

  const { startR, startC, colspan, rowspan } = info;
  cellEl.removeAttribute('colspan');
  cellEl.removeAttribute('rowspan');

  for (let r = startR; r < startR + rowspan; r++) {
    const tr = trList[r];
    if (!tr) continue;
    const tag = (tr.closest('thead') || tr.dataset.header === 'true') ? 'th' : 'td';
    const countNeeded = r === startR ? colspan - 1 : colspan;
    let anchorAfter = null;
    for (let k = startC + colspan; k < totalCols; k++) {
      const cand = occ[r]?.[k];
      if (cand && cand.startR === r) {
        anchorAfter = cand.cell;
        break;
      }
    }
    for (let n = 0; n < countNeeded; n++) {
      tr.insertBefore(createEmptyCell(tag, makeCellsEditable), anchorAfter);
    }
  }
  return true;
}

/**
 * Memecah 1 sel menjadi 2 kolom ('cols') atau 2 baris ('rows') ala MS Word "Split Cells".
 */
export function splitCell(tableEl, cellEl, direction = 'cols', { makeCellsEditable = false } = {}) {
  if (!tableEl || !cellEl) return false;
  const { trList, occ, totalCols, cellMap } = buildLogicalTableGrid(tableEl);
  const info = cellMap.get(cellEl);
  if (!info) return false;

  if (direction === 'cols') {
    // Jika sel sudah punya colspan > 1, cukup pecah sebagian colspan-nya
    if (info.colspan > 1) {
      const leftCs = Math.floor(info.colspan / 2);
      const rightCs = info.colspan - leftCs;
      if (leftCs <= 1) cellEl.removeAttribute('colspan');
      else cellEl.setAttribute('colspan', String(leftCs));
      const newCell = createEmptyCell(cellEl.tagName.toLowerCase(), makeCellsEditable);
      if (rightCs > 1) newCell.setAttribute('colspan', String(rightCs));
      if (info.rowspan > 1) newCell.setAttribute('rowspan', String(info.rowspan));
      cellEl.insertAdjacentElement('afterend', newCell);
      return true;
    }

    // Sel 1-kolom: pecah jadi 2 kolom & naikkan colspan seluruh baris lain pada kolom ini!
    const targetCol = info.startC;
    const curWidths = readTableColWidthsPct(tableEl, totalCols);
    const handled = new Set([cellEl]);

    trList.forEach((_, r) => {
      const slot = occ[r]?.[targetCol];
      if (!slot || handled.has(slot.cell)) return;
      handled.add(slot.cell);
      slot.cell.setAttribute('colspan', String(slot.colspan + 1));
    });

    const newCell = createEmptyCell(cellEl.tagName.toLowerCase(), makeCellsEditable);
    if (info.rowspan > 1) newCell.setAttribute('rowspan', String(info.rowspan));
    cellEl.insertAdjacentElement('afterend', newCell);

    const splitW = (curWidths[targetCol] || 20) / 2;
    curWidths.splice(targetCol, 1, splitW, splitW);
    writeTableColWidthsPct(tableEl, curWidths);
    return true;
  }

  // direction === 'rows'
  if (info.rowspan > 1) {
    const topRs = Math.floor(info.rowspan / 2);
    const botRs = info.rowspan - topRs;
    if (topRs <= 1) cellEl.removeAttribute('rowspan');
    else cellEl.setAttribute('rowspan', String(topRs));
    const targetTr = trList[info.startR + topRs];
    if (!targetTr) return false;
    const newCell = createEmptyCell(cellEl.tagName.toLowerCase(), makeCellsEditable);
    if (info.colspan > 1) newCell.setAttribute('colspan', String(info.colspan));
    if (botRs > 1) newCell.setAttribute('rowspan', String(botRs));
    let anchorAfter = null;
    for (let k = info.startC + info.colspan; k < totalCols; k++) {
      const cand = occ[info.startR + topRs]?.[k];
      if (cand && cand.startR === info.startR + topRs) {
        anchorAfter = cand.cell;
        break;
      }
    }
    targetTr.insertBefore(newCell, anchorAfter);
    return true;
  }

  // Sel 1-baris: sisipkan sub-baris tepat di bawah & naikkan rowspan sel sejawat pada baris ini
  const targetRow = info.startR;
  const handled = new Set([cellEl]);
  for (let c = 0; c < totalCols; c++) {
    const slot = occ[targetRow]?.[c];
    if (!slot || handled.has(slot.cell)) continue;
    handled.add(slot.cell);
    slot.cell.setAttribute('rowspan', String(slot.rowspan + 1));
  }
  const newTr = document.createElement('tr');
  const newCell = createEmptyCell(cellEl.tagName.toLowerCase(), makeCellsEditable);
  if (info.colspan > 1) newCell.setAttribute('colspan', String(info.colspan));
  newTr.appendChild(newCell);
  info.tr.insertAdjacentElement('afterend', newTr);
  return true;
}

export function distributeColumnsEvenly(tableEl) {
  if (!tableEl) return false;
  const { totalCols } = buildLogicalTableGrid(tableEl);
  if (totalCols < 1) return false;
  const even = Array.from({ length: totalCols }, () => 100 / totalCols);
  writeTableColWidthsPct(tableEl, even);
  return true;
}

export function autoFitTableColumns(tableEl) {
  if (!tableEl) return false;
  const { occ, totalCols } = buildLogicalTableGrid(tableEl);
  if (totalCols < 1) return false;
  const scores = Array.from({ length: totalCols }, () => 4);
  for (let r = 0; r < occ.length; r++) {
    for (let c = 0; c < totalCols; c++) {
      const slot = occ[r]?.[c];
      if (!slot || slot.colspan > 1) continue;
      const txt = (slot.cell.innerText || slot.cell.textContent || '').replace(/\s+/g, ' ').trim();
      const longestWord = txt.split(' ').reduce((m, w) => Math.max(m, w.length), 0);
      const weight = Math.min(48, Math.max(longestWord + 2, Math.sqrt(txt.length) * 3.2));
      scores[c] = Math.max(scores[c], weight);
    }
  }
  const sum = scores.reduce((a, b) => a + b, 0) || totalCols;
  const pcts = scores.map(s => Math.max(7, (s / sum) * 100));
  writeTableColWidthsPct(tableEl, pcts);
  return true;
}

export function setActiveColumnWidthPct(tableEl, cellEl, targetPct) {
  if (!tableEl || !cellEl) return false;
  const { totalCols, cellMap } = buildLogicalTableGrid(tableEl);
  const info = cellMap.get(cellEl);
  if (!info || totalCols < 2) return false;
  const pct = Math.max(5, Math.min(90, Number(targetPct) || 20));
  const widths = readTableColWidthsPct(tableEl, totalCols);
  const colIdx = info.startC;
  const oldVal = widths[colIdx] || (100 / totalCols);
  const restOld = Math.max(1, 100 - oldVal);
  const restNew = Math.max(5, 100 - pct);
  const next = widths.map((w, i) => (i === colIdx ? pct : Math.max(4, (w / restOld) * restNew)));
  writeTableColWidthsPct(tableEl, next);
  return true;
}

export function setRowMinHeightCm(trEl, cm) {
  if (!trEl) return;
  const val = Number(cm) || 0;
  if (val > 0) {
    const clean = Math.max(0.5, Math.min(18, Math.round(val * 10) / 10));
    trEl.setAttribute('data-min-height', String(clean));
    trEl.style.height = `${clean}cm`;
  } else {
    trEl.removeAttribute('data-min-height');
    trEl.style.height = '';
  }
}

// =========================================================================
// GAYA GARIS, BINGKAI PER-SEL, POSISI, LEBAR, PADDING & WARNA SEL
// =========================================================================

const SMART_BORDER_CLASSES = ['smart-table-sppd', 'smart-table-none', 'smart-table-box', 'smart-table-horizontal', 'smart-table-header-only'];
const WORD_BORDER_CLASSES = ['grid-border-sppd', 'grid-border-none', 'grid-border-box', 'grid-border-horizontal', 'grid-border-header-only'];

export function applyTableBorderStyle(tableEl, {
  borderStyle,
  borderLine,
  borderWidthPx,
  borderColor
} = {}, { editorMode = 'smart' } = {}) {
  if (!tableEl) return;
  const isWord = editorMode === 'word' || tableEl.classList.contains('word-custom-grid-table');

  if (borderStyle !== undefined) {
    const cleanStyle = ['grid', 'sppd', 'box', 'horizontal', 'header-only', 'none'].includes(borderStyle) ? borderStyle : 'grid';
    tableEl.classList.remove(...SMART_BORDER_CLASSES, ...WORD_BORDER_CLASSES);
    if (isWord) {
      tableEl.classList.add('word-custom-grid-table');
      if (cleanStyle !== 'grid') tableEl.classList.add(`grid-border-${cleanStyle}`);
    } else {
      tableEl.classList.add('smart-word-table');
      if (cleanStyle !== 'grid') tableEl.classList.add(`smart-table-${cleanStyle}`);
    }
    if (cleanStyle === 'grid') tableEl.removeAttribute('data-border-style');
    else tableEl.setAttribute('data-border-style', cleanStyle);
  }

  if (borderLine !== undefined) {
    const line = ['solid', 'dashed', 'dotted', 'double'].includes(borderLine) ? borderLine : 'solid';
    tableEl.style.setProperty('--tbl-bs', line);
    if (line === 'solid') tableEl.removeAttribute('data-border-line');
    else tableEl.setAttribute('data-border-line', line);
  }

  if (borderWidthPx !== undefined) {
    const bw = Math.max(0.5, Math.min(4, Number(borderWidthPx) || 1));
    tableEl.style.setProperty('--tbl-bw', `${bw}px`);
    if (bw === 1) tableEl.removeAttribute('data-border-width');
    else tableEl.setAttribute('data-border-width', String(bw));
  }

  if (borderColor !== undefined) {
    const bc = normalizeHexColor(borderColor, '#000000');
    tableEl.style.setProperty('--tbl-bc', bc);
    if (bc === '#000000') tableEl.removeAttribute('data-border-color');
    else tableEl.setAttribute('data-border-color', bc);
  }
}

export function readCellBordersMap(cellEl) {
  const raw = cellEl?.getAttribute?.('data-cell-borders') || '';
  if (!raw) return {};
  try {
    const parsed = JSON.parse(raw);
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

function writeCellBordersMap(cellEl, map) {
  const clean = {};
  for (const side of ['top', 'bottom', 'left', 'right']) {
    const val = map?.[side];
    const cssProp = `border${side[0].toUpperCase()}${side.slice(1)}`;
    if (val) {
      clean[side] = val;
      cellEl.style[cssProp] = val;
    } else {
      cellEl.style[cssProp] = '';
    }
  }
  if (Object.keys(clean).length > 0) {
    cellEl.setAttribute('data-cell-borders', JSON.stringify(clean));
  } else {
    cellEl.removeAttribute('data-cell-borders');
  }
}

export function applyCellBorderSide(tableEl, targetCells = [], sideMode = 'all', {
  borderLine,
  borderWidthPx,
  borderColor
} = {}) {
  const cells = Array.isArray(targetCells) ? targetCells.filter(Boolean) : [];
  if (!tableEl || cells.length === 0) return;

  const line = borderLine || tableEl.getAttribute('data-border-line') || 'solid';
  const bw = Math.max(0.5, Math.min(4, Number(borderWidthPx || tableEl.getAttribute('data-border-width') || 1)));
  const color = normalizeHexColor(borderColor || tableEl.getAttribute('data-border-color') || '#000000', '#000000');
  const spec = `${bw}px ${line} ${color}`;

  if (sideMode === 'reset') {
    cells.forEach(c => writeCellBordersMap(c, {}));
    return;
  }

  if (sideMode === 'none') {
    cells.forEach(c => writeCellBordersMap(c, { top: 'none', bottom: 'none', left: 'none', right: 'none' }));
    return;
  }

  if (sideMode === 'all') {
    cells.forEach(c => writeCellBordersMap(c, { top: spec, bottom: spec, left: spec, right: spec }));
    return;
  }

  if (sideMode === 'double-bottom') {
    const dbl = `${Math.max(3, bw * 2)}px double ${color}`;
    cells.forEach(c => {
      const m = readCellBordersMap(c);
      m.bottom = dbl;
      writeCellBordersMap(c, m);
    });
    return;
  }

  if (sideMode === 'outer') {
    const { cellMap } = buildLogicalTableGrid(tableEl);
    const infos = cells.map(c => cellMap.get(c)).filter(Boolean);
    if (infos.length === 0) return;
    const minR = Math.min(...infos.map(i => i.startR));
    const maxR = Math.max(...infos.map(i => i.startR + i.rowspan - 1));
    const minC = Math.min(...infos.map(i => i.startC));
    const maxC = Math.max(...infos.map(i => i.startC + i.colspan - 1));
    infos.forEach(info => {
      const m = readCellBordersMap(info.cell);
      if (info.startR === minR) m.top = spec;
      if (info.startR + info.rowspan - 1 === maxR) m.bottom = spec;
      if (info.startC === minC) m.left = spec;
      if (info.startC + info.colspan - 1 === maxC) m.right = spec;
      writeCellBordersMap(info.cell, m);
    });
    return;
  }

  if (['top', 'bottom', 'left', 'right'].includes(sideMode)) {
    // Toggle: jika semua sel sudah memiliki sisi ini (bukan 'none'), hilangkan ('none'); sebaliknya terapkan spec
    const allHasSide = cells.every(c => {
      const m = readCellBordersMap(c);
      return m[sideMode] && m[sideMode] !== 'none';
    });
    const nextVal = allHasSide ? 'none' : spec;
    cells.forEach(c => {
      const m = readCellBordersMap(c);
      m[sideMode] = nextVal;
      writeCellBordersMap(c, m);
    });
  }
}

export function applyTableLayoutProps(tableEl, { align, widthPct, cellPadding } = {}) {
  if (!tableEl) return;
  if (align !== undefined) {
    const cleanAlign = ['left', 'center', 'right'].includes(align) ? align : 'left';
    if (cleanAlign === 'left') tableEl.removeAttribute('data-table-align');
    else tableEl.setAttribute('data-table-align', cleanAlign);
  }
  if (widthPct !== undefined) {
    const w = Math.max(30, Math.min(100, Math.round(Number(widthPct) || 100)));
    if (w >= 100) {
      tableEl.removeAttribute('data-table-width-pct');
      tableEl.style.width = '100%';
    } else {
      tableEl.setAttribute('data-table-width-pct', String(w));
      tableEl.style.width = `${w}%`;
    }
  }
  if (cellPadding !== undefined) {
    const pad = ['compact', 'normal', 'relaxed'].includes(cellPadding) ? cellPadding : 'normal';
    if (pad === 'normal') tableEl.removeAttribute('data-cell-padding');
    else tableEl.setAttribute('data-cell-padding', pad);
  }
}

export function applyCellStyleProps(cells = [], { align, vAlign, shade } = {}) {
  const list = Array.isArray(cells) ? cells.filter(Boolean) : [];
  if (list.length === 0) return;

  list.forEach(c => {
    if (align !== undefined) {
      const cssAl = align === 'both' ? 'justify' : align;
      c.style.textAlign = cssAl;
      c.querySelectorAll('p').forEach(p => { p.style.textAlign = cssAl; });
    }
    if (vAlign !== undefined) {
      const cssVa = vAlign === 'center' ? 'middle' : vAlign;
      c.style.verticalAlign = cssVa;
      c.setAttribute('data-v-align', vAlign === 'middle' ? 'center' : vAlign);
    }
    if (shade !== undefined) {
      if (!shade) {
        c.style.backgroundColor = '';
        c.removeAttribute('data-cell-shade');
      } else {
        const hex = normalizeHexColor(shade, '#F1F5F9');
        c.style.backgroundColor = hex;
        c.setAttribute('data-cell-shade', hex);
      }
    }
  });
}

export function moveTableSibling(unitEl, direction = 'up') {
  if (!unitEl || !unitEl.parentElement) return false;
  if (direction === 'up') {
    const prev = unitEl.previousElementSibling;
    if (!prev) return false;
    unitEl.parentElement.insertBefore(unitEl, prev);
    return true;
  }
  const next = unitEl.nextElementSibling;
  if (!next) return false;
  unitEl.parentElement.insertBefore(next, unitEl);
  return true;
}

export function duplicateTableUnit(unitEl) {
  if (!unitEl || !unitEl.parentElement) return null;
  const clone = unitEl.cloneNode(true);
  clone.removeAttribute('id');
  clone.querySelectorAll('.smart-cell-selected, .word-cell-selected, .word-table-whole-selected').forEach(el => {
    el.classList.remove('smart-cell-selected', 'word-cell-selected', 'word-table-whole-selected');
  });
  unitEl.insertAdjacentElement('afterend', clone);
  return clone;
}

// =========================================================================
// TOOLBAR KONTEKSTUAL ALAT TABEL TERPADU (WORD PRO & LEMBAR KERJA)
// =========================================================================

export function buildAdvancedTableContextBarHtml(prefix = 'sm') {
  const p = escHtml(prefix);
  const borderPresetsHtml = TABLE_BORDER_PRESETS.map(bp =>
    `<option value="${bp.id}">${escHtml(bp.label)}</option>`
  ).join('');
  const lineStyleOptsHtml = TABLE_LINE_STYLES.map(ls =>
    `<option value="${ls.id}">${escHtml(ls.label)}</option>`
  ).join('');
  const shadeSwatchesHtml = TABLE_SHADE_SWATCHES.map(sw => `
    <button type="button" class="ws-tbl-swatch" data-tbl-shade="${escHtml(sw.hex)}" title="${escHtml(sw.label)}"
      style="background:${sw.hex || 'linear-gradient(135deg,#fff 45%,#ef4444 48%,#ef4444 52%,#fff 55%)'};"></button>
  `).join('');

  return `
    <div class="smart-table-context-bar word-table-context-bar hidden no-print" id="${p}-table-context-bar" role="toolbar" aria-label="Alat Desain &amp; Tata Letak Tabel">
      <span class="smart-tbl-badge">${uiIcon('table', 12)} <span>Alat Tabel</span></span>

      <!-- Baris & Kolom -->
      <div class="smart-tbl-group">
        <button type="button" class="smart-tbl-btn" data-tbl-act="row-above" title="Sisipkan Baris di Atas">+ Baris ↑</button>
        <button type="button" class="smart-tbl-btn" data-tbl-act="row-below" title="Sisipkan Baris di Bawah">+ Baris ↓</button>
        <button type="button" class="smart-tbl-btn smart-tbl-btn-danger" data-tbl-act="row-del" title="Hapus Baris Aktif">− Baris</button>
      </div>
      <div class="smart-tbl-group">
        <button type="button" class="smart-tbl-btn" data-tbl-act="col-left" title="Sisipkan Kolom di Kiri">+ Kol ←</button>
        <button type="button" class="smart-tbl-btn" data-tbl-act="col-right" title="Sisipkan Kolom di Kanan">+ Kol →</button>
        <button type="button" class="smart-tbl-btn smart-tbl-btn-danger" data-tbl-act="col-del" title="Hapus Kolom Aktif">− Kol</button>
        <button type="button" class="smart-tbl-btn" data-tbl-act="dist-cols" title="Bagi Rata Lebar Semua Kolom">Bagi Rata</button>
        <button type="button" class="smart-tbl-btn" data-tbl-act="autofit-cols" title="Sesuaikan Lebar Kolom Otomatis ke Isi">AutoFit</button>
      </div>

      <!-- Gabung & Pecah Sel -->
      <div class="smart-tbl-group">
        <button type="button" class="smart-tbl-btn" data-tbl-act="merge-sel" id="${p}-btn-merge-sel" title="Gabung sel terpilih (Seret mouse atau Shift+Klik)">Gabung Sel</button>
        <button type="button" class="smart-tbl-btn" data-tbl-act="merge-right" title="Gabung ke Kanan (Colspan)">→</button>
        <button type="button" class="smart-tbl-btn" data-tbl-act="merge-down" title="Gabung ke Bawah (Rowspan)">↓</button>
        <button type="button" class="smart-tbl-btn" id="${p}-btn-split-pop" title="Pecah / Bagi Sel (Unmerge, Bagi 2 Kolom, Bagi 2 Baris)">Pecah ▾</button>
        <div class="ws-tbl-popover hidden" id="${p}-pop-split" style="width:210px;padding:8px;">
          <div class="ws-tbl-pop-title">Pecah / Bagi Sel</div>
          <button type="button" class="smart-popover-item" data-tbl-act="unmerge">Lepas Gabungan (Unmerge)</button>
          <button type="button" class="smart-popover-item" data-tbl-act="split-cols">Bagi Sel Jadi 2 Kolom <span>| |</span></button>
          <button type="button" class="smart-popover-item" data-tbl-act="split-rows">Bagi Sel Jadi 2 Baris <span>=</span></button>
        </div>
      </div>

      <!-- Garis & Bingkai Bebas -->
      <div class="smart-tbl-group">
        <button type="button" class="smart-tbl-btn" id="${p}-btn-borders-pop" title="Atur Bebas Garis Tabel &amp; Sisi Sel (Grid, SPPD, Putus-putus, Ganda, Warna, Per-Sisi)">Garis &amp; Bingkai ▾</button>
        <div class="ws-tbl-popover hidden" id="${p}-pop-borders" style="width:295px;padding:10px;">
          <div class="ws-tbl-pop-title">Preset Garis Tabel</div>
          <select id="${p}-ctx-border" class="ribbon-select" style="width:100%;margin-bottom:8px;">
            ${borderPresetsHtml}
          </select>

          <div class="ws-tbl-pop-title">Gaya, Tebal &amp; Warna Garis</div>
          <div style="display:grid;grid-template-columns:1fr 64px 36px;gap:5px;margin-bottom:9px;align-items:center;">
            <select id="${p}-ctx-line-style" class="ribbon-select" title="Gaya Garis">${lineStyleOptsHtml}</select>
            <select id="${p}-ctx-border-width" class="ribbon-select" title="Ketebalan Garis">
              <option value="1">1 px</option>
              <option value="1.5">1.5 px</option>
              <option value="2">2 px</option>
              <option value="3">3 px</option>
            </select>
            <input type="color" id="${p}-ctx-border-color" value="#000000" title="Warna Garis Tabel" style="width:34px;height:26px;padding:1px;border:1px solid #DDE2E8;border-radius:4px;cursor:pointer;">
          </div>

          <div class="ws-tbl-pop-title">Atur Garis Per-Sisi Sel Terpilih</div>
          <div class="ws-tbl-side-grid">
            <button type="button" class="smart-tbl-btn" data-tbl-side="all" title="Beri garis di semua sisi sel">Semua</button>
            <button type="button" class="smart-tbl-btn" data-tbl-side="outer" title="Bingkai luar area sel terpilih">Bingkai Luar</button>
            <button type="button" class="smart-tbl-btn" data-tbl-side="top" title="Toggle garis atas sel">Atas</button>
            <button type="button" class="smart-tbl-btn" data-tbl-side="bottom" title="Toggle garis bawah sel">Bawah</button>
            <button type="button" class="smart-tbl-btn" data-tbl-side="left" title="Toggle garis kiri sel">Kiri</button>
            <button type="button" class="smart-tbl-btn" data-tbl-side="right" title="Toggle garis kanan sel">Kanan</button>
            <button type="button" class="smart-tbl-btn" data-tbl-side="double-bottom" title="Garis ganda bawah (baris Total)">Ganda Bawah</button>
            <button type="button" class="smart-tbl-btn smart-tbl-btn-danger" data-tbl-side="none" title="Hapus semua garis sel">Hapus Garis</button>
          </div>
          <button type="button" class="smart-tbl-btn" data-tbl-side="reset" style="width:100%;margin-top:6px;" title="Kembalikan garis sel mengikuti preset tabel">Reset Sisi Sel ke Default Tabel</button>
        </div>

        <button type="button" class="smart-tbl-btn" id="${p}-btn-layout-pop" title="Atur Posisi Tabel, Lebar Tabel, Lebar Kolom, Tinggi Baris, Padding &amp; Warna Sel">Posisi &amp; Sel ▾</button>
        <div class="ws-tbl-popover hidden" id="${p}-pop-layout" style="width:305px;padding:10px;">
          <div class="ws-tbl-pop-title">Posisi &amp; Lebar Tabel</div>
          <div style="display:flex;gap:4px;margin-bottom:7px;">
            <button type="button" class="smart-tbl-btn" style="flex:1;" data-tbl-pos="left">Rata Kiri</button>
            <button type="button" class="smart-tbl-btn" style="flex:1;" data-tbl-pos="center">Tengah</button>
            <button type="button" class="smart-tbl-btn" style="flex:1;" data-tbl-pos="right">Rata Kanan</button>
          </div>
          <div style="display:flex;align-items:center;gap:6px;margin-bottom:8px;">
            <span style="font-size:11px;color:#475569;white-space:nowrap;">Lebar:</span>
            <input type="range" id="${p}-ctx-width-range" min="35" max="100" step="5" value="100" style="flex:1;">
            <span id="${p}-ctx-width-val" style="font-size:11px;font-weight:600;width:36px;text-align:right;">100%</span>
          </div>

          <div style="display:grid;grid-template-columns:1fr 1fr;gap:6px;margin-bottom:8px;">
            <label style="font-size:10.5px;color:#475569;display:flex;flex-direction:column;gap:2px;">
              Lebar Kolom Aktif (%)
              <input type="number" id="${p}-ctx-col-width" min="5" max="90" step="1" class="ribbon-select" style="width:100%;" placeholder="Auto">
            </label>
            <label style="font-size:10.5px;color:#475569;display:flex;flex-direction:column;gap:2px;">
              Tinggi Baris (cm)
              <input type="number" id="${p}-ctx-row-height-num" min="0" max="15" step="0.2" class="ribbon-select" style="width:100%;" value="0">
            </label>
          </div>

          <div class="ws-tbl-pop-title">Jarak Isi Sel (Padding) &amp; Perataan Vertikal</div>
          <div style="display:flex;gap:4px;margin-bottom:6px;">
            <button type="button" class="smart-tbl-btn" style="flex:1;" data-tbl-pad="compact">Rapat</button>
            <button type="button" class="smart-tbl-btn" style="flex:1;" data-tbl-pad="normal">Standar</button>
            <button type="button" class="smart-tbl-btn" style="flex:1;" data-tbl-pad="relaxed">Lega</button>
          </div>
          <div style="display:flex;gap:4px;margin-bottom:8px;">
            <button type="button" class="smart-tbl-btn" style="flex:1;" data-tbl-valign="top">Vert: Atas</button>
            <button type="button" class="smart-tbl-btn" style="flex:1;" data-tbl-valign="center">Vert: Tengah</button>
            <button type="button" class="smart-tbl-btn" style="flex:1;" data-tbl-valign="bottom">Vert: Bawah</button>
          </div>

          <div class="ws-tbl-pop-title">Warna Latar Sel (Shading)</div>
          <div style="display:flex;align-items:center;gap:4px;flex-wrap:wrap;margin-bottom:8px;">
            ${shadeSwatchesHtml}
            <input type="color" id="${p}-ctx-cell-shade-custom" value="#EFF6FF" title="Pilih warna latar sel kustom" style="width:24px;height:22px;padding:0;border:1px solid #CBD5E1;border-radius:4px;cursor:pointer;">
          </div>

          <div class="ws-tbl-pop-title">Urutan &amp; Aksi Tabel</div>
          <div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:4px;">
            <button type="button" class="smart-tbl-btn" data-tbl-act="move-up" title="Geser tabel ke atas">Naik ↑</button>
            <button type="button" class="smart-tbl-btn" data-tbl-act="move-down" title="Geser tabel ke bawah">Turun ↓</button>
            <button type="button" class="smart-tbl-btn" data-tbl-act="dup-table" title="Duplikat seluruh tabel">Duplikat</button>
          </div>
        </div>
      </div>

      <!-- Perataan & Aksi Cepat -->
      <div class="smart-tbl-group">
        <button type="button" class="smart-tbl-btn" data-tbl-act="align-left" title="Rata Kiri Sel">Kiri</button>
        <button type="button" class="smart-tbl-btn" data-tbl-act="align-center" title="Rata Tengah Sel">Tengah</button>
        <button type="button" class="smart-tbl-btn" data-tbl-act="align-right" title="Rata Kanan Sel">Kanan</button>
        <button type="button" class="smart-tbl-btn" data-tbl-act="toggle-header-bg" title="Ubah Warna Latar Baris Header">Header</button>
        <button type="button" class="smart-tbl-btn smart-tbl-btn-danger" data-tbl-act="del-table" title="Hapus Seluruh Tabel">Hapus</button>
      </div>
    </div>
  `;
}

/**
 * Memasang seluruh logika Alat Tabel (seleksi multi-sel drag/Shift+Klik, merge/split,
 * border bebas, posisi/lebar, padding, shading, pindah urutan) pada Word Pro atau Lembar Kerja.
 */
export function attachAdvancedTableController({
  container,
  scopeEl,
  barEl,
  prefix = 'sm',
  editorMode = 'smart',
  tableSelector = 'table',
  excludeTableSelector = '.smart-sig-table, .meta-perihal-table',
  getTableUnitEl = (tbl) => tbl,
  onBeforeMutate = null,
  onAfterMutate = null,
  onDeleteTable = null
} = {}) {
  if (!container || !scopeEl || !barEl) {
    return { updateForCell: () => {}, clearSelection: () => {}, getActiveCell: () => null };
  }

  const selClass = editorMode === 'word' ? 'word-cell-selected' : 'smart-cell-selected';
  const makeCellsEditable = editorMode === 'word';

  const btnMergeSel = barEl.querySelector(`#${prefix}-btn-merge-sel`);
  const btnSplitPop = barEl.querySelector(`#${prefix}-btn-split-pop`);
  const popSplit = barEl.querySelector(`#${prefix}-pop-split`);
  const btnBordersPop = barEl.querySelector(`#${prefix}-btn-borders-pop`);
  const popBorders = barEl.querySelector(`#${prefix}-pop-borders`);
  const btnLayoutPop = barEl.querySelector(`#${prefix}-btn-layout-pop`);
  const popLayout = barEl.querySelector(`#${prefix}-pop-layout`);

  const selBorderPreset = popBorders?.querySelector(`#${prefix}-ctx-border`);
  const selLineStyle = popBorders?.querySelector(`#${prefix}-ctx-line-style`);
  const selBorderWidth = popBorders?.querySelector(`#${prefix}-ctx-border-width`);
  const inpBorderColor = popBorders?.querySelector(`#${prefix}-ctx-border-color`);
  const rngWidth = popLayout?.querySelector(`#${prefix}-ctx-width-range`);
  const lblWidthVal = popLayout?.querySelector(`#${prefix}-ctx-width-val`);
  const inpColWidth = popLayout?.querySelector(`#${prefix}-ctx-col-width`);
  const inpRowHeight = popLayout?.querySelector(`#${prefix}-ctx-row-height-num`);
  const inpShadeCustom = popLayout?.querySelector(`#${prefix}-ctx-cell-shade-custom`);

  let activeCell = null;
  let anchorCell = null;
  let selectedCells = [];
  let isDraggingCells = false;

  const isManagedTable = (tbl) => {
    if (!tbl || !scopeEl.contains(tbl)) return false;
    if (excludeTableSelector && tbl.matches(excludeTableSelector)) return false;
    return tbl.matches(tableSelector);
  };

  function clearSelection() {
    scopeEl.querySelectorAll(`.${selClass}`).forEach(c => c.classList.remove(selClass));
    selectedCells = [];
    if (btnMergeSel) {
      btnMergeSel.disabled = true;
      btnMergeSel.textContent = 'Gabung Sel';
    }
  }

  function selectRectRange(tableEl, fromCell, toCell) {
    const { occ, cellMap } = buildLogicalTableGrid(tableEl);
    const a = cellMap.get(fromCell);
    const b = cellMap.get(toCell);
    if (!a || !b) return;
    clearSelection();
    const minR = Math.min(a.startR, b.startR);
    const maxR = Math.max(a.startR + a.rowspan - 1, b.startR + b.rowspan - 1);
    const minC = Math.min(a.startC, b.startC);
    const maxC = Math.max(a.startC + a.colspan - 1, b.startC + b.colspan - 1);
    const seen = new Set();
    for (let r = minR; r <= maxR; r++) {
      for (let c = minC; c <= maxC; c++) {
        const s = occ[r]?.[c];
        if (s && !seen.has(s.cell)) {
          seen.add(s.cell);
          s.cell.classList.add(selClass);
          selectedCells.push(s.cell);
        }
      }
    }
  }

  function syncControlsFromActive() {
    const tableEl = activeCell?.closest('table');
    if (!tableEl || !isManagedTable(tableEl)) {
      activeCell = null;
      barEl.classList.add('hidden');
      closeFixedRibbonPopover();
      return;
    }
    barEl.classList.remove('hidden');

    const curPreset = tableEl.getAttribute('data-border-style')
      || (tableEl.classList.contains('smart-table-sppd') || tableEl.classList.contains('grid-border-sppd') ? 'sppd'
        : tableEl.classList.contains('smart-table-none') || tableEl.classList.contains('grid-border-none') ? 'none'
          : tableEl.classList.contains('smart-table-box') || tableEl.classList.contains('grid-border-box') ? 'box'
            : tableEl.classList.contains('smart-table-horizontal') || tableEl.classList.contains('grid-border-horizontal') ? 'horizontal'
              : tableEl.classList.contains('smart-table-header-only') || tableEl.classList.contains('grid-border-header-only') ? 'header-only'
                : 'grid');
    if (selBorderPreset) selBorderPreset.value = curPreset;
    if (selLineStyle) selLineStyle.value = tableEl.getAttribute('data-border-line') || 'solid';
    if (selBorderWidth) selBorderWidth.value = tableEl.getAttribute('data-border-width') || '1';
    if (inpBorderColor) inpBorderColor.value = normalizeHexColor(tableEl.getAttribute('data-border-color') || '#000000', '#000000');

    const curW = parseInt(tableEl.getAttribute('data-table-width-pct') || '100', 10) || 100;
    if (rngWidth) rngWidth.value = String(Math.max(35, Math.min(100, curW)));
    if (lblWidthVal) lblWidthVal.textContent = `${Math.max(35, Math.min(100, curW))}%`;

    const tr = activeCell.closest('tr');
    if (inpRowHeight) inpRowHeight.value = tr?.getAttribute('data-min-height') || '0';

    if (inpColWidth) {
      const { totalCols, cellMap } = buildLogicalTableGrid(tableEl);
      const info = cellMap.get(activeCell);
      const widths = readTableColWidthsPct(tableEl, totalCols);
      if (info && widths[info.startC] !== undefined) {
        inpColWidth.value = String(Math.round(widths[info.startC]));
      }
    }

    const curAlign = tableEl.getAttribute('data-table-align') || 'left';
    popLayout?.querySelectorAll('[data-tbl-pos]').forEach(b => b.classList.toggle('is-active', b.dataset.tblPos === curAlign));
    const curPad = tableEl.getAttribute('data-cell-padding') || 'normal';
    popLayout?.querySelectorAll('[data-tbl-pad]').forEach(b => b.classList.toggle('is-active', b.dataset.tblPad === curPad));

    if (btnMergeSel) {
      btnMergeSel.disabled = selectedCells.length < 2;
      btnMergeSel.textContent = selectedCells.length >= 2 ? `Gabung (${selectedCells.length})` : 'Gabung Sel';
    }
  }

  function updateForCell(cellEl) {
    const tbl = cellEl?.closest('table');
    if (!cellEl || !tbl || !isManagedTable(tbl)) {
      activeCell = null;
      barEl.classList.add('hidden');
      return;
    }
    activeCell = cellEl;
    syncControlsFromActive();
  }

  function getTargetCells() {
    if (selectedCells.length > 0 && activeCell && selectedCells.every(c => c.closest('table') === activeCell.closest('table'))) {
      return selectedCells;
    }
    return activeCell ? [activeCell] : [];
  }

  function finishMutation(kind = 'table-edit') {
    syncControlsFromActive();
    onAfterMutate?.(kind);
  }

  // Seleksi multi-sel (Shift+Klik & Drag mouse lintas sel seperti MS Word!)
  scopeEl.addEventListener('mousedown', (e) => {
    if (e.target?.closest?.('.floating-qr-box, .floating-qr-toolbar, .floating-qr-resize, .floating-qr-stage, .fqr-context-menu, .word-table-move-handle')) {
      return;
    }
    const cellEl = e.target?.closest?.('td, th');
    const tbl = cellEl?.closest('table');
    if (!cellEl || !tbl || !isManagedTable(tbl)) {
      if (!e.shiftKey) clearSelection();
      updateForCell(null);
      return;
    }
    if (e.shiftKey && anchorCell && anchorCell.closest('table') === tbl) {
      e.preventDefault();
      selectRectRange(tbl, anchorCell, cellEl);
      updateForCell(cellEl);
      return;
    }
    clearSelection();
    anchorCell = cellEl;
    isDraggingCells = true;
    updateForCell(cellEl);
  });

  scopeEl.addEventListener('mousemove', (e) => {
    if (!isDraggingCells || !anchorCell) return;
    if ((e.buttons & 1) === 0) {
      isDraggingCells = false;
      return;
    }
    const overCell = e.target?.closest?.('td, th');
    if (!overCell || overCell === anchorCell) return;
    const tbl = anchorCell.closest('table');
    if (!tbl || overCell.closest('table') !== tbl) return;
    selectRectRange(tbl, anchorCell, overCell);
    syncControlsFromActive();
  });

  const onDocMouseUp = () => {
    isDraggingCells = false;
  };
  document.addEventListener('mouseup', onDocMouseUp);

  const onSelChange = () => {
    if (!container.isConnected) {
      document.removeEventListener('selectionchange', onSelChange);
      document.removeEventListener('mouseup', onDocMouseUp);
      return;
    }
    const sel = window.getSelection();
    const anchor = sel?.anchorNode;
    if (!anchor || !scopeEl.contains(anchor)) return;
    const cellEl = (anchor.nodeType === 1 ? anchor : anchor.parentElement)?.closest?.('td, th');
    if (cellEl && isManagedTable(cellEl.closest('table'))) {
      updateForCell(cellEl);
    } else if (!barEl.contains(document.activeElement) && !popBorders?.contains(document.activeElement) && !popLayout?.contains(document.activeElement)) {
      updateForCell(null);
    }
  };
  document.addEventListener('selectionchange', onSelChange);

  // Popover toggles (fixed-position di atas kanvas)
  btnSplitPop?.addEventListener('mousedown', e => e.preventDefault());
  btnSplitPop?.addEventListener('click', (e) => {
    e.stopPropagation();
    if (popSplit) toggleFixedRibbonPopover(btnSplitPop, popSplit);
  });
  btnBordersPop?.addEventListener('mousedown', e => e.preventDefault());
  btnBordersPop?.addEventListener('click', (e) => {
    e.stopPropagation();
    syncControlsFromActive();
    if (popBorders) toggleFixedRibbonPopover(btnBordersPop, popBorders);
  });
  btnLayoutPop?.addEventListener('mousedown', e => e.preventDefault());
  btnLayoutPop?.addEventListener('click', (e) => {
    e.stopPropagation();
    syncControlsFromActive();
    if (popLayout) toggleFixedRibbonPopover(btnLayoutPop, popLayout);
  });

  // Semua tombol aksi utama (termasuk yang ada di dalam popover)
  const bindActionButtons = (rootNode) => {
    rootNode?.querySelectorAll('[data-tbl-act]').forEach(btn => {
      btn.addEventListener('mousedown', e => e.preventDefault());
      btn.addEventListener('click', () => {
        const cell = activeCell;
        const table = cell?.closest('table');
        if (!cell || !table) return;
        const tr = cell.closest('tr');
        const act = btn.dataset.tblAct;
        const unitEl = getTableUnitEl(table);

        if (act === 'row-above' || act === 'row-below') {
          onBeforeMutate?.();
          const added = insertRowRelative(table, tr, act === 'row-above' ? 'above' : 'below', { makeCellsEditable });
          const firstC = added?.querySelector('td, th');
          if (firstC) {
            firstC.focus();
            activeCell = firstC;
          }
          finishMutation('row');
        } else if (act === 'row-del') {
          onBeforeMutate?.();
          const res = deleteRowAt(table, tr);
          if (res.deletedTable) {
            if (typeof onDeleteTable === 'function') onDeleteTable(table, unitEl);
            else unitEl.remove();
            clearSelection();
            updateForCell(null);
            onAfterMutate?.('delete-table');
          } else {
            clearSelection();
            activeCell = table.querySelector('td, th');
            finishMutation('row');
          }
        } else if (act === 'col-left' || act === 'col-right') {
          onBeforeMutate?.();
          insertColRelative(table, cell, act === 'col-left' ? 'left' : 'right', { makeCellsEditable });
          finishMutation('col');
        } else if (act === 'col-del') {
          onBeforeMutate?.();
          const res = deleteColAt(table, cell);
          if (res.deletedTable) {
            if (typeof onDeleteTable === 'function') onDeleteTable(table, unitEl);
            else unitEl.remove();
            clearSelection();
            updateForCell(null);
            onAfterMutate?.('delete-table');
          } else {
            clearSelection();
            activeCell = table.querySelector('td, th');
            finishMutation('col');
          }
        } else if (act === 'dist-cols') {
          onBeforeMutate?.();
          distributeColumnsEvenly(table);
          showToast('Lebar seluruh kolom dibagi rata.', 'success');
          finishMutation('col');
        } else if (act === 'autofit-cols') {
          onBeforeMutate?.();
          autoFitTableColumns(table);
          showToast('Lebar kolom disesuaikan otomatis dengan isi sel.', 'success');
          finishMutation('col');
        } else if (act === 'merge-sel') {
          if (selectedCells.length < 2) {
            showToast('Seret mouse atau Shift+Klik minimal 2 sel bersebelahan terlebih dahulu.', 'info');
            return;
          }
          onBeforeMutate?.();
          const merged = mergeCellRange(table, selectedCells);
          if (merged) {
            clearSelection();
            activeCell = merged;
            finishMutation('merge');
          }
        } else if (act === 'merge-right') {
          const { occ, cellMap } = buildLogicalTableGrid(table);
          const info = cellMap.get(cell);
          const neighbor = info ? occ[info.startR]?.[info.startC + info.colspan] : null;
          if (neighbor && neighbor.cell !== cell) {
            onBeforeMutate?.();
            const merged = mergeCellRange(table, [cell, neighbor.cell]);
            if (merged) {
              clearSelection();
              activeCell = merged;
              finishMutation('merge');
            }
          } else {
            showToast('Tidak ada sel di sebelah kanan untuk digabung.', 'info');
          }
        } else if (act === 'merge-down') {
          const { occ, cellMap } = buildLogicalTableGrid(table);
          const info = cellMap.get(cell);
          const neighbor = info ? occ[info.startR + info.rowspan]?.[info.startC] : null;
          if (neighbor && neighbor.cell !== cell) {
            onBeforeMutate?.();
            const merged = mergeCellRange(table, [cell, neighbor.cell]);
            if (merged) {
              clearSelection();
              activeCell = merged;
              finishMutation('merge');
            }
          } else {
            showToast('Tidak ada sel di bawahnya untuk digabung.', 'info');
          }
        } else if (act === 'unmerge') {
          closeFixedRibbonPopover(popSplit);
          onBeforeMutate?.();
          if (!unmergeCell(table, cell, { makeCellsEditable })) {
            showToast('Sel aktif tidak sedang tergabung.', 'info');
            return;
          }
          clearSelection();
          finishMutation('split');
        } else if (act === 'split-cols' || act === 'split-rows') {
          closeFixedRibbonPopover(popSplit);
          onBeforeMutate?.();
          splitCell(table, cell, act === 'split-cols' ? 'cols' : 'rows', { makeCellsEditable });
          clearSelection();
          finishMutation('split');
        } else if (act === 'align-left' || act === 'align-center' || act === 'align-right') {
          onBeforeMutate?.();
          applyCellStyleProps(getTargetCells(), { align: act.replace('align-', '') });
          finishMutation('style');
        } else if (act === 'toggle-header-bg') {
          onBeforeMutate?.();
          const noBgClass = editorMode === 'word' ? 'grid-no-header-bg' : 'no-header-bg';
          const currentlyNoBg = table.classList.contains(noBgClass) || table.getAttribute('data-header-shading') === 'false';
          if (currentlyNoBg) {
            table.classList.remove(noBgClass);
            table.removeAttribute('data-header-shading');
          } else {
            table.classList.add(noBgClass);
            table.setAttribute('data-header-shading', 'false');
          }
          finishMutation('style');
        } else if (act === 'move-up' || act === 'move-down') {
          closeFixedRibbonPopover(popLayout);
          onBeforeMutate?.();
          if (!moveTableSibling(unitEl, act === 'move-up' ? 'up' : 'down')) {
            showToast(act === 'move-up' ? 'Tabel sudah berada paling atas.' : 'Tabel sudah berada paling bawah.', 'info');
            return;
          }
          finishMutation('move');
        } else if (act === 'dup-table') {
          closeFixedRibbonPopover(popLayout);
          onBeforeMutate?.();
          duplicateTableUnit(unitEl);
          showToast('Tabel berhasil diduplikasi di bawahnya.', 'success');
          finishMutation('duplicate');
        } else if (act === 'del-table') {
          closeFixedRibbonPopover();
          onBeforeMutate?.();
          if (typeof onDeleteTable === 'function') onDeleteTable(table, unitEl);
          else unitEl.remove();
          clearSelection();
          updateForCell(null);
          onAfterMutate?.('delete-table');
        }
      });
    });
  };
  bindActionButtons(barEl);
  bindActionButtons(popSplit);
  bindActionButtons(popLayout);

  // Event popover Garis & Bingkai
  selBorderPreset?.addEventListener('change', () => {
    const tbl = activeCell?.closest('table');
    if (!tbl) return;
    onBeforeMutate?.();
    applyTableBorderStyle(tbl, { borderStyle: selBorderPreset.value }, { editorMode });
    finishMutation('border');
  });
  selLineStyle?.addEventListener('change', () => {
    const tbl = activeCell?.closest('table');
    if (!tbl) return;
    onBeforeMutate?.();
    applyTableBorderStyle(tbl, { borderLine: selLineStyle.value }, { editorMode });
    finishMutation('border');
  });
  selBorderWidth?.addEventListener('change', () => {
    const tbl = activeCell?.closest('table');
    if (!tbl) return;
    onBeforeMutate?.();
    applyTableBorderStyle(tbl, { borderWidthPx: Number(selBorderWidth.value) || 1 }, { editorMode });
    finishMutation('border');
  });
  inpBorderColor?.addEventListener('input', () => {
    const tbl = activeCell?.closest('table');
    if (!tbl) return;
    onBeforeMutate?.();
    applyTableBorderStyle(tbl, { borderColor: inpBorderColor.value }, { editorMode });
    finishMutation('border');
  });
  popBorders?.querySelectorAll('[data-tbl-side]').forEach(btn => {
    btn.addEventListener('mousedown', e => e.preventDefault());
    btn.addEventListener('click', () => {
      const tbl = activeCell?.closest('table');
      if (!tbl) return;
      onBeforeMutate?.();
      applyCellBorderSide(tbl, getTargetCells(), btn.dataset.tblSide, {
        borderLine: selLineStyle?.value,
        borderWidthPx: Number(selBorderWidth?.value) || 1,
        borderColor: inpBorderColor?.value
      });
      finishMutation('border');
    });
  });

  // Event popover Posisi, Lebar, Padding, Vertikal, Shading
  popLayout?.querySelectorAll('[data-tbl-pos]').forEach(btn => {
    btn.addEventListener('mousedown', e => e.preventDefault());
    btn.addEventListener('click', () => {
      const tbl = activeCell?.closest('table');
      if (!tbl) return;
      onBeforeMutate?.();
      applyTableLayoutProps(tbl, { align: btn.dataset.tblPos });
      finishMutation('layout');
    });
  });
  rngWidth?.addEventListener('input', () => {
    const tbl = activeCell?.closest('table');
    if (!tbl) return;
    const val = Number(rngWidth.value) || 100;
    if (lblWidthVal) lblWidthVal.textContent = `${val}%`;
    applyTableLayoutProps(tbl, { widthPct: val });
  });
  rngWidth?.addEventListener('change', () => {
    onBeforeMutate?.();
    finishMutation('layout');
  });
  inpColWidth?.addEventListener('change', () => {
    const tbl = activeCell?.closest('table');
    if (!tbl || !activeCell) return;
    const pct = parseFloat(inpColWidth.value);
    if (!Number.isFinite(pct) || pct < 5) return;
    onBeforeMutate?.();
    setActiveColumnWidthPct(tbl, activeCell, pct);
    finishMutation('col');
  });
  inpRowHeight?.addEventListener('change', () => {
    const tr = activeCell?.closest('tr');
    if (!tr) return;
    onBeforeMutate?.();
    setRowMinHeightCm(tr, parseFloat(inpRowHeight.value || '0') || 0);
    finishMutation('row');
  });
  popLayout?.querySelectorAll('[data-tbl-pad]').forEach(btn => {
    btn.addEventListener('mousedown', e => e.preventDefault());
    btn.addEventListener('click', () => {
      const tbl = activeCell?.closest('table');
      if (!tbl) return;
      onBeforeMutate?.();
      applyTableLayoutProps(tbl, { cellPadding: btn.dataset.tblPad });
      finishMutation('layout');
    });
  });
  popLayout?.querySelectorAll('[data-tbl-valign]').forEach(btn => {
    btn.addEventListener('mousedown', e => e.preventDefault());
    btn.addEventListener('click', () => {
      onBeforeMutate?.();
      applyCellStyleProps(getTargetCells(), { vAlign: btn.dataset.tblValign });
      finishMutation('style');
    });
  });
  popLayout?.querySelectorAll('[data-tbl-shade]').forEach(btn => {
    btn.addEventListener('mousedown', e => e.preventDefault());
    btn.addEventListener('click', () => {
      onBeforeMutate?.();
      applyCellStyleProps(getTargetCells(), { shade: btn.dataset.tblShade || '' });
      finishMutation('style');
    });
  });
  inpShadeCustom?.addEventListener('input', () => {
    onBeforeMutate?.();
    applyCellStyleProps(getTargetCells(), { shade: inpShadeCustom.value });
    finishMutation('style');
  });

  return {
    updateForCell,
    clearSelection,
    getActiveCell: () => activeCell
  };
}

// =========================================================================
// MODAL PEMBUAT TABEL CUSTOM COMBO + PEMILIH GRID VISUAL 10x8 ALA MS WORD
// =========================================================================

export function openCustomTableBuilderModal({
  allowIdentity = true,
  onInsert = null
} = {}) {
  if (typeof document === 'undefined' || !document.body) return;
  document.getElementById('ws-custom-table-builder-modal')?.remove();

  const templates = allowIdentity
    ? TABLE_COMBO_TEMPLATES
    : TABLE_COMBO_TEMPLATES.filter(t => t.id !== 'identity');

  let selectedCombo = 'grid';
  let pickedRows = 4;
  let pickedCols = 3;

  const overlay = document.createElement('div');
  overlay.id = 'ws-custom-table-builder-modal';
  overlay.className = 'modal-overlay';

  const gridCellsHtml = Array.from({ length: 8 * 10 }, (_, i) => {
    const r = Math.floor(i / 10) + 1;
    const c = (i % 10) + 1;
    return `<button type="button" class="ws-tgrid-cell" data-gr="${r}" data-gc="${c}" aria-label="${r} baris x ${c} kolom"></button>`;
  }).join('');

  overlay.innerHTML = `
    <div class="modal-box ws-tbuilder-card" style="max-width: 720px; width: 95vw;">
      <div class="modal-header">
        <div>
          <h3 style="margin:0;font-size:15px;">Sisipkan &amp; Kustomisasi Tabel (Gaya MS Word)</h3>
          <div style="font-size:11.5px;color:#64748B;margin-top:2px;">Pilih ukuran grid cepat atau template combo khusus, lalu atur garis, posisi, dan lebar sesuai kebutuhan.</div>
        </div>
        <button type="button" class="btn-icon" id="ws-tb-close" aria-label="Tutup">✕</button>
      </div>

      <div class="modal-body ws-tbuilder-body">
        <div class="ws-tbuilder-left">
          <div class="ws-tbl-pop-title" style="display:flex;justify-content:space-between;align-items:center;">
            <span>Pemilih Grid Visual</span>
            <strong id="ws-tb-grid-label" style="color:#2563EB;">4 Baris × 3 Kolom</strong>
          </div>
          <div class="ws-tgrid-matrix" id="ws-tb-matrix">${gridCellsHtml}</div>

          <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-top:10px;">
            <label class="smart-margin-custom-field">Jumlah Baris
              <input type="number" id="ws-tb-rows" min="1" max="30" value="4">
            </label>
            <label class="smart-margin-custom-field">Jumlah Kolom
              <input type="number" id="ws-tb-cols" min="1" max="12" value="3">
            </label>
          </div>

          <div class="ws-tbl-pop-title" style="margin-top:12px;">Garis, Posisi &amp; Lebar Tabel</div>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;">
            <label class="smart-margin-custom-field">Model Garis
              <select id="ws-tb-border-style" class="ribbon-select" style="width:100%;height:28px;">
                ${TABLE_BORDER_PRESETS.map(p => `<option value="${p.id}">${escHtml(p.label)}</option>`).join('')}
              </select>
            </label>
            <label class="smart-margin-custom-field">Gaya Garis
              <select id="ws-tb-line-style" class="ribbon-select" style="width:100%;height:28px;">
                ${TABLE_LINE_STYLES.map(l => `<option value="${l.id}">${escHtml(l.label)}</option>`).join('')}
              </select>
            </label>
            <label class="smart-margin-custom-field">Posisi Tabel
              <select id="ws-tb-align" class="ribbon-select" style="width:100%;height:28px;">
                <option value="left">Rata Kiri</option>
                <option value="center">Rata Tengah</option>
                <option value="right">Rata Kanan</option>
              </select>
            </label>
            <label class="smart-margin-custom-field">Lebar Tabel (%)
              <select id="ws-tb-width" class="ribbon-select" style="width:100%;height:28px;">
                <option value="100">Penuh (100%)</option>
                <option value="90">90%</option>
                <option value="80">80%</option>
                <option value="70">70%</option>
                <option value="60">60%</option>
                <option value="50">50%</option>
              </select>
            </label>
            <label class="smart-margin-custom-field">Kepadatan Isi
              <select id="ws-tb-padding" class="ribbon-select" style="width:100%;height:28px;">
                <option value="normal">Standar Dinas</option>
                <option value="compact">Rapat (Padat)</option>
                <option value="relaxed">Lega</option>
              </select>
            </label>
            <label class="smart-margin-custom-field">Tebal &amp; Warna Garis
              <div style="display:flex;gap:4px;">
                <select id="ws-tb-bw" class="ribbon-select" style="flex:1;height:28px;">
                  <option value="1">1 px</option>
                  <option value="1.5">1.5 px</option>
                  <option value="2">2 px</option>
                </select>
                <input type="color" id="ws-tb-bc" value="#000000" style="width:32px;height:28px;padding:1px;border:1px solid #DDE2E8;border-radius:5px;cursor:pointer;">
              </div>
            </label>
          </div>
          <label style="display:inline-flex;align-items:center;gap:6px;margin-top:8px;font-size:12px;color:#334155;cursor:pointer;">
            <input type="checkbox" id="ws-tb-header-bg" checked>
            <span>Beri latar abu lembut pada baris Header</span>
          </label>
        </div>

        <div class="ws-tbuilder-right">
          <div class="ws-tbl-pop-title">Template Custom Tabel Combo</div>
          <div class="ws-tcombo-list" id="ws-tb-combo-list">
            ${templates.map(t => `
              <button type="button" class="ws-tcombo-card ${t.id === selectedCombo ? 'is-active' : ''}" data-combo-id="${t.id}">
                <strong>${escHtml(t.label)}</strong>
                <span>${escHtml(t.desc)}</span>
              </button>
            `).join('')}
          </div>
        </div>
      </div>

      <div class="modal-footer">
        <button type="button" class="btn btn-secondary" id="ws-tb-cancel">Batal</button>
        <button type="button" class="btn btn-primary" id="ws-tb-submit">Sisipkan Tabel ke Dokumen</button>
      </div>
    </div>
  `;

  document.body.appendChild(overlay);

  const matrixEl = overlay.querySelector('#ws-tb-matrix');
  const lblGrid = overlay.querySelector('#ws-tb-grid-label');
  const inpRows = overlay.querySelector('#ws-tb-rows');
  const inpCols = overlay.querySelector('#ws-tb-cols');
  const selBorderStyle = overlay.querySelector('#ws-tb-border-style');
  const chkHeaderBg = overlay.querySelector('#ws-tb-header-bg');

  const paintMatrix = (rMax, cMax) => {
    matrixEl.querySelectorAll('.ws-tgrid-cell').forEach(cell => {
      const r = Number(cell.dataset.gr);
      const c = Number(cell.dataset.gc);
      cell.classList.toggle('is-lit', r <= rMax && c <= cMax);
    });
    if (lblGrid) lblGrid.textContent = `${rMax} Baris × ${cMax} Kolom`;
  };
  paintMatrix(pickedRows, pickedCols);

  matrixEl.addEventListener('mouseover', (e) => {
    const cell = e.target.closest('.ws-tgrid-cell');
    if (!cell) return;
    paintMatrix(Number(cell.dataset.gr), Number(cell.dataset.gc));
  });
  matrixEl.addEventListener('mouseleave', () => paintMatrix(pickedRows, pickedCols));
  matrixEl.addEventListener('click', (e) => {
    const cell = e.target.closest('.ws-tgrid-cell');
    if (!cell) return;
    pickedRows = Number(cell.dataset.gr);
    pickedCols = Number(cell.dataset.gc);
    inpRows.value = String(pickedRows);
    inpCols.value = String(pickedCols);
    paintMatrix(pickedRows, pickedCols);
  });

  inpRows.addEventListener('input', () => {
    pickedRows = Math.max(1, Math.min(30, parseInt(inpRows.value, 10) || 1));
    paintMatrix(Math.min(8, pickedRows), Math.min(10, pickedCols));
  });
  inpCols.addEventListener('input', () => {
    pickedCols = Math.max(1, Math.min(12, parseInt(inpCols.value, 10) || 1));
    paintMatrix(Math.min(8, pickedRows), Math.min(10, pickedCols));
  });

  overlay.querySelectorAll('[data-combo-id]').forEach(card => {
    card.addEventListener('click', () => {
      selectedCombo = card.dataset.comboId;
      overlay.querySelectorAll('[data-combo-id]').forEach(c => c.classList.toggle('is-active', c === card));
      const spec = templates.find(t => t.id === selectedCombo);
      if (spec) {
        pickedRows = spec.defaultRows;
        pickedCols = spec.defaultCols;
        inpRows.value = String(pickedRows);
        inpCols.value = String(pickedCols);
        selBorderStyle.value = spec.borderStyle;
        chkHeaderBg.checked = Boolean(spec.headerShading);
        paintMatrix(Math.min(8, pickedRows), Math.min(10, pickedCols));
      }
    });
  });

  const cleanup = () => {
    window.removeEventListener('keydown', onEsc);
    overlay.remove();
  };
  const onEsc = (e) => { if (e.key === 'Escape') cleanup(); };
  window.addEventListener('keydown', onEsc);
  overlay.addEventListener('click', (e) => { if (e.target === overlay) cleanup(); });
  overlay.querySelector('#ws-tb-close').onclick = cleanup;
  overlay.querySelector('#ws-tb-cancel').onclick = cleanup;

  overlay.querySelector('#ws-tb-submit').onclick = () => {
    const model = buildCustomTableBlockModel({
      combo: selectedCombo,
      rows: Number(inpRows.value) || pickedRows,
      cols: Number(inpCols.value) || pickedCols,
      borderStyle: selBorderStyle.value,
      borderLine: overlay.querySelector('#ws-tb-line-style').value,
      borderWidthPx: Number(overlay.querySelector('#ws-tb-bw').value) || 1,
      borderColor: overlay.querySelector('#ws-tb-bc').value,
      tableAlign: overlay.querySelector('#ws-tb-align').value,
      tableWidthPct: Number(overlay.querySelector('#ws-tb-width').value) || 100,
      cellPadding: overlay.querySelector('#ws-tb-padding').value,
      headerShading: chkHeaderBg.checked,
      headerBold: true
    });
    cleanup();
    onInsert?.(model);
  };
}
