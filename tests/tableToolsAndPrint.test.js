import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  TABLE_BORDER_PRESETS,
  TABLE_COMBO_TEMPLATES,
  buildCustomTableBlockModel,
  buildAdvancedTableContextBarHtml,
  normalizeHexColor
} from '../js/ui/tableToolsEngine.js';
import {
  renderTableBlockToHtml,
  parseSmartPageHtmlToBlocks
} from '../js/ui/smartWordCanvas.js';
import { renderRichTableXml } from '../js/docx/render.js';
import { buildSuratTugasSppdDocModel } from '../js/letters/templates/suratTugasSppd.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(__dirname, '..');

test('Print CSS cascade resets flex/overflow wrappers and forces crisp page breaks', () => {
  const css = fs.readFileSync(path.join(ROOT, 'css', 'enterprise-redesign.css'), 'utf8');
  const printIdx = css.lastIndexOf('@media print');
  assert.ok(printIdx > 0, 'enterprise-redesign.css harus memiliki blok @media print di bagian akhir');
  const printBlock = css.slice(printIdx);

  // Semua ancestor layout wajib diubah ke display: block + overflow: visible saat cetak
  for (const selector of [
    '.word-workspace',
    '.smart-word-workspace',
    '.word-main-stage',
    '.word-main-left',
    '.word-desk',
    '.ws-paper-zoom-box',
    '.smart-pages-stack',
    '.word-sheet-wrapper'
  ]) {
    assert.ok(printBlock.includes(selector), `@media print harus mencakup selector ${selector}`);
  }
  assert.match(printBlock, /display:\s*block\s*!important/);
  assert.match(printBlock, /overflow:\s*visible\s*!important/);

  // Halaman 2, 3, dst tidak boleh menggabung ke halaman sebelumnya
  assert.match(printBlock, /\.smart-page-wrapper\s*\+\s*\.smart-page-wrapper[\s\S]*?break-before:\s*page\s*!important/);
  assert.match(printBlock, /\.word-page-wrapper\s*\+\s*\.word-page-wrapper[\s\S]*?break-before:\s*page\s*!important/);

  // Garis tabel print harus memakai true PDF vector stroke (non-scaling-stroke) anti-drop & fallback 1.5pt untuk tabel kustom
  assert.match(printBlock, /vector-effect='non-scaling-stroke'/);
  assert.match(printBlock, /--print-svg-tl/);
  assert.match(printBlock, /--print-svg-br/);
  assert.match(printBlock, /max\(1\.5pt,\s*var\(--tbl-bw,\s*1\.5pt\)\)/);
  assert.match(printBlock, /:not\(\[data-cell-borders\]\)/);
});

test('PDF export preserves SPPD inner vertical border and supports all 6 border presets', () => {
  const pdfJs = fs.readFileSync(path.join(ROOT, 'js', 'utils', 'pdfExport.js'), 'utf8');
  assert.match(pdfJs, /\.smart-table-sppd\s+tr\s*>\s*th:first-child/);
  assert.match(pdfJs, /\.smart-table-sppd\s+tr\s*>\s*td:last-child/);
  assert.match(pdfJs, /\.smart-table-box/);
  assert.match(pdfJs, /\.smart-table-horizontal/);
  assert.match(pdfJs, /\.smart-table-header-only/);
  assert.match(pdfJs, /\.word-custom-grid-table/);
});

test('Print helper clears zoom box inline constraints before window.print()', () => {
  const printModalJs = fs.readFileSync(path.join(ROOT, 'js', 'ui', 'printChoiceModal.js'), 'utf8');
  assert.match(printModalJs, /\.ws-paper-zoom-box/);
  assert.match(printModalJs, /el\.style\.transform\s*=\s*'none'/);
});

test('buildCustomTableBlockModel generates all 9 combo templates with valid structure', () => {
  assert.equal(TABLE_COMBO_TEMPLATES.length, 9);
  assert.equal(TABLE_BORDER_PRESETS.length, 6);

  for (const tpl of TABLE_COMBO_TEMPLATES) {
    const model = buildCustomTableBlockModel({
      combo: tpl.id,
      rows: tpl.defaultRows,
      cols: tpl.defaultCols,
      borderStyle: tpl.borderStyle,
      borderLine: 'dashed',
      borderWidthPx: 2,
      borderColor: '#1E293B',
      tableAlign: 'center',
      tableWidthPct: 85,
      cellPadding: 'relaxed',
      headerShading: tpl.headerShading
    });
    if (tpl.id === 'identity') {
      assert.equal(model.type, 'identityTable');
      assert.ok(Array.isArray(model.rows) && model.rows.length >= 1);
    } else {
      assert.equal(model.type, 'table');
      assert.ok(Array.isArray(model.rows) && model.rows.length >= 1);
      assert.equal(model.tableAlign, 'center');
      assert.equal(model.tableWidthPct, 85);
      assert.equal(model.cellPadding, 'relaxed');
      assert.equal(model.borderLine, 'dashed');
      assert.equal(model.borderWidthPx, 2);
      assert.equal(model.borderColor, '#1E293B');
    }
  }

  // Verifikasi merged_header punya colspan & rowspan
  const merged = buildCustomTableBlockModel({ combo: 'merged_header', rows: 4, cols: 6 });
  assert.equal(merged.rows[0].cells[0].rowspan, 2);
  assert.equal(merged.rows[0].cells[2].colspan, 2);

  // Verifikasi budget punya baris TOTAL dengan shading & double-bottom border
  const budget = buildCustomTableBlockModel({ combo: 'budget', rows: 4, cols: 5 });
  const totalRow = budget.rows[budget.rows.length - 1];
  assert.equal(totalRow[0].colspan, 4);
  assert.equal(totalRow[0].shade, '#F1F5F9');
  assert.match(totalRow[0].borders.bottom, /double/);
});

test('Word Pro HTML <-> DocumentModel round-trip preserves all custom table & cell properties', () => {
  const inputBlock = {
    type: 'table',
    borderStyle: 'horizontal',
    borderLine: 'dashed',
    borderWidthPx: 2,
    borderColor: '#1D4ED8',
    tableAlign: 'center',
    tableWidthPct: 80,
    cellPadding: 'relaxed',
    headerRow: true,
    headerShading: true,
    headerBold: true,
    colWidthsPct: [20, 50, 30],
    rows: [
      {
        isHeader: true,
        cells: [
          { text: 'No', align: 'center', vAlign: 'center', bold: true },
          { text: 'Komponen', align: 'center', vAlign: 'center', bold: true },
          { text: 'Nilai', align: 'center', vAlign: 'center', bold: true }
        ]
      },
      {
        isHeader: false,
        minHeightCm: 1.5,
        cells: [
          { text: '1', align: 'center', vAlign: 'center' },
          { text: 'Transportasi', align: 'left', vAlign: 'top', shade: '#EFF6FF' },
          {
            text: 'Rp 250.000',
            align: 'right',
            vAlign: 'bottom',
            bold: true,
            shade: '#F0FDF4',
            borders: { bottom: '3px double #1D4ED8', left: 'none' }
          }
        ]
      }
    ]
  };

  const html = renderTableBlockToHtml(inputBlock);
  assert.match(html, /smart-table-horizontal/);
  assert.match(html, /data-border-line="dashed"/);
  assert.match(html, /data-border-width="2"/);
  assert.match(html, /data-border-color="#1D4ED8"/);
  assert.match(html, /data-table-align="center"/);
  assert.match(html, /data-cell-padding="relaxed"/);
  assert.match(html, /data-cell-shade="#EFF6FF"/);
  assert.match(html, /data-cell-borders=/);

  const parsedBlocks = parseSmartPageHtmlToBlocks(html);
  assert.equal(parsedBlocks.length, 1);
  const out = parsedBlocks[0];
  assert.equal(out.type, 'table');
  assert.equal(out.borderStyle, 'horizontal');
  assert.equal(out.borderLine, 'dashed');
  assert.equal(out.borderWidthPx, 2);
  assert.equal(out.borderColor, '#1D4ED8');
  assert.equal(out.tableAlign, 'center');
  assert.equal(out.tableWidthPct, 80);
  assert.equal(out.cellPadding, 'relaxed');
  assert.deepEqual(out.colWidthsPct, [20, 50, 30]);

  const bodyRow = out.rows[1];
  assert.equal(bodyRow.minHeightCm, 1.5);
  assert.equal(bodyRow.cells[1].shade, '#EFF6FF');
  assert.equal(bodyRow.cells[2].shade, '#F0FDF4');
  assert.equal(bodyRow.cells[2].vAlign, 'bottom');
  assert.equal(bodyRow.cells[2].borders.bottom, '3px double #1D4ED8');
  assert.equal(bodyRow.cells[2].borders.left, 'none');
});

test('DOCX renderRichTableXml emits valid OOXML for all 6 presets, custom borders, shading, alignment, and tcPr order', () => {
  const profile = { page: { width: 11906 }, margins: { left: 1418, right: 1134 } };

  // 1. Box preset + custom dashed blue 2px + right align + compact padding + per-cell double-bottom & shading
  const xmlBox = renderRichTableXml({
    type: 'table',
    borderStyle: 'box',
    borderLine: 'dashed',
    borderWidthPx: 2,
    borderColor: '#2563EB',
    tableAlign: 'right',
    tableWidthPct: 75,
    cellPadding: 'compact',
    headerRow: true,
    headerShading: true,
    colWidthsPct: [25, 75],
    rows: [
      { isHeader: true, cells: [{ text: 'Kode', align: 'center' }, { text: 'Uraian', align: 'center' }] },
      [
        { text: 'A1', align: 'center', vAlign: 'center', shade: '#EFF6FF', borders: { right: 'none' } },
        { text: 'Total', align: 'right', vAlign: 'bottom', bold: true, shade: '#F1F5F9', borders: { bottom: '3px double #000000' } }
      ]
    ]
  }, profile);

  assert.match(xmlBox, /<w:jc w:val="right"\/>/);
  assert.match(xmlBox, /<w:top w:val="dashed" w:sz="12" w:space="0" w:color="2563EB"\/>/);
  assert.match(xmlBox, /<w:insideH w:val="none"\/>/);
  assert.match(xmlBox, /<w:insideV w:val="none"\/>/);
  assert.match(xmlBox, /<w:tcBorders><w:bottom w:val="double" w:sz="6" w:space="0" w:color="000000"\/><\/w:tcBorders>/);
  assert.match(xmlBox, /<w:shd w:val="clear" w:color="auto" w:fill="EFF6FF"\/>/);
  assert.doesNotMatch(xmlBox, /w:fill="#/, 'OOXML w:fill tidak boleh mengandung tanda #');
  assert.match(xmlBox, /<w:tcMar><w:top w:w="36" w:type="dxa"/);

  // Validasi urutan ketat anak <w:tcPr>: tcW < tcBorders < shd < tcMar < vAlign
  const tcPrBlocks = [...xmlBox.matchAll(/<w:tcPr>([\s\S]*?)<\/w:tcPr>/g)].map(m => m[1]);
  const tcPrBody = tcPrBlocks.find(b => b.includes('<w:bottom w:val="double"'));
  assert.ok(tcPrBody, 'Harus menemukan tcPr sel Total dengan tcBorders double');
  const idxW = tcPrBody.indexOf('<w:tcW');
  const idxB = tcPrBody.indexOf('<w:tcBorders');
  const idxS = tcPrBody.indexOf('<w:shd');
  const idxM = tcPrBody.indexOf('<w:tcMar');
  const idxV = tcPrBody.indexOf('<w:vAlign');
  assert.ok(idxW >= 0 && idxW < idxB && idxB < idxS && idxS < idxM && idxM < idxV, 'Urutan elemen <w:tcPr> wajib sesuai ECMA-376');

  // 2. Header-only preset emits bottom border on header cells
  const xmlHeaderOnly = renderRichTableXml({
    type: 'table',
    borderStyle: 'header-only',
    headerRow: true,
    rows: [
      { isHeader: true, cells: ['No', 'Nama'] },
      ['1', 'Ahmad']
    ]
  }, profile);
  assert.match(xmlHeaderOnly, /<w:insideH w:val="none"\/>/);
  assert.match(xmlHeaderOnly, /<w:tcBorders><w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"\/><\/w:tcBorders>/);

  // 3. Surat Tugas + SPPD 3-page template tetap menghasilkan tabel SPPD & grid yang valid
  const stSppd = buildSuratTugasSppdDocModel({});
  const tables = stSppd.blocks.filter(b => b.type === 'table');
  assert.ok(tables.length >= 3, 'Paket Surat Tugas + SPPD harus memiliki minimal 3 tabel');
  for (const tbl of tables) {
    const tXml = renderRichTableXml(tbl, profile);
    assert.match(tXml, /<w:tbl>/);
    assert.match(tXml, /<w:tblBorders>/);
  }
});

test('Context toolbar builder produces scoped IDs for both Word Pro (sm) and Lembar Kerja (wc)', () => {
  const smHtml = buildAdvancedTableContextBarHtml('sm');
  const wcHtml = buildAdvancedTableContextBarHtml('wc');
  assert.match(smHtml, /id="sm-table-context-bar"/);
  assert.match(smHtml, /id="sm-pop-borders"/);
  assert.match(wcHtml, /id="wc-table-context-bar"/);
  assert.match(wcHtml, /id="wc-pop-layout"/);
  assert.equal(normalizeHexColor('rgb(37, 99, 235)'), '#2563EB');
});
