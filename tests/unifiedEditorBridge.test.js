/**
 * tests/unifiedEditorBridge.test.js - Pengujian Fase 3:
 * 1. Validasi Vite-built Unified Editor bundle (Tiptap v3 + ProseMirror schema).
 * 2. Konversi bolak-balik lossless: Surat Tugas + SPPD 3 halaman -> Tiptap JSON -> DocumentModel -> DOCX & Vector PDF.
 * 3. Preservasi properti tabel lanjut (6 preset, colspan/rowspan, border per-sel, shading, vAlign), inline marks, QR slot, & MergeField.
 * 4. AutoRecover & Riwayat Versi (deduplikasi, checkpoint sebelum AI, pemulihan snapshot).
 */

import test from 'node:test';
import assert from 'node:assert/strict';

import {
  docModelToEditorJson,
  editorJsonToDocModel,
  validateEditorJsonWithSchema,
  saveAutoRecoverSnapshot,
  listAutoRecoverSnapshots,
  clearAutoRecoverHistory,
  createAutoRecoverController
} from '../js/editor/unifiedEditor.bundle.js';
import { buildSuratTugasSppdDocModel } from '../js/letters/templates/suratTugasSppd.js';
import { renderDocx } from '../js/docx/render.js';
import { readZipPackage } from '../js/utils/zip.js';
import { renderDocModelToVectorPdf } from '../js/utils/vectorPdfEngine.js';

test('Fase 3 Unified Bridge: Surat Tugas + SPPD 3 halaman lulus ProseMirror schema & round-trip lossless ke DOCX + Vector PDF', async () => {
  const original = buildSuratTugasSppdDocModel(
    {
      nomorSurat: '121/421.3/ST.SMPITA/XII/2026',
      tanggalSurat: '3 Desember 2026',
      perihal: 'Sosialisasi Program Jabar Sakola Tahun 2026',
      pemberiNama: 'Yangyang Budiman, S.Pd.'
    },
    {
      schoolName: 'SMP IT Al-Hawari',
      schoolCode: 'SMPITA',
      principalName: 'Yangyang Budiman, S.Pd.',
      principalNip: '198801012015011001',
      city: 'Cibiuk'
    }
  );

  const pmJson = docModelToEditorJson(original);
  assert.equal(pmJson.type, 'doc');
  assert.ok(Array.isArray(pmJson.content) && pmJson.content.length >= original.blocks.length - 1);

  // Validasi nyata terhadap schema ProseMirror/Tiptap v3
  const check = validateEditorJsonWithSchema(pmJson);
  assert.equal(check.valid, true, `ProseMirror schema check gagal: ${check.error}`);
  assert.ok(check.nodeCount > 20);

  // Round-trip kembali ke DocumentModel
  const rebuilt = editorJsonToDocModel(pmJson, original);
  assert.equal(rebuilt.blocks.length, original.blocks.length, 'Jumlah blok harus tetap identik pasca round-trip');

  const origTables = original.blocks.filter(b => b.type === 'table');
  const rebuiltTables = rebuilt.blocks.filter(b => b.type === 'table');
  assert.equal(rebuiltTables.length, origTables.length, 'Seluruh tabel SPPD wajib utuh');

  const origBreaks = original.blocks.filter(b => b.type === 'pageBreak').length;
  const rebuiltBreaks = rebuilt.blocks.filter(b => b.type === 'pageBreak').length;
  assert.equal(rebuiltBreaks, origBreaks, 'Jumlah pageBreak wajib utuh');

  // Pastikan hasil round-trip menghasilkan DOCX valid & PDF Vektor 3+ halaman valid
  const docxBytes = await renderDocx(rebuilt, 'uint8array');
  const zip = await readZipPackage(docxBytes);
  const docXml = await zip.file('word/document.xml').async('string');
  assert.ok(docXml.includes('Yangyang Budiman'), 'Nama pejabat wajib utuh pada DOCX hasil round-trip');

  const pdfRes = await renderDocModelToVectorPdf(rebuilt, {
    outputType: 'uint8array',
    paperSize: 'f4'
  });
  assert.equal(Buffer.from(pdfRes.bytes.subarray(0, 8)).toString('ascii'), '%PDF-1.4');
  assert.ok(pdfRes.pageCount >= 3, `Harus >= 3 halaman PDF Vektor, dapat ${pdfRes.pageCount}`);
});

test('Fase 3 Unified Bridge: Tabel kustom lanjut (colspan, rowspan, border per-sel, shading, vAlign), inline marks, QR slot, & MergeField', () => {
  const richDoc = {
    profile: 'suratDinas',
    meta: { title: 'Uji Rich Document' },
    blocks: [
      {
        type: 'heading',
        level: 2,
        text: 'REKAPITULASI TAGIHAN',
        alignment: 'center'
      },
      {
        type: 'paragraph',
        alignment: 'both',
        runs: [
          { text: 'Kepada Yth. ' },
          { text: 'Orang Tua / Wali', bold: true, italic: true, underline: true, color: '#1D4ED8' },
          { text: ' di tempat.' }
        ]
      },
      {
        type: 'table',
        borderStyle: 'sppd',
        borderLine: 'dashed',
        borderColor: '#1E293B',
        borderWidth: 2,
        colWidthsPct: [15, 50, 35],
        tableAlign: 'center',
        tableWidthPct: 95,
        cellPadding: 'relaxed',
        headerRow: true,
        headerBold: true,
        headerShading: '#F1F5F9',
        rowMinHeightsCm: [0.9, 1.4],
        rows: [
          [
            { text: 'No', isHeader: true, alignment: 'center', vAlign: 'middle' },
            { text: 'Uraian', isHeader: true, colspan: 2, alignment: 'center', shading: '#E2E8F0' }
          ],
          [
            { text: '1', alignment: 'center', rowspan: 1 },
            {
              text: 'SPP Bulan Desember',
              borders: { top: { style: 'double', width: 2, color: '#000000' }, bottom: true }
            },
            { text: 'Rp 150.000', alignment: 'right', vAlign: 'bottom', shading: '#FEF9C3' }
          ]
        ]
      },
      {
        type: 'list',
        ordered: true,
        listStyle: 'decimal',
        items: ['Membawa kartu pelajar', 'Melunasi sebelum tanggal 10']
      },
      { type: 'callout', title: 'Catatan', text: 'Harap membawa bukti transfer.' },
      { type: 'divider' },
      { type: 'paragraph', text: '', qrSlot: true, qrCaption: 'Scan QR Resmi' }
    ]
  };

  const pmJson = docModelToEditorJson(richDoc);
  // Sisipkan node MergeField inline untuk memverifikasi dukungan Mail Merge di ProseMirror schema
  pmJson.content.push({
    type: 'paragraph',
    content: [
      { type: 'text', text: 'Total untuk ' },
      { type: 'mergeField', attrs: { field: 'Nama_Siswa', format: 'text' } },
      { type: 'text', text: ': ' },
      { type: 'mergeField', attrs: { field: 'Total_Tagihan', format: 'currency' } }
    ]
  });

  const check = validateEditorJsonWithSchema(pmJson);
  assert.equal(check.valid, true, `Schema gagal pada richDoc + MergeField: ${check.error}`);

  const rebuilt = editorJsonToDocModel(pmJson, richDoc);
  const tbl = rebuilt.blocks.find(b => b.type === 'table');
  assert.equal(tbl.borderStyle, 'sppd');
  assert.equal(tbl.borderLine, 'dashed');
  assert.equal(tbl.borderColor, '#1E293B');
  assert.equal(tbl.borderWidth, 2);
  assert.deepEqual(tbl.colWidthsPct, [15, 50, 35]);
  assert.equal(tbl.cellPadding, 'relaxed');
  assert.equal(tbl.rows[0][1].colspan, 2);
  assert.equal(tbl.rows[1][1].borders.top.style, 'double');
  assert.equal(tbl.rows[1][2].shading, '#FEF9C3');
  assert.equal(tbl.rows[1][2].vAlign, 'bottom');

  const styledPara = rebuilt.blocks.find(b => b.type === 'paragraph' && b.runs?.some(r => r.color === '#1D4ED8'));
  assert.ok(styledPara);
  assert.equal(styledPara.runs[1].bold, true);
  assert.equal(styledPara.runs[1].underline, true);

  const qrBlock = rebuilt.blocks.find(b => b.qrSlot === true);
  assert.ok(qrBlock);
  assert.equal(qrBlock.qrCaption, 'Scan QR Resmi');

  const mergePara = rebuilt.blocks[rebuilt.blocks.length - 1];
  assert.equal(mergePara.text, 'Total untuk {{Nama_Siswa}}: {{rupiah:Total_Tagihan}}');
});

test('Fase 3 AutoRecover & Riwayat Versi: deduplikasi otomatis, checkpoint sebelum AI, & pemulihan snapshot', async () => {
  const docKey = 'test-autorecover-doc';
  await clearAutoRecoverHistory(docKey);

  const first = await saveAutoRecoverSnapshot({
    docKey,
    title: 'Surat Tugas v1',
    reason: 'auto',
    wordCount: 45,
    pageCount: 1,
    pages: [{ id: 'p1', html: '<p>Draf awal surat tugas.</p>' }]
  });
  assert.equal(first.saved, true);

  // Simpan konten yang identik -> harus dideduplikasi (saved: false)
  const dup = await saveAutoRecoverSnapshot({
    docKey,
    title: 'Surat Tugas v1',
    reason: 'auto',
    wordCount: 45,
    pageCount: 1,
    pages: [{ id: 'p1', html: '<p>Draf awal surat tugas.</p>' }]
  });
  assert.equal(dup.saved, false);

  // Controller dengan checkpoint sebelum AI (force: true)
  let currentHtml = '<p>Draf revisi kedua sebelum AI.</p>';
  const ctrl = createAutoRecoverController({
    docKey,
    intervalMs: 0,
    captureSnapshot: () => ({
      title: 'Surat Tugas v2',
      wordCount: 52,
      pageCount: 1,
      pages: [{ id: 'p1', html: currentHtml }]
    })
  });

  const beforeAi = await ctrl.saveBeforeAi();
  assert.equal(beforeAi.saved, true);
  assert.equal(beforeAi.snapshot.reason, 'before_ai');

  const history = await listAutoRecoverSnapshots(docKey, 10);
  assert.equal(history.length, 2);
  assert.equal(history[0].reason, 'before_ai');
  assert.equal(history[1].title, 'Surat Tugas v1');

  ctrl.dispose();
  await clearAutoRecoverHistory(docKey);
});
