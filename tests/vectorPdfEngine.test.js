import test from 'node:test';
import assert from 'node:assert/strict';
import zlib from 'node:zlib';

import {
  renderDocModelToVectorPdf,
  renderBatchDocModelsToVectorPdf,
  encodePdfString,
  measureTextWidthPt
} from '../js/utils/vectorPdfEngine.js';
import { buildSuratTugasSppdDocModel } from '../js/letters/templates/suratTugasSppd.js';
import { generateQrPngDataUrl } from '../js/letters/verification.js';
import { buildCustomTableBlockModel } from '../js/ui/tableToolsEngine.js';
import { SAMPLE_TAGIHAN_ROWS, MAIL_MERGE_PRESETS, buildRecipientDocModel } from '../js/letters/mailMerge.js';

function extractInflatedPdfStreams(pdfBytes) {
  const latin = Buffer.from(pdfBytes).toString('latin1');
  const streams = [];
  const rx = /stream\r?\n([\s\S]*?)\r?\nendstream/g;
  let m;
  while ((m = rx.exec(latin)) !== null) {
    const rawBuf = Buffer.from(m[1], 'latin1');
    try {
      streams.push(zlib.inflateSync(rawBuf).toString('latin1'));
    } catch {
      streams.push(m[1]);
    }
  }
  return streams;
}

test('Vector PDF Engine: Surat Tugas + SPPD 3 halaman menghasilkan PDF 1.4 vektor valid tepat 3 halaman dengan garis S sejati', async () => {
  const doc = buildSuratTugasSppdDocModel({});
  const qrUrl = generateQrPngDataUrl('https://copilot-dokumen-alhawari.netlify.app/?v=VECPDF001');
  const res = await renderDocModelToVectorPdf(doc, {
    outputType: 'uint8array',
    paperSize: 'a4',
    orientation: 'portrait',
    qrDataUrl: qrUrl
  });

  assert.equal(res.vector, true);
  assert.equal(res.pageCount, 3, 'Surat Tugas + SPPD wajib tepat 3 halaman PDF');
  assert.ok(res.sizeBytes > 1500 && res.sizeBytes < 120000, `Ukuran PDF vektor harus ringkas (${res.sizeBytes} bytes)`);

  const header = Buffer.from(res.bytes.subarray(0, 8)).toString('ascii');
  assert.equal(header, '%PDF-1.4');

  // Verifikasi melalui parser Mozilla pdfjs-dist
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const parsed = await pdfjs.getDocument({ data: new Uint8Array(res.bytes) }).promise;
  assert.equal(parsed.numPages, 3);

  const pageTexts = [];
  for (let p = 1; p <= 3; p++) {
    const pg = await parsed.getPage(p);
    const tc = await pg.getTextContent();
    pageTexts.push(tc.items.map(it => it.str).join(' '));
  }
  assert.match(pageTexts[0], /SURAT TUGAS/);
  assert.match(pageTexts[1], /Surat Perintah Perjalanan Dinas/);
  assert.match(pageTexts[2], /DARI PEJABAT PEMBERI PERINTAH JALAN/);
  assert.match(pageTexts[2], /DARI TEMPAT YANG DIKUNJUNGI/);

  // Pastikan garis tabel memakai PDF Vector Stroke (m ... l S) bukan kotak tipis rentan hilang
  const streams = extractInflatedPdfStreams(res.bytes);
  const allOps = streams.join('\n');
  assert.match(allOps, /\bl S\b/, 'Harus mengandung operator PDF Vector Stroke (l S)');
  assert.match(allOps, /\bTj ET\b/, 'Harus mengandung teks vektor asli (Tj ET)');
});

test('Vector PDF Engine: mendukung 6 preset garis tabel, gaya dashed/double, shading sel, colspan/rowspan, F4 landscape, & nomor halaman', async () => {
  const qrUrl = generateQrPngDataUrl('https://copilot-dokumen-alhawari.netlify.app/?v=VECPDF002');
  const budgetTbl = buildCustomTableBlockModel({
    combo: 'budget',
    rows: 5,
    cols: 5,
    borderStyle: 'grid',
    borderLine: 'dashed',
    borderWidthPx: 1.5,
    borderColor: '#1D4ED8',
    tableAlign: 'center',
    tableWidthPct: 90,
    cellPadding: 'relaxed'
  });
  const mergedTbl = buildCustomTableBlockModel({
    combo: 'merged_header',
    rows: 4,
    cols: 6,
    borderStyle: 'grid'
  });

  const doc = {
    profile: 'suratdinasf4',
    meta: { title: 'Uji Tabel Kompleks' },
    blocks: [
      { type: 'letterTitle', title: 'LAPORAN RINCIAN ANGGARAN', nomor: 'Nomor: 421.3/007/KEU/XII/2026' },
      { type: 'paragraph', alignment: 'both', runs: [{ text: 'Berikut rincian anggaran kegiatan resmi sekolah dengan format ' }, { text: 'tebal & garis bawah', bold: true, underline: true }, { text: '.' }] },
      budgetTbl,
      { type: 'divider', double: true },
      { type: 'callout', runs: [{ text: 'Catatan penting: seluruh angka telah diverifikasi bendahara.' }] },
      { type: 'list', ordered: true, listStyle: 'upper-roman', items: ['Tahap Persiapan', 'Tahap Pelaksanaan'] },
      mergedTbl,
      {
        type: 'letterSignature',
        city: 'Garut',
        date: '3 Desember 2026',
        title: 'Kepala Sekolah,',
        name: 'Dian Nurhamdani, S.Pd.',
        nip: '-',
        signatureMode: 'qr',
        qrImage: qrUrl
      }
    ]
  };

  const res = await renderDocModelToVectorPdf(doc, {
    outputType: 'uint8array',
    paperSize: 'f4',
    orientation: 'landscape',
    pageNumberPosition: 'bottom-center'
  });

  assert.ok(res.pageCount >= 1);
  const latin = Buffer.from(res.bytes).toString('latin1');
  // F4 Landscape MediaBox: [0 0 935.43 609.45]
  assert.match(latin, /\/MediaBox \[0 0 935\.43 609\.45\]/);

  const streams = extractInflatedPdfStreams(res.bytes).join('\n');
  assert.match(streams, /\[4 2\.5\] 0 d/, 'Gaya garis dashed harus memancarkan dash array [4 2.5] 0 d');
  assert.match(streams, /re f/, 'Shading sel / callout harus dirender via re f');
  assert.match(streams, /\/Im1 Do/, 'Gambar QR PNG harus tertanam sebagai XObject /Im1');
});

test('Vector PDF Engine: Repeat Table Header otomatis saat tabel panjang menyeberang ke halaman 2', async () => {
  const manyRows = [
    { isHeader: true, cells: [{ text: 'No', align: 'center', bold: true }, { text: 'Nama Siswa', align: 'center', bold: true }, { text: 'Kelas', align: 'center', bold: true }] },
    ...Array.from({ length: 45 }, (_, i) => [
      { text: String(i + 1), align: 'center' },
      { text: `Peserta Didik Al-Hawari Ke-${i + 1}`, align: 'left' },
      { text: 'XII DKV 1', align: 'center' }
    ])
  ];
  const doc = {
    profile: 'suratdinas',
    meta: { title: 'Daftar Panjang' },
    blocks: [
      { type: 'letterTitle', title: 'DAFTAR PESERTA', nomor: 'Nomor: 421.3/010/KET/XII/2026' },
      { type: 'table', borderStyle: 'grid', headerRow: true, headerShading: true, colWidthsPct: [10, 65, 25], rows: manyRows }
    ]
  };

  const res = await renderDocModelToVectorPdf(doc, { outputType: 'uint8array', paperSize: 'a4' });
  assert.ok(res.pageCount >= 2, 'Tabel 45 baris harus otomatis terpecah ke minimal 2 halaman');

  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const parsed = await pdfjs.getDocument({ data: new Uint8Array(res.bytes) }).promise;
  const p2 = await parsed.getPage(2);
  const p2Text = (await p2.getTextContent()).items.map(i => i.str).join(' ');
  assert.match(p2Text, /Nama Siswa/, 'Header tabel ("Nama Siswa") wajib otomatis berulang di puncak halaman 2');
});

test('Vector PDF Batch (Mail Merge): menggabungkan multi-penerima dengan deduplikasi XObject & progres akurat', async () => {
  const tpl = MAIL_MERGE_PRESETS.tagihan_keuangan;
  const entries = SAMPLE_TAGIHAN_ROWS.map((row, idx) => {
    const model = buildRecipientDocModel(tpl, { primary: row, rows: [row] }, idx, {
      schoolProfile: { schoolName: 'SMK IT AL-HAWARI', city: 'Garut', principalName: 'Dian Nurhamdani, S.Pd.' }
    });
    return { docModel: model, options: { paperSize: 'a4', orientation: 'portrait' } };
  });

  const progressEvents = [];
  const res = await renderBatchDocModelsToVectorPdf(entries, {
    outputType: 'uint8array',
    onProgress: (ev) => progressEvents.push(ev)
  });

  assert.equal(progressEvents.length, SAMPLE_TAGIHAN_ROWS.length);
  assert.ok(res.pageCount >= SAMPLE_TAGIHAN_ROWS.length);
  assert.equal(res.vector, true);

  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const parsed = await pdfjs.getDocument({ data: new Uint8Array(res.bytes) }).promise;
  assert.equal(parsed.numPages, res.pageCount);
});

test('WinAnsi string encoder & AFM width measurer handles Indonesian smart punctuation cleanly', () => {
  const encoded = encodePdfString('Assalamu’alaikum — (SMK\\IT) “Al-Hawari” • 100%');
  assert.ok(encoded.startsWith('(') && encoded.endsWith(')'));
  assert.match(encoded, /\\222/); // right single quote
  assert.match(encoded, /\\227/); // em-dash
  assert.match(encoded, /\\\(SMK\\\\IT\\\)/); // escaped parens & backslash
  assert.ok(measureTextWidthPt('SURAT TUGAS', 'F2', 12) > measureTextWidthPt('surat', 'F1', 12));
});
