import { test } from 'node:test';
import assert from 'node:assert/strict';
import { renderDocx, getProfile } from '../js/docx/render.js';
import { readZipPackage } from '../js/utils/zip.js';
import { samplePklDocument } from '../js/model/sample.js';
import { parseSmartPageHtmlToBlocks, docModelToSmartPages } from '../js/ui/smartWordCanvas.js';
import { normalizePageSetupOptions } from '../js/letters/wordFormat.js';

test('Renderer DOCX: Profil PKL, Skripsi, Jurnal terdefinisi dengan ukuran A4', () => {
  const pkl = getProfile('pkl');
  const skripsi = getProfile('skripsi');
  const jurnal = getProfile('jurnal');

  assert.equal(pkl.page.width, 11906);
  assert.equal(pkl.page.height, 16838);
  assert.equal(skripsi.page.width, 11906);
  assert.equal(jurnal.page.width, 11906);
});

test('Renderer DOCX: Menghasilkan paket berkas .docx lengkap (Mode A)', async () => {
  const docxUint8 = await renderDocx(samplePklDocument, 'uint8array');
  assert.ok(docxUint8 instanceof Uint8Array);
  assert.ok(docxUint8.length > 500);

  // Verifikasi isi ZIP
  const zip = await readZipPackage(docxUint8);
  
  // Pastikan struktur OOXML wajib ada
  const requiredFiles = [
    '[Content_Types].xml',
    '_rels/.rels',
    'word/_rels/document.xml.rels',
    'word/document.xml',
    'word/styles.xml',
    'word/numbering.xml',
    'word/settings.xml',
    'word/footer1.xml',
    'word/footer2.xml'
  ];

  for (const filename of requiredFiles) {
    const file = zip.file(filename);
    assert.ok(file, `File ${filename} harus ada di dalam arsip docx`);
  }

  // Periksa konten XML word/document.xml
  const documentXml = await zip.file('word/document.xml').async('text');
  assert.match(documentXml, /<w:document/);
  assert.match(documentXml, /<w:pStyle w:val="Heading1"/);
  assert.match(documentXml, /TOC/);
  assert.match(documentXml, /SEQ Gambar/);
  assert.match(documentXml, /SEQ Tabel/);
  assert.match(documentXml, /<w:tbl/);
  assert.match(documentXml, /<w:sectPr/);
});

// 1x1 transparent PNG Data URL valid untuk uji embed gambar
const TINY_PNG_DATA_URL = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

test('Word Pro HTML <-> DocModel <-> DOCX: menyematkan gambar, garis, kotak catatan, coret & warna sorotan', async () => {
  const sampleHtml = `
    <p>Paragraf pembuka dengan <s>teks dicoret</s> dan <span style="color: #dc2626; background-color: rgb(254, 240, 138)">sorotan penting</span>.</p>
    <hr class="doc-divider-line is-double">
    <blockquote class="doc-callout-box">Catatan penting untuk wali kelas.</blockquote>
    <figure class="doc-img-block align-center has-border" data-block-type="image" data-align="center" data-width-cm="8.5" data-height-cm="5.2" data-border="1" data-caption="Lampiran Foto Kegiatan">
      <div class="doc-img-frame" style="width:8.5cm;"><img src="${TINY_PNG_DATA_URL}" alt="Foto"/></div>
      <figcaption class="doc-img-caption">Lampiran Foto Kegiatan</figcaption>
    </figure>
  `;

  const parsedBlocks = parseSmartPageHtmlToBlocks(sampleHtml);
  assert.ok(parsedBlocks.some(b => b.type === 'paragraph' && b.runs.some(r => r.strike) && b.runs.some(r => r.color === 'DC2626' && r.highlight === 'FEF08A')));
  assert.ok(parsedBlocks.some(b => b.type === 'divider' && b.double === true));
  assert.ok(parsedBlocks.some(b => b.type === 'callout'));
  const imgBlk = parsedBlocks.find(b => b.type === 'image');
  assert.ok(imgBlk);
  assert.equal(imgBlk.src, TINY_PNG_DATA_URL);
  assert.equal(imgBlk.widthCm, 8.5);
  assert.equal(imgBlk.caption, 'Lampiran Foto Kegiatan');
  assert.equal(imgBlk.border, true);

  // Round-trip balik ke Smart Pages HTML
  const roundTrip = docModelToSmartPages({ blocks: parsedBlocks });
  assert.match(roundTrip.pages[0].html, /<figure class="doc-img-block/);
  assert.match(roundTrip.pages[0].html, /<hr class="doc-divider-line is-double">/);
  assert.match(roundTrip.pages[0].html, /<blockquote class="doc-callout-box">/);
  assert.match(roundTrip.pages[0].html, /<s>teks dicoret<\/s>/);

  // Render ke OOXML .docx & verifikasi media ZIP
  const docxBytes = await renderDocx({ profile: 'suratDinas', blocks: parsedBlocks }, 'uint8array');
  const zip = await readZipPackage(docxBytes);
  assert.ok(zip.file('word/media/dyn_img_1.png'), 'Gambar sisipan harus tersimpan ke word/media/dyn_img_1.png');
  const relsXml = await zip.file('word/_rels/document.xml.rels').async('text');
  assert.match(relsXml, /rIdDynImg_1/);
  const docXml = await zip.file('word/document.xml').async('text');
  assert.match(docXml, /r:embed="rIdDynImg_1"/);
  assert.match(docXml, /<w:strike\/>/);
  assert.match(docXml, /w:color w:val="DC2626"/);
  assert.match(docXml, /w:fill="FEF08A"/);
  assert.match(docXml, /<w:pBdr>\s*<w:bottom w:val="double"/);
  assert.match(docXml, /Lampiran Foto Kegiatan/);
});

test('Renderer DOCX & PageSetup: menyematkan Header Kustom, Footer Kustom & Watermark VML diagonal ke OOXML', async () => {
  const norm = normalizePageSetupOptions({
    headerFooter: {
      headerText: 'DOKUMEN MUTU SEKOLAH',
      headerAlign: 'right',
      footerText: 'RAHASIA TATA USAHA',
      footerAlign: 'left',
      showOnFirstPage: true
    },
    watermark: {
      enabled: true,
      text: 'DRAFT',
      color: '#64748B',
      opacity: 0.2
    }
  });
  assert.equal(norm.headerFooter.headerText, 'DOKUMEN MUTU SEKOLAH');
  assert.equal(norm.watermark.enabled, true);
  assert.equal(norm.watermark.text, 'DRAFT');

  const docxBytes = await renderDocx({
    profile: 'suratDinas',
    meta: { title: 'Uji Header Footer Watermark DOCX' },
    headerFooter: norm.headerFooter,
    watermark: norm.watermark,
    blocks: [
      { type: 'paragraph', runs: [{ text: 'Isi surat uji header footer dan watermark.' }] }
    ]
  }, 'uint8array');

  const zip = await readZipPackage(docxBytes);
  const header1 = await zip.file('word/header1.xml').async('text');
  const footer1 = await zip.file('word/footer1.xml').async('text');
  const footer2 = await zip.file('word/footer2.xml').async('text');
  const docXml = await zip.file('word/document.xml').async('text');
  assert.match(header1, /DOKUMEN MUTU SEKOLAH/);
  assert.match(header1, /PowerPlusWaterMarkObject1/);
  assert.match(header1, /string="DRAFT"/);
  assert.match(footer1, /RAHASIA TATA USAHA/);
  assert.match(footer2, /RAHASIA TATA USAHA/);
  assert.match(docXml, /w:headerReference/);
});

