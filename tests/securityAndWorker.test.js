/**
 * tests/securityAndWorker.test.js - Pengujian Fase 2:
 * 1. Otentikasi wajib POST /verify-letter & segel kriptografi HMAC-SHA256 + deteksi tamper.
 * 2. Brute-force rate limiter login pada workspace.mjs & segel HMAC saat pengesahan surat keluar.
 * 3. Sanitasi HTML anti-XSS ketat (htmlSanitizer.js) sekaligus menjaga 100% struktur tabel/QR/Kop.
 * 4. Dedicated Web Worker orchestrator (workerClient.js) untuk PDF Vektor massal, DOCX, ZIP, & Excel + AbortSignal.
 * 5. Validasi header keamanan HTTP & CSP pada netlify.toml dan _headers.
 */

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';

import { handleWorkspaceRequest } from '../netlify/functions/workspace.mjs';
import { handleVerifyRequest } from '../netlify/functions/verify-letter.mjs';
import { buildVerificationCardHtml } from '../js/ui/verifyView.js';
import {
  sanitizeDocumentHtml,
  sanitizePastedHtml,
  sanitizeInlineStyle,
  sanitizeSafeUrl
} from '../js/utils/htmlSanitizer.js';
import { DEFAULT_KOP_DATA_URL } from '../js/letters/defaultKop.js';
import { buildSuratTugasSppdDocModel } from '../js/letters/templates/suratTugasSppd.js';
import { buildSampleXlsxBytes } from '../js/letters/mailMerge.js';
import { readZipPackage } from '../js/utils/zip.js';
import {
  runBatchVectorPdfInWorker,
  runRenderDocxInWorker,
  runBatchDocxZipInWorker,
  runBatchPdfZipInWorker,
  runParseSpreadsheetInWorker
} from '../js/workers/workerClient.js';
import { buildLetterSignatureXml } from '../js/letters/builder.js';
import { renderRichTableXml } from '../js/docx/render.js';

function createMockBlobStore() {
  const data = new Map();
  return {
    _rawMap: data,
    async get(key, opts = {}) {
      if (!data.has(key)) return null;
      const val = data.get(key);
      if (opts.type === 'json') {
        return JSON.parse(JSON.stringify(val));
      }
      return typeof val === 'string' ? val : JSON.stringify(val);
    },
    async setJSON(key, value, opts = {}) {
      if (opts.onlyIfNew && data.has(key)) {
        return { modified: false };
      }
      data.set(key, JSON.parse(JSON.stringify(value)));
      return { modified: true, etag: String(Date.now()) };
    },
    async delete(key) {
      data.delete(key);
    }
  };
}

const TEST_ENV = {
  AUTH_SESSION_SECRET: 'fase2-security-test-secret-64chars-abcdefghijklmnopqrstuvwxyz99',
  INITIAL_ADMIN_PASSWORD: 'TestAdmin#Pass1',
  INITIAL_KEPSEK_PASSWORD: 'TestKepsek#Pass2',
  INITIAL_TU_PASSWORD: 'TestTu#Pass3'
};

async function callWorkspace({ wsStore, verifyStore, method = 'GET', action = '', token = '', body = null, headersExtra = {} }) {
  const headers = { ...headersExtra };
  if (token) headers['Authorization'] = `Bearer ${token}`;
  if (body) headers['Content-Type'] = 'application/json';
  const req = new Request(`https://copilot-dokumen-alhawari.netlify.app/api/workspace?action=${encodeURIComponent(action)}`, {
    method,
    headers,
    body: body ? JSON.stringify(body) : undefined
  });
  return handleWorkspaceRequest(req, {
    workspaceStoreFactory: () => wsStore,
    verificationStoreFactory: () => verifyStore,
    env: TEST_ENV
  });
}

test('Fase 2 Security: POST /verify-letter dengan requireAuth menolak anonim/token palsu dan menyegel HMAC-SHA256 saat login sah', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();

  const verifyCtx = { requireAuth: true, wsStoreFactory: () => wsStore, env: TEST_ENV };

  // 1. Anonim tanpa Bearer token -> wajib 401
  const anonReq = new Request('https://copilot-dokumen-alhawari.netlify.app/api/verify-letter', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      verificationId: 'SMKIT-2026-KET-ANON0001',
      manageToken: 'manage-token-anon-123456',
      nomorSurat: '001/KET/SMK/2026',
      perihal: 'Uji Anonim',
      signerName: 'Drs. H. Ahmad'
    })
  });
  const anonRes = await handleVerifyRequest(anonReq, verifyCtx, () => verifyStore);
  assert.equal(anonRes.status, 401);

  // 2. Token palsu -> wajib 401
  const fakeReq = new Request('https://copilot-dokumen-alhawari.netlify.app/api/verify-letter', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      'Authorization': 'Bearer fake.invalid.token'
    },
    body: JSON.stringify({
      verificationId: 'SMKIT-2026-KET-FAKE0001',
      manageToken: 'manage-token-fake-123456',
      nomorSurat: '001/KET/SMK/2026',
      perihal: 'Uji Palsu',
      signerName: 'Drs. H. Ahmad'
    })
  });
  const fakeRes = await handleVerifyRequest(fakeReq, verifyCtx, () => verifyStore);
  assert.equal(fakeRes.status, 401);

  // 3. Login sebagai admin untuk memperoleh token sesi sah
  const loginRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'login',
    body: { username: 'admin', password: TEST_ENV.INITIAL_ADMIN_PASSWORD }
  });
  assert.equal(loginRes.status, 200);
  const loginJson = await loginRes.json();
  assert.ok(loginJson.token);

  // 4. POST dengan token sah -> 201 + segel HMAC-SHA256 & docFingerprint
  const validId = 'SMKIT-2026-KET-HMAC0001';
  const authPostReq = new Request('https://copilot-dokumen-alhawari.netlify.app/api/verify-letter', {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      'Authorization': `Bearer ${loginJson.token}`
    },
    body: JSON.stringify({
      verificationId: validId,
      manageToken: 'manage-token-valid-123456',
      nomorSurat: '045/421.5/SMKIT-AH/XII/2026',
      perihal: 'Surat Keterangan Siswa Aktif',
      signerName: 'Ahmad Fauzi, S.Pd., M.Pd.',
      signerRole: 'kepala_sekolah',
      schoolName: 'SMK IT Al-Hawari',
      recipientName: 'Budi Santoso'
    })
  });
  const authPostRes = await handleVerifyRequest(authPostReq, verifyCtx, () => verifyStore);
  assert.equal(authPostRes.status, 201);
  const createdJson = await authPostRes.json();
  assert.equal(createdJson.ok, true);
  assert.equal(createdJson.verification.cryptoVerified, true);
  assert.equal(createdJson.verification.integrityStatus, 'verified');
  assert.match(createdJson.verification.docFingerprint, /^[A-F0-9]{4}(?:-[A-F0-9]{4}){3}$/);
  assert.equal(createdJson.verification.signatureMac, undefined, 'signatureMac rahasia tidak boleh bocor ke publik');

  // 5. GET publik -> verifikasi HMAC-SHA256 valid
  const getReq = new Request(`https://copilot-dokumen-alhawari.netlify.app/api/verify-letter?id=${validId}`);
  const getRes = await handleVerifyRequest(getReq, verifyCtx, () => verifyStore);
  assert.equal(getRes.status, 200);
  const getJson = await getRes.json();
  assert.equal(getJson.ok, true);
  assert.equal(getJson.verification.cryptoVerified, true);
  assert.equal(getJson.verification.integrityStatus, 'verified');
  const verifiedCardHtml = buildVerificationCardHtml(getJson.verification, { isOfflineFallback: false });
  assert.match(verifiedCardHtml, /HMAC-SHA256 VALID/i);
  assert.match(verifiedCardHtml, /Sidik Jari Digital/i);

  // 6. Simulasi manipulasi (tampering) nomor surat di storage -> terdeteksi TAMPERED
  const rawRec = verifyStore._rawMap.get(validId);
  assert.ok(rawRec, 'Record harus tersimpan di key verificationId');
  rawRec.nomorSurat = '999/PALSU/2026';
  const tamperedRes = await handleVerifyRequest(getReq, verifyCtx, () => verifyStore);
  const tamperedJson = await tamperedRes.json();
  assert.equal(tamperedJson.verification.cryptoVerified, false);
  assert.equal(tamperedJson.verification.integrityStatus, 'tampered');
  const tamperedCardHtml = buildVerificationCardHtml(tamperedJson.verification, { isOfflineFallback: false });
  assert.match(tamperedCardHtml, /SEGEL DIGITAL TIDAK COCOK/i);

  // 7. Rekam lama (legacy tanpa signatureMac) -> ditandai legacy secara elegan
  const legacyId = 'SMKIT-2025-KET-OLD00001';
  await verifyStore.setJSON(legacyId, {
    verificationId: legacyId,
    nomorSurat: '010/KET/2025',
    perihal: 'Arsip Lama',
    signerName: 'Kepala Sekolah',
    status: 'sah'
  });
  const legacyRes = await handleVerifyRequest(
    new Request(`https://copilot-dokumen-alhawari.netlify.app/api/verify-letter?id=${legacyId}`),
    verifyCtx,
    () => verifyStore
  );
  const legacyJson = await legacyRes.json();
  assert.equal(legacyJson.verification.integrityStatus, 'legacy');
  assert.equal(legacyJson.verification.cryptoVerified, false);
});

test('Fase 2 Security: Brute-force rate limiter login memblokir setelah 8 kali gagal (429) dan mereset saat berhasil', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();
  const attackerIp = '203.0.113.77';

  for (let i = 1; i <= 8; i++) {
    const res = await callWorkspace({
      wsStore,
      verifyStore,
      method: 'POST',
      action: 'login',
      headersExtra: { 'x-nf-client-connection-ip': attackerIp },
      body: { username: 'tu', password: `SalahBanget#${i}` }
    });
    assert.equal(res.status, 401, `Percobaan gagal ke-${i} harus 401`);
  }

  // Percobaan ke-9 harus diblokir 429 bahkan jika password benar
  const blockedRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'login',
    headersExtra: { 'x-nf-client-connection-ip': attackerIp },
    body: { username: 'tu', password: TEST_ENV.INITIAL_TU_PASSWORD }
  });
  assert.equal(blockedRes.status, 429);
  const blockedJson = await blockedRes.json();
  assert.match(blockedJson.error || '', /terlalu banyak/i);

  // Akun lain dari IP berbeda tetap bisa login normal
  const cleanLogin = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'login',
    headersExtra: { 'x-nf-client-connection-ip': '198.51.100.12' },
    body: { username: 'admin', password: TEST_ENV.INITIAL_ADMIN_PASSWORD }
  });
  assert.equal(cleanLogin.status, 200);
});

test('Fase 2 Security: htmlSanitizer memblokir seluruh vektor XSS namun menjaga 100% tabel SPPD, QR, & Kop Surat', () => {
  const xssPayload = `
    <p>Halo <strong onclick="alert(1)">Budi</strong></p>
    <script>alert('xss1')</script>
    <scr<script>ipt>alert('xss2')</scr</script>ipt>
    <img src="x" onerror="fetch('https://evil.test')">
    <iframe src="https://evil.test"></iframe>
    <svg onload="alert(3)"><script>alert(4)</script></svg>
    <a href="java\tscript:alert(5)" target="_blank">Klik</a>
    <p style="color: red; width: expression(alert(6)); background: url(javascript:alert(7));">Teks</p>
    <img src="data:image/svg+xml;base64,${Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" onload="alert(8)"><script>alert(9)</script></svg>').toString('base64')}" />
    <img src="data:text/html,<script>alert(10)</script>" />
  `;

  const cleaned = sanitizeDocumentHtml(xssPayload);
  assert.doesNotMatch(cleaned, /<script/i);
  assert.doesNotMatch(cleaned, /<iframe/i);
  assert.doesNotMatch(cleaned, /<svg/i);
  assert.doesNotMatch(cleaned, /\bonclick\s*=/i);
  assert.doesNotMatch(cleaned, /\bonerror\s*=/i);
  assert.doesNotMatch(cleaned, /\bonload\s*=/i);
  assert.doesNotMatch(cleaned, /javascript:/i);
  assert.doesNotMatch(cleaned, /expression\s*\(/i);
  assert.doesNotMatch(cleaned, /data:text\/html/i);
  assert.match(cleaned, /<strong>Budi<\/strong>/);

  // Pastikan struktur sah dokumen (tabel SPPD, colspan/rowspan, border preset, QR slot, Kop SVG sah) 100% utuh
  const safeDocHtml = `
    <table class="smart-word-table" data-border-style="all" data-border-color="#000000" data-border-width="1" data-col-widths="25,45,30">
      <colgroup><col style="width: 25%;"><col style="width: 45%;"><col style="width: 30%;"></colgroup>
      <tbody>
        <tr>
          <th colspan="2" data-v-align="middle" data-cell-borders="{&quot;top&quot;:true}">Header</th>
          <td rowspan="2" style="text-align: center; vertical-align: middle;">Kanan</td>
        </tr>
        <tr>
          <td>{{nama_siswa}}</td>
          <td><p class="smart-qr-slot" data-qr-slot="true" data-qr-caption="Scan QR"></p></td>
        </tr>
      </tbody>
    </table>
    <table class="smart-sig-table" data-smart-role="signature" data-sig-layout="dual">
      <tbody><tr><td><img src="${DEFAULT_KOP_DATA_URL}" alt="Kop Surat" class="sheet-kop-image"></td></tr></tbody>
    </table>
  `;

  const sanitizedSafe = sanitizeDocumentHtml(safeDocHtml, { mode: 'document' });
  assert.match(sanitizedSafe, /data-border-style="all"/);
  assert.match(sanitizedSafe, /data-col-widths="25,45,30"/);
  assert.match(sanitizedSafe, /colspan="2"/);
  assert.match(sanitizedSafe, /rowspan="2"/);
  assert.match(sanitizedSafe, /data-qr-slot="true"/);
  assert.match(sanitizedSafe, /data-smart-role="signature"/);
  assert.match(sanitizedSafe, /\{\{nama_siswa\}\}/);
  assert.match(sanitizedSafe, /data:image\/svg\+xml/);

  // Mode paste juga harus menjaga teks & tabel namun membuang atribut id liar
  const pasted = sanitizePastedHtml('<p id="location" onclick="evil()" style="text-align: justify; position: fixed;">Paragraf tempel</p>');
  assert.doesNotMatch(pasted, /id="location"/);
  assert.doesNotMatch(pasted, /onclick=/);
  assert.doesNotMatch(pasted, /position:/);
  assert.match(pasted, /text-align: justify/);
  assert.match(pasted, /Paragraf tempel/);

  assert.equal(sanitizeSafeUrl('https://alhawari.sch.id', 'href'), 'https://alhawari.sch.id');
  assert.equal(sanitizeSafeUrl('javascript:alert(1)', 'href'), '');
  assert.equal(sanitizeInlineStyle('color: #111; behavior: url(x.htc);'), 'color: #111');
});

test('Fase 2 Worker Orchestrator: batch Vector PDF, DOCX, ZIP, & spreadsheet parsing berjalan mulus + mendukung AbortSignal', async () => {
  const model1 = buildSuratTugasSppdDocModel({
    schoolProfile: {
      schoolName: 'SMK IT Al-Hawari',
      schoolCode: 'SMKIT',
      principalName: 'Ahmad Fauzi, S.Pd.',
      city: 'Ciamis'
    },
    formData: {
      nomorSurat: '001/ST/SMK/XII/2026',
      tanggalSurat: '3 Desember 2026',
      perihal: 'Surat Tugas Peserta 1'
    }
  });
  const model2 = buildSuratTugasSppdDocModel({
    schoolProfile: {
      schoolName: 'SMK IT Al-Hawari',
      schoolCode: 'SMKIT',
      principalName: 'Ahmad Fauzi, S.Pd.',
      city: 'Ciamis'
    },
    formData: {
      nomorSurat: '002/ST/SMK/XII/2026',
      tanggalSurat: '3 Desember 2026',
      perihal: 'Surat Tugas Peserta 2'
    }
  });

  // 1. Batch Vector PDF
  const progressEvents = [];
  const pdfRes = await runBatchVectorPdfInWorker({
    entries: [
      { docModel: model1, options: { paperSize: 'f4' } },
      { docModel: model2, options: { paperSize: 'f4' } }
    ],
    onProgress: (p) => progressEvents.push(p)
  });
  assert.ok(pdfRes.bytes instanceof Uint8Array);
  assert.equal(Buffer.from(pdfRes.bytes.subarray(0, 8)).toString('ascii'), '%PDF-1.4');
  assert.ok(pdfRes.pageCount >= 4, `Harus >= 4 halaman untuk 2 paket Surat Tugas+SPPD, dapat ${pdfRes.pageCount}`);
  assert.ok(progressEvents.length >= 2);

  // 2. Single combined DOCX
  const docxRes = await runRenderDocxInWorker({ docModel: model1 });
  assert.ok(docxRes.bytes instanceof Uint8Array && docxRes.bytes.byteLength > 1000);
  const docxZip = await readZipPackage(docxRes.bytes);
  assert.ok(docxZip.file('word/document.xml'));

  // 3. Batch ZIP berisi 2 DOCX terpisah
  const zipProgress = [];
  const zipRes = await runBatchDocxZipInWorker({
    items: [
      { fileName: 'Surat_01.docx', docModel: model1 },
      { fileName: 'Surat_02.docx', docModel: model2 }
    ],
    onProgress: (p) => zipProgress.push(p)
  });
  assert.equal(zipRes.fileCount, 2);
  const outerZip = await readZipPackage(zipRes.bytes);
  assert.ok(outerZip.file('Surat_01.docx'));
  assert.ok(outerZip.file('Surat_02.docx'));
  assert.ok(zipProgress.some(p => p.stage === 'compress'));

  // 3B. Batch ZIP berisi 2 PDF Vektor terpisah per siswa
  const pdfZipProgress = [];
  const pdfZipRes = await runBatchPdfZipInWorker({
    items: [
      { fileName: 'Surat_YULIYANI.pdf', docModel: model1, options: { paperSize: 'f4' } },
      { fileName: 'Surat_AHMAD.pdf', docModel: model2, options: { paperSize: 'f4' } }
    ],
    onProgress: (p) => pdfZipProgress.push(p)
  });
  assert.equal(pdfZipRes.fileCount, 2);
  assert.ok(pdfZipRes.totalPages >= 4);
  const outerPdfZip = await readZipPackage(pdfZipRes.bytes);
  const pdf1Bytes = await outerPdfZip.file('Surat_YULIYANI.pdf').async('uint8array');
  const pdf2Bytes = await outerPdfZip.file('Surat_AHMAD.pdf').async('uint8array');
  assert.equal(Buffer.from(pdf1Bytes.subarray(0, 8)).toString('ascii'), '%PDF-1.4');
  assert.equal(Buffer.from(pdf2Bytes.subarray(0, 8)).toString('ascii'), '%PDF-1.4');
  assert.ok(pdfZipProgress.some(p => p.stage === 'compress'));

  // 4. Parse CSV & XLSX lewat workerClient
  const csvRes = await runParseSpreadsheetInWorker({
    text: 'Nama,Kelas,Nominal\nAni,X RPL,150000\nBudi,XI TKJ,200000',
    fileName: 'tagihan.csv'
  });
  assert.equal(csvRes.parsed.sheets[0].records.length, 2);
  assert.equal(csvRes.parsed.sheets[0].records[0].Nama, 'Ani');

  const sampleXlsx = await buildSampleXlsxBytes();
  const xlsxRes = await runParseSpreadsheetInWorker({
    buffer: sampleXlsx,
    fileName: 'contoh.xlsx'
  });
  assert.ok(xlsxRes.parsed.sheets[0].records.length >= 1);

  // 5. Pembatalan cepat via AbortController
  const ac = new AbortController();
  ac.abort();
  await assert.rejects(
    () => runBatchVectorPdfInWorker({ entries: [{ docModel: model1 }], signal: ac.signal }),
    (err) => err?.name === 'AbortError'
  );
});

test('Fase 2 Security Headers: netlify.toml dan _headers memuat CSP ketat & X-Frame-Options SAMEORIGIN untuk iframe cetak PDF', () => {
  const root = process.cwd();
  const netlifyToml = fs.readFileSync(path.join(root, 'netlify.toml'), 'utf8');
  const headersFile = fs.readFileSync(path.join(root, '_headers'), 'utf8');

  for (const [name, content] of [['netlify.toml', netlifyToml], ['_headers', headersFile]]) {
    assert.match(content, /X-Frame-Options\s*[:=]\s*"?SAMEORIGIN"?/, `${name} wajib SAMEORIGIN agar iframe blob PDF cetak bekerja`);
    assert.match(content, /Content-Security-Policy/, `${name} wajib memiliki Content-Security-Policy`);
    assert.match(content, /worker-src 'self' blob:/, `${name} CSP wajib mengizinkan Dedicated Web Worker`);
    assert.match(content, /frame-src 'self' blob:/, `${name} CSP wajib mengizinkan blob: iframe untuk cetak PDF vektor`);
    assert.match(content, /object-src 'none'/, `${name} CSP wajib memblokir object/plugin`);
    assert.doesNotMatch(content, /'unsafe-eval'/, `${name} CSP tidak boleh mengizinkan unsafe-eval`);
    assert.match(content, /Strict-Transport-Security/, `${name} wajib memiliki HSTS`);
    assert.match(content, /Permissions-Policy/, `${name} wajib memiliki Permissions-Policy`);
  }
});

test('DOCX Layout Fix: Blok TTD lebar penuh fixed-grid anti-justify, QR/TTD floating tidak menimpa nama, & tabel Catatan proporsional', () => {
  const sigXml = buildLetterSignatureXml(
    {
      showLeftAdminSig: true,
      useAdminSigImage: true,
      leftLead: 'Hormat kami',
      leftTitle: 'Bagian Administrasi',
      leftName: 'Tanti Nurkomalasari, S.Pd',
      adminWrapMode: 'behind',
      adminSigWidthCm: 3.1,
      showRightKepsekSig: true,
      city: 'Garut',
      date: '3 Desember 2026',
      title: 'Kepala Sekolah',
      name: 'Dian Nurhamdani, S.Pd.',
      nip: '-',
      signatureMode: 'qr',
      qrWrapMode: 'front',
      qrSizeCm: 2.4
    },
    {
      hasQrImage: true,
      qrRelId: 'rIdQr',
      leftSigRelId: 'rIdSigAdmin',
      printableTwips: 9400
    }
  );

  // 1. Tabel tanda tangan wajib fixed-layout dengan tblGrid & lebar dxa penuh (bukan auto!)
  assert.match(sigXml, /<w:tblLayout w:type="fixed"\/>/);
  assert.match(sigXml, /<w:tblGrid><w:gridCol w:w="\d+"\/><w:gridCol w:w="\d+"\/><w:gridCol w:w="\d+"\/><\/w:tblGrid>/);
  assert.doesNotMatch(sigXml, /<w:tblW w:w="0" w:type="auto"\/>/);
  // 2. Tanggal & nama kanan wajib rata kiri eksplisit (tidak boleh mewarisi justify 'both')
  assert.match(sigXml, /<w:jc w:val="left"\/><w:spacing[^>]*\/><\/w:pPr>\s*<w:r><w:rPr><w:sz w:val="24"\/><\/w:rPr><w:t>Garut, 3 Desember 2026<\/w:t>/);
  // 3. TTD kiri centered pakai <wp:align>center</wp:align> & QR/TTD floating menyisakan tinggi vertikal agar tidak menimpa nama
  assert.match(sigXml, /<wp:align>center<\/wp:align>/);
  const qrSpacingMatch = sigXml.match(/<w:spacing w:before="80" w:after="(\d+)"/);
  assert.ok(qrSpacingMatch && Number(qrSpacingMatch[1]) >= 1000, 'QR floating wajib menyisakan ruang vertikal minimal ~2cm agar tidak menimpa nama');

  // 4. Tabel 2 kolom "Catatan :" tanpa colWidthsPct wajib proporsional (~14% / 86%), BUKAN 50% / 50%!
  const catatanXml = renderRichTableXml(
    {
      type: 'table',
      borderStyle: 'none',
      headerRow: false,
      rows: [
        ['Catatan :', 'Penting: Bagi orang tua/wali peserta didik yang sampai batas waktu yang ditentukan belum dapat melunasi administrasi, agar menghadap ke bagian administrasi sekolah untuk membuat kesepakatan penyelesaian administrasi.']
      ]
    },
    { page: { width: 11906 }, margins: { left: 1418, right: 1134 } }
  );
  const gridCols = [...catatanXml.matchAll(/<w:gridCol w:w="(\d+)"\/>/g)].map(m => Number(m[1]));
  assert.equal(gridCols.length, 2);
  assert.ok(gridCols[0] < 2300, `Kolom "Catatan :" harus sempit (<2300 dxa), dapat ${gridCols[0]}`);
  assert.ok(gridCols[1] > 7000, `Kolom isi Catatan harus lebar (>7000 dxa), dapat ${gridCols[1]}`);
  assert.match(catatanXml, /<w:tblLayout w:type="fixed"\/>/);
});
