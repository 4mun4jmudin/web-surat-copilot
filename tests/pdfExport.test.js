/**
 * pdfExport.test.js - Pengujian generator PDF multi-halaman (A4 & F4) dengan verifikasi pdfjs-dist
 */

import test from 'node:test';
import assert from 'node:assert/strict';
import { DOMParser } from '@xmldom/xmldom';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.mjs';
import {
  buildPdfFromJpegPages,
  prepareValidXhtmlSheetForSvg,
  buildPageSvgMarkup
} from '../js/utils/pdfExport.js';

// Byte JPEG SOF0 valid minimal 1x1 pixel (#FFFFFF)
const MINIMAL_JPEG_BASE64 =
  '/9j/4AAQSkZJRgABAQEASABIAAD/2wBDAP//////////////////////////////////////////////////////////////////////////////////////wgALCAABAAEBAREA/8QAFBABAAAAAAAAAAAAAAAAAAAAAP/aAAgBAQABPxA=';

function decodeBase64Bytes(b64) {
  return new Uint8Array(Buffer.from(b64, 'base64'));
}

test('buildPdfFromJpegPages generates valid multi-page A4 & F4 PDF readable by pdfjs-dist', async () => {
  const jpegBytes = decodeBase64Bytes(MINIMAL_JPEG_BASE64);
  const pdfBytes = buildPdfFromJpegPages([
    { jpegBytes, widthPx: 1240, heightPx: 1754, paperSize: 'a4', orientation: 'portrait' },
    { jpegBytes, widthPx: 1269, heightPx: 1948, paperSize: 'f4', orientation: 'portrait' }
  ], 'uint8array');

  assert.ok(pdfBytes instanceof Uint8Array);
  const header = Buffer.from(pdfBytes.slice(0, 8)).toString('latin1');
  assert.ok(header.startsWith('%PDF-1.4'), `Header PDF tidak valid: ${header}`);

  const loadingTask = pdfjsLib.getDocument({ data: pdfBytes, verbosity: 0 });
  const pdfDoc = await loadingTask.promise;
  assert.equal(pdfDoc.numPages, 2, 'PDF harus berisi tepat 2 halaman');

  const p1 = await pdfDoc.getPage(1);
  const vp1 = p1.getViewport({ scale: 1 });
  assert.ok(Math.abs(vp1.width - 595.28) < 1, `Lebar A4 harus ~595.28pt, terbaca ${vp1.width}`);
  assert.ok(Math.abs(vp1.height - 841.89) < 1, `Tinggi A4 harus ~841.89pt, terbaca ${vp1.height}`);

  const p2 = await pdfDoc.getPage(2);
  const vp2 = p2.getViewport({ scale: 1 });
  assert.ok(Math.abs(vp2.width - 609.45) < 1, `Lebar F4 harus ~609.45pt, terbaca ${vp2.width}`);
  assert.ok(Math.abs(vp2.height - 935.43) < 1, `Tinggi F4 harus ~935.43pt, terbaca ${vp2.height}`);
  await pdfDoc.destroy();

  const blob = buildPdfFromJpegPages([{ jpegBytes, widthPx: 10, heightPx: 10, paperSize: 'a4' }], 'blob');
  assert.equal(blob.type, 'application/pdf');
  assert.ok(blob.size > 200);

  assert.throws(() => buildPdfFromJpegPages([], 'uint8array'));
});

test('prepareValidXhtmlSheetForSvg & buildPageSvgMarkup emit strict valid SVG XML without parser errors', async () => {
  const dirtyHtml = `
    <div class="smart-paper-sheet">
      <style>.x > .y { color: red; }</style>
      <p>Yth.&nbsp;Bapak/Ibu &ndash; Sekolah<br>Jl. Raya<hr></p>
      <o:p v:shapes="x">Teks MS Word</o:p>
      <img src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==" alt="qr">
    </div>
  `;
  const xhtml = await prepareValidXhtmlSheetForSvg(dirtyHtml);
  assert.equal(xhtml.includes('<o:p'), false, 'Tag namespaced Word o:p harus dibersihkan');
  assert.equal(xhtml.includes('&nbsp;'), false, 'Entitas &nbsp; tidak boleh tersisa mentah');
  assert.equal(xhtml.includes('.x > .y'), false, 'Embedded style HTML harus dibersihkan');

  const svgMarkup = buildPageSvgMarkup({ xhtmlSheet: xhtml, pCssW: 813, pCssH: 1247 });
  const xmlErrors = [];
  const parser = new DOMParser({
    onError: (level, msg) => xmlErrors.push(`${level}: ${msg}`)
  });
  const doc = parser.parseFromString(svgMarkup, 'image/svg+xml');
  assert.equal(doc.documentElement.nodeName, 'svg');
  assert.deepEqual(xmlErrors, [], `SVG XML harus 100% valid tanpa error parser, terbaca: ${xmlErrors.join('; ')}`);
});
