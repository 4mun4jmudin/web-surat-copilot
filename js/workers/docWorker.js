/**
 * docWorker.js - Dedicated ES Module Web Worker untuk pemrosesan berat AI DocBuilder.
 * Menjalankan operasi CPU-intensif di background thread agar UI & editor tetap 60 FPS:
 * 1. `batch_vector_pdf`: Render PDF Vektor Murni massal (Mail Merge) dengan zero-copy Transferable buffer.
 * 2. `render_docx`: Render 1 file Word (.docx) gabungan skala besar.
 * 3. `batch_docx_zip`: Render puluhan/ratusan .docx terpisah lalu mengompresinya ke 1 paket .zip.
 * 4. `parse_spreadsheet`: Parsing file Excel (.xlsx) / CSV / TSV ukuran besar di luar main thread.
 */

import { renderDocModelToVectorPdf, renderBatchDocModelsToVectorPdf } from '../utils/vectorPdfEngine.js';
import { renderDocx } from '../docx/render.js';
import { createZipPackage } from '../utils/zip.js';
import { parseSpreadsheetInput } from '../letters/mailMerge.js';

let jsZipReadyPromise = null;

async function ensureWorkerJsZip() {
  if (globalThis.JSZip) return globalThis.JSZip;
  if (!jsZipReadyPromise) {
    jsZipReadyPromise = (async () => {
      // Di Browser Module Worker, vendor/jszip.min.js mendeteksi `self` & menempelkan `self.JSZip`
      // tanpa eval/new Function sehingga 100% patuh terhadap Content-Security-Policy ketat.
      if (typeof self !== 'undefined' && typeof process === 'undefined') {
        await import('../../vendor/jszip.min.js');
      }
      return globalThis.JSZip || null;
    })();
  }
  return jsZipReadyPromise;
}

function sendProgress(id, info = {}) {
  self.postMessage({
    id,
    type: 'progress',
    done: Number(info.done || 0),
    total: Number(info.total || 0),
    stage: info.stage || '',
    detail: info.detail || ''
  });
}

function toExactArrayBuffer(uint8) {
  if (!(uint8 instanceof Uint8Array)) return new Uint8Array(0).buffer;
  if (uint8.byteOffset === 0 && uint8.byteLength === uint8.buffer.byteLength) {
    return uint8.buffer;
  }
  return uint8.buffer.slice(uint8.byteOffset, uint8.byteOffset + uint8.byteLength);
}

self.addEventListener('message', async (event) => {
  const msg = event?.data || {};
  const { id, task, payload = {} } = msg;
  if (!id || !task) return;

  try {
    if (task === 'ping') {
      await ensureWorkerJsZip();
      self.postMessage({
        id,
        type: 'result',
        data: { ok: true, hasJsZip: Boolean(globalThis.JSZip) }
      });
      return;
    }

    if (task === 'batch_vector_pdf') {
      const entries = Array.isArray(payload.entries) ? payload.entries : [];
      const res = await renderBatchDocModelsToVectorPdf(entries, {
        outputType: 'uint8array',
        onProgress: ({ done, total }) => {
          sendProgress(id, {
            done,
            total,
            stage: done >= total ? 'finalize' : 'render',
            detail: `Menyusun PDF Vektor ${done} dari ${total} surat...`
          });
        }
      });
      const buf = toExactArrayBuffer(res.bytes);
      self.postMessage(
        {
          id,
          type: 'result',
          data: {
            buffer: buf,
            pageCount: res.pageCount,
            sizeBytes: res.sizeBytes
          }
        },
        [buf]
      );
      return;
    }

    if (task === 'render_docx') {
      await ensureWorkerJsZip();
      const docModel = payload.docModel;
      if (!docModel) throw new Error('docModel kosong untuk render_docx.');
      sendProgress(id, { done: 0, total: 1, stage: 'render', detail: 'Menyusun XML Word (.docx)...' });
      const bytes = await renderDocx(docModel, 'uint8array');
      const buf = toExactArrayBuffer(bytes);
      sendProgress(id, { done: 1, total: 1, stage: 'finalize', detail: 'Berkas Word siap.' });
      self.postMessage(
        {
          id,
          type: 'result',
          data: {
            buffer: buf,
            sizeBytes: bytes.byteLength
          }
        },
        [buf]
      );
      return;
    }

    if (task === 'batch_docx_zip') {
      await ensureWorkerJsZip();
      const items = Array.isArray(payload.items) ? payload.items : [];
      const total = items.length;
      if (total === 0) throw new Error('Daftar dokumen ZIP kosong.');

      const zipFiles = {};
      for (let i = 0; i < total; i++) {
        const item = items[i];
        const fileName = item?.fileName || `Dokumen_${i + 1}.docx`;
        zipFiles[fileName] = await renderDocx(item.docModel, 'uint8array');
        if (i === 0 || i % 3 === 2 || i === total - 1) {
          sendProgress(id, {
            done: i + 1,
            total,
            stage: 'render',
            detail: `Menyusun berkas Word ${i + 1} dari ${total}...`
          });
        }
      }

      sendProgress(id, {
        done: total,
        total,
        stage: 'compress',
        detail: 'Mengompresi arsip ZIP...'
      });
      const zipBytes = await createZipPackage(zipFiles, 'uint8array');
      const buf = toExactArrayBuffer(zipBytes);
      self.postMessage(
        {
          id,
          type: 'result',
          data: {
            buffer: buf,
            fileCount: total,
            sizeBytes: zipBytes.byteLength
          }
        },
        [buf]
      );
      return;
    }

    if (task === 'batch_pdf_zip') {
      await ensureWorkerJsZip();
      const items = Array.isArray(payload.items) ? payload.items : [];
      const total = items.length;
      if (total === 0) throw new Error('Daftar dokumen PDF ZIP kosong.');

      const zipFiles = {};
      let totalPages = 0;
      for (let i = 0; i < total; i++) {
        const item = items[i];
        const fileName = item?.fileName || `Surat_${i + 1}.pdf`;
        const pdfRes = await renderDocModelToVectorPdf(item.docModel, {
          ...(item.options || {}),
          outputType: 'uint8array'
        });
        zipFiles[fileName] = pdfRes.bytes;
        totalPages += pdfRes.pageCount || 1;
        if (i === 0 || i % 3 === 2 || i === total - 1) {
          sendProgress(id, {
            done: i + 1,
            total,
            stage: 'render',
            detail: `Menyusun PDF Vektor ${i + 1} dari ${total}...`
          });
        }
      }

      sendProgress(id, {
        done: total,
        total,
        stage: 'compress',
        detail: 'Mengompresi arsip ZIP PDF...'
      });
      const zipBytes = await createZipPackage(zipFiles, 'uint8array');
      const buf = toExactArrayBuffer(zipBytes);
      self.postMessage(
        {
          id,
          type: 'result',
          data: {
            buffer: buf,
            fileCount: total,
            totalPages,
            sizeBytes: zipBytes.byteLength
          }
        },
        [buf]
      );
      return;
    }

    if (task === 'parse_spreadsheet') {
      const fileName = String(payload.fileName || 'data.csv');
      const isBinary = Boolean(payload.buffer);
      if (isBinary) {
        await ensureWorkerJsZip();
      }
      const input = isBinary ? new Uint8Array(payload.buffer) : String(payload.text || '');
      const parsed = await parseSpreadsheetInput(input, fileName);
      self.postMessage({
        id,
        type: 'result',
        data: { parsed }
      });
      return;
    }

    throw new Error(`Tugas worker tidak dikenal: ${task}`);
  } catch (err) {
    self.postMessage({
      id,
      type: 'error',
      message: err?.message || 'Terjadi kesalahan pada background worker.'
    });
  }
});
