/**
 * signatureMedia.js - Pengolahan & Validasi Gambar Tanda Tangan Digital Kepala Sekolah
 * Menangani pembersihan latar putih (menjadi transparan PNG), pemangkasan ruang kosong,
 * kompresi aman untuk Cloud & QR Verification, serta validasi Data URL di client & server.
 */

export const MAX_SIGNATURE_DATA_URL_LENGTH = 260_000;

const VALID_SIGNATURE_DATA_URL_RE = /^data:image\/(?:png|jpeg|jpg|webp|svg\+xml)(?:;charset=[^;,]+)?(?:;base64)?,[a-zA-Z0-9+/=_%.,:-]+$/i;

/**
 * Memastikan string data URL tanda tangan aman, valid, dan ukurannya wajar.
 */
export function isValidSignatureDataUrl(value = '') {
  if (typeof value !== 'string') return false;
  const trimmed = value.trim();
  if (!trimmed || trimmed.length > MAX_SIGNATURE_DATA_URL_LENGTH) return false;
  return VALID_SIGNATURE_DATA_URL_RE.test(trimmed);
}

/**
 * Mengembalikan data URL tanda tangan yang tervalidasi atau string kosong jika tidak valid.
 */
export function sanitizeSignatureDataUrl(value = '') {
  if (typeof value !== 'string') return '';
  const trimmed = value.trim();
  return isValidSignatureDataUrl(trimmed) ? trimmed : '';
}

/**
 * Membersihkan latar belakang putih / abu-abu terang menjadi transparan (alpha 0..255 bergradasi halus)
 * dan menghitung kotak batas (bounding box) goresan tanda tangan agar tampil rapi tanpa margin kosong besar.
 * Fungsi murni tanpa DOM sehingga dapat diuji langsung di Node.
 */
export function stripWhiteBackgroundAndTrimImageData(
  rgba,
  width,
  height,
  { removeWhiteBg = true, whiteThreshold = 216, featherRange = 28, padPx = 6 } = {}
) {
  const w = Math.max(1, Number(width) || 1);
  const h = Math.max(1, Number(height) || 1);
  const out = new Uint8ClampedArray(rgba);

  let minX = w;
  let minY = h;
  let maxX = -1;
  let maxY = -1;

  for (let y = 0; y < h; y += 1) {
    for (let x = 0; x < w; x += 1) {
      const idx = (y * w + x) * 4;
      const r = out[idx];
      const g = out[idx + 1];
      const b = out[idx + 2];
      let a = out[idx + 3];

      if (removeWhiteBg && a > 0) {
        const minC = Math.min(r, g, b);
        const maxC = Math.max(r, g, b);
        const chroma = maxC - minC;
        const lum = 0.299 * r + 0.587 * g + 0.114 * b;
        // Hanya hapus piksel netral terang (putih kertas / bayangan abu tipis)
        if (chroma <= 34 && lum >= whiteThreshold) {
          if (lum >= whiteThreshold + featherRange) {
            a = 0;
          } else {
            const ratio = 1 - (lum - whiteThreshold) / Math.max(1, featherRange);
            a = Math.round(a * Math.max(0, Math.min(1, ratio)));
          }
          out[idx + 3] = a;
        }
      }

      if (a > 12) {
        if (x < minX) minX = x;
        if (x > maxX) maxX = x;
        if (y < minY) minY = y;
        if (y > maxY) maxY = y;
      }
    }
  }

  if (maxX < minX || maxY < minY) {
    return {
      rgba: out,
      x: 0,
      y: 0,
      cropWidth: w,
      cropHeight: h,
      hasContent: false
    };
  }

  const x0 = Math.max(0, minX - padPx);
  const y0 = Math.max(0, minY - padPx);
  const x1 = Math.min(w - 1, maxX + padPx);
  const y1 = Math.min(h - 1, maxY + padPx);

  return {
    rgba: out,
    x: x0,
    y: y0,
    cropWidth: Math.max(1, x1 - x0 + 1),
    cropHeight: Math.max(1, y1 - y0 + 1),
    hasContent: true
  };
}

function readBlobAsDataUrl(blob) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ''));
    reader.onerror = () => reject(new Error('Gagal membaca berkas gambar tanda tangan.'));
    reader.readAsDataURL(blob);
  });
}

function loadImageElement(src) {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('Berkas gambar tanda tangan rusak atau formatnya tidak didukung.'));
    img.src = src;
  });
}

/**
 * Mengolah berkas gambar tanda tangan di browser menjadi PNG transparan beresolusi optimal
 * untuk disimpan permanen pada Profil Sekolah & ditampilkan pada halaman detail verifikasi QR.
 */
export async function processSignatureImageFile(
  file,
  { removeWhiteBg = true, maxWidth = 560, maxHeight = 220 } = {}
) {
  if (!file) {
    throw new Error('Pilih berkas gambar tanda tangan terlebih dahulu.');
  }
  const fileName = String(file.name || '').toLowerCase();
  const mime = String(file.type || '').toLowerCase();
  const looksValidType = mime.startsWith('image/') || /\.(png|jpe?g|webp|svg)$/i.test(fileName);
  if (!looksValidType) {
    throw new Error('Format harus berupa gambar PNG, JPG/JPEG, WEBP, atau SVG.');
  }
  if (Number(file.size || 0) > 8 * 1024 * 1024) {
    throw new Error('Ukuran berkas gambar terlalu besar (maksimal 8 MB).');
  }

  const rawDataUrl = await readBlobAsDataUrl(file);
  const img = await loadImageElement(rawDataUrl);

  const srcW = Math.max(1, img.naturalWidth || img.width || 420);
  const srcH = Math.max(1, img.naturalHeight || img.height || 160);
  const initialScale = Math.min(1, 900 / srcW, 420 / srcH);
  const workW = Math.max(1, Math.round(srcW * initialScale));
  const workH = Math.max(1, Math.round(srcH * initialScale));

  const workCanvas = document.createElement('canvas');
  workCanvas.width = workW;
  workCanvas.height = workH;
  const workCtx = workCanvas.getContext('2d', { willReadFrequently: true });
  workCtx.clearRect(0, 0, workW, workH);
  workCtx.drawImage(img, 0, 0, workW, workH);

  const imgData = workCtx.getImageData(0, 0, workW, workH);
  const processed = stripWhiteBackgroundAndTrimImageData(imgData.data, workW, workH, { removeWhiteBg });
  imgData.data.set(processed.rgba);
  workCtx.putImageData(imgData, 0, 0);

  let outScale = Math.min(1, maxWidth / processed.cropWidth, maxHeight / processed.cropHeight);
  let targetW = Math.max(1, Math.round(processed.cropWidth * outScale));
  let targetH = Math.max(1, Math.round(processed.cropHeight * outScale));

  let dataUrl = '';
  for (let attempt = 0; attempt < 5; attempt += 1) {
    const outCanvas = document.createElement('canvas');
    outCanvas.width = targetW;
    outCanvas.height = targetH;
    const outCtx = outCanvas.getContext('2d');
    outCtx.clearRect(0, 0, targetW, targetH);
    outCtx.drawImage(
      workCanvas,
      processed.x,
      processed.y,
      processed.cropWidth,
      processed.cropHeight,
      0,
      0,
      targetW,
      targetH
    );

    dataUrl = outCanvas.toDataURL('image/png');
    if (dataUrl.length <= MAX_SIGNATURE_DATA_URL_LENGTH) {
      break;
    }
    targetW = Math.max(120, Math.round(targetW * 0.78));
    targetH = Math.max(48, Math.round(targetH * 0.78));
  }

  if (!isValidSignatureDataUrl(dataUrl)) {
    throw new Error('Gambar tanda tangan tetap terlalu besar setelah dikompresi. Gunakan resolusi gambar yang lebih kecil.');
  }

  const byteEstimate = Math.round((dataUrl.length * 3) / 4);
  return {
    dataUrl,
    width: targetW,
    height: targetH,
    byteEstimate,
    sizeLabel: byteEstimate < 1024 ? `${byteEstimate} B` : `${(byteEstimate / 1024).toFixed(1)} KB`
  };
}

