/**
 * js/sync/workspaceClient.js - Klien API Server Netlify & Bridge Google Drive
 * Menangani autentikasi token sesi, sinkronisasi workspace multi-perangkat,
 * pengesahan QR, kontrol delegasi, dan unggah arsip .docx ke Google Drive.
 */

const TOKEN_STORAGE_KEY = 'ai_docbuilder_auth_token';
const ACTIVE_UNIT_STORAGE_KEY = 'ai_docbuilder_active_unit';

let unauthorizedCallback = null;
let inMemoryActiveUnitId = '';

export function onWorkspaceUnauthorized(cb) {
  unauthorizedCallback = typeof cb === 'function' ? cb : null;
}

export function getActiveWorkspaceUnitId() {
  if (inMemoryActiveUnitId) return inMemoryActiveUnitId;
  if (typeof localStorage === 'undefined') return 'smk';
  try {
    const val = String(localStorage.getItem(ACTIVE_UNIT_STORAGE_KEY) || '').trim().toLowerCase();
    return val === 'smp' ? 'smp' : 'smk';
  } catch {
    return 'smk';
  }
}

export function setActiveWorkspaceUnitId(unitId = 'smk') {
  const clean = String(unitId || '').trim().toLowerCase() === 'smp' ? 'smp' : 'smk';
  inMemoryActiveUnitId = clean;
  if (typeof localStorage === 'undefined') return;
  try {
    localStorage.setItem(ACTIVE_UNIT_STORAGE_KEY, clean);
  } catch {}
}

export function clearActiveWorkspaceUnitId() {
  inMemoryActiveUnitId = '';
  if (typeof localStorage === 'undefined') return;
  try {
    localStorage.removeItem(ACTIVE_UNIT_STORAGE_KEY);
  } catch {}
}

export function getStoredAuthToken() {
  if (typeof localStorage === 'undefined') return '';
  try {
    return localStorage.getItem(TOKEN_STORAGE_KEY) || '';
  } catch {
    return '';
  }
}

export function setStoredAuthToken(token) {
  if (typeof localStorage === 'undefined') return;
  try {
    if (token) {
      localStorage.setItem(TOKEN_STORAGE_KEY, token);
    } else {
      localStorage.removeItem(TOKEN_STORAGE_KEY);
    }
  } catch {}
}

export function clearStoredAuthToken() {
  setStoredAuthToken('');
}

export async function blobToBase64(blob) {
  if (!blob) return '';
  if (typeof blob.arrayBuffer === 'function') {
    const buf = await blob.arrayBuffer();
    const bytes = new Uint8Array(buf);
    let binary = '';
    const CHUNK = 0x8000;
    for (let i = 0; i < bytes.length; i += CHUNK) {
      binary += String.fromCharCode(...bytes.subarray(i, i + CHUNK));
    }
    return btoa(binary);
  }
  return '';
}

export async function compressJsonToGzipBase64(value) {
  const rawJson = JSON.stringify(value);
  if (typeof CompressionStream !== 'function' || typeof Response !== 'function') {
    return { gzipB64: '', rawJson };
  }
  try {
    const stream = new Blob([rawJson], { type: 'application/json' })
      .stream()
      .pipeThrough(new CompressionStream('gzip'));
    const compressedBlob = await new Response(stream).blob();
    const gzipB64 = await blobToBase64(compressedBlob);
    return { gzipB64, rawJson };
  } catch {
    return { gzipB64: '', rawJson };
  }
}

async function requestWorkspace(action, { method = 'GET', query = null, body = null, requireAuth = true, timeoutMs = 20000, unitId = '' } = {}) {
  if (typeof fetch !== 'function') {
    return { ok: false, status: 0, error: 'Fetch tidak tersedia.' };
  }
  const token = getStoredAuthToken();
  if (requireAuth && !token) {
    return { ok: false, status: 401, unauthorized: true, error: 'Belum masuk akun.' };
  }

  const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
  const timer = controller ? setTimeout(() => controller.abort(), timeoutMs) : null;

  try {
    const headers = {};
    if (token) headers['Authorization'] = `Bearer ${token}`;
    if (body !== null) headers['Content-Type'] = 'application/json';

    const params = new URLSearchParams({ action });
    if (requireAuth && unitId !== false) {
      const effectiveUnit = String(unitId || getActiveWorkspaceUnitId() || '').trim().toLowerCase();
      if (effectiveUnit === 'smp' || effectiveUnit === 'smk') {
        params.set('unit', effectiveUnit);
      }
    }
    if (query && typeof query === 'object') {
      for (const [k, v] of Object.entries(query)) {
        if (v !== undefined && v !== null) params.set(k, String(v));
      }
    }

    const res = await fetch(`/api/workspace?${params.toString()}`, {
      method,
      headers,
      cache: 'no-store',
      body: body !== null ? JSON.stringify(body) : undefined,
      signal: controller?.signal
    });

    const text = await res.text();
    let json = {};
    try { json = text ? JSON.parse(text) : {}; } catch { json = {}; }

    if (res.status === 401 && requireAuth) {
      clearStoredAuthToken();
      if (unauthorizedCallback) unauthorizedCallback(json.error || 'Sesi kedaluwarsa.');
    }

    if (!res.ok) {
      return {
        ok: false,
        status: res.status,
        unauthorized: res.status === 401,
        forbidden: res.status === 403,
        error: json.error || `Gagal terhubung ke server (HTTP ${res.status}).`,
        data: json
      };
    }

    return { ok: true, status: res.status, ...json };
  } catch (err) {
    return {
      ok: false,
      status: 0,
      offline: true,
      error: err?.name === 'AbortError'
        ? 'Permintaan ke server timeout.'
        : `Tidak dapat menjangkau server (${err?.message || 'offline'}).`
    };
  } finally {
    if (timer) clearTimeout(timer);
  }
}

export function checkWorkspaceHealth() {
  return requestWorkspace('health', { method: 'GET', requireAuth: false, timeoutMs: 6000 });
}

export function loginWorkspace({ username, password }) {
  return requestWorkspace('login', {
    method: 'POST',
    requireAuth: false,
    body: { username, password }
  });
}

export function fetchSessionInfo() {
  return requestWorkspace('session', { method: 'GET' });
}

export function fetchWorkspaceBootstrap(unitId = '') {
  return requestWorkspace('bootstrap', { method: 'GET', timeoutMs: 25000, ...(unitId ? { unitId } : {}) });
}

export function fetchPrivateWorkspaceCloud(unitId = '') {
  return requestWorkspace('get_private_workspace', { method: 'GET', timeoutMs: 20000, ...(unitId ? { unitId } : {}) });
}

export function savePrivateWorkspaceCloud(privateWorkspace, unitId = '') {
  return requestWorkspace('save_private_workspace', {
    method: 'POST',
    body: { privateWorkspace },
    timeoutMs: 25000,
    ...(unitId ? { unitId } : {})
  });
}

export async function saveWorkspaceStatePatch(patch = {}, unitId = '') {
  const nextPatch = { ...patch };
  const targetUnit = String(unitId || nextPatch.activeUnitId || '').trim().toLowerCase();
  if (Array.isArray(nextPatch.letterVault)) {
    const { gzipB64, rawJson } = await compressJsonToGzipBase64(nextPatch.letterVault);
    if (nextPatch.syncDriveItem?.item && typeof nextPatch.syncDriveItem.item === 'object') {
      const dItem = nextPatch.syncDriveItem.item;
      nextPatch.syncDriveItem = {
        ...nextPatch.syncDriveItem,
        item: {
          ...dItem,
          versionHistory: undefined,
          smartPagesSnapshot: dItem.smartPagesSnapshot
            ? { pageCount: Array.isArray(dItem.smartPagesSnapshot.pages) ? dItem.smartPagesSnapshot.pages.length : 0 }
            : undefined
        }
      };
    }
    if (gzipB64 && (rawJson.length > 80_000 || gzipB64.length > 60_000)) {
      if (gzipB64.length <= INCOMING_DIRECT_B64_LIMIT) {
        nextPatch.compressedLetterVaultGzipB64 = gzipB64;
        delete nextPatch.letterVault;
      } else {
        const chunked = await uploadIncomingBase64InChunks(gzipB64, null, targetUnit);
        if (chunked.ok === false) return chunked;
        nextPatch.letterVaultUploadId = chunked.uploadId;
        nextPatch.letterVaultTotalChunks = chunked.totalChunks;
        nextPatch.letterVaultEncoding = 'gzip_b64';
        delete nextPatch.letterVault;
      }
    } else if (rawJson.length > INCOMING_DIRECT_B64_LIMIT) {
      const rawB64 = await blobToBase64(new Blob([rawJson], { type: 'application/json' }));
      const chunked = await uploadIncomingBase64InChunks(rawB64, null, targetUnit);
      if (chunked.ok === false) return chunked;
      nextPatch.letterVaultUploadId = chunked.uploadId;
      nextPatch.letterVaultTotalChunks = chunked.totalChunks;
      nextPatch.letterVaultEncoding = 'raw_b64';
      delete nextPatch.letterVault;
    }
  }
  return requestWorkspace('save_state', {
    method: 'POST',
    body: nextPatch,
    timeoutMs: 35000,
    ...(targetUnit ? { unitId: targetUnit } : {})
  });
}

export function migrateLocalStateCloud(localData) {
  return requestWorkspace('migrate_local', { method: 'POST', body: localData, timeoutMs: 30000 });
}

function stripHeavyMediaForOutgoingMetadata(doc = null) {
  if (!doc || typeof doc !== 'object') return doc;
  const cloned = { ...doc };
  if (cloned.letterData && typeof cloned.letterData === 'object') {
    const ld = { ...cloned.letterData };
    if (typeof ld.kopImage === 'string' && ld.kopImage.length > 512) ld.kopImage = '';
    if (ld.schoolProfile && typeof ld.schoolProfile === 'object') {
      ld.schoolProfile = {
        ...ld.schoolProfile,
        ...(typeof ld.schoolProfile.kopImage === 'string' && ld.schoolProfile.kopImage.length > 512 ? { kopImage: '' } : {}),
        ...(typeof ld.schoolProfile.principalSignatureImage === 'string' && ld.schoolProfile.principalSignatureImage.length > 512 ? { principalSignatureImage: '' } : {}),
        ...(typeof ld.schoolProfile.adminFinanceSignatureImage === 'string' && ld.schoolProfile.adminFinanceSignatureImage.length > 512 ? { adminFinanceSignatureImage: '' } : {})
      };
    }
    cloned.letterData = ld;
  }
  return cloned;
}

export async function recordOutgoingCloud(payload = {}, unitId = '') {
  const rawEntry = payload?.entry;
  if (!rawEntry || typeof rawEntry !== 'object') {
    return requestWorkspace('record_outgoing', {
      method: 'POST',
      body: payload,
      timeoutMs: 35000,
      ...(unitId ? { unitId } : {})
    });
  }

  const nextEntry = { ...rawEntry };
  // Hindari mengirim duplikat document + documentSnapshot secara bersamaan
  if (nextEntry.document && nextEntry.documentSnapshot) {
    delete nextEntry.document;
  }

  const snap = nextEntry.smartPagesSnapshot;
  if (snap && Array.isArray(snap.pages) && snap.pages.length > 0) {
    if (nextEntry.documentSnapshot) {
      nextEntry.documentSnapshot = stripHeavyMediaForOutgoingMetadata(nextEntry.documentSnapshot);
    }
    const { gzipB64, rawJson } = await compressJsonToGzipBase64(snap);
    const shouldExternalize = nextEntry.isCombinedMailMerge || rawJson.length > 80_000;
    if (shouldExternalize) {
      if (gzipB64 && gzipB64.length <= INCOMING_DIRECT_B64_LIMIT) {
        nextEntry.compressedSnapshotGzipB64 = gzipB64;
        nextEntry.snapshotPageCount = snap.pages.length;
        nextEntry.hasExternalSnapshot = true;
        delete nextEntry.smartPagesSnapshot;
      } else if (gzipB64) {
        const chunked = await uploadIncomingBase64InChunks(gzipB64, null, unitId);
        if (chunked.ok === false) return chunked;
        nextEntry.snapshotUploadId = chunked.uploadId;
        nextEntry.snapshotTotalChunks = chunked.totalChunks;
        nextEntry.snapshotEncoding = 'gzip_b64';
        nextEntry.snapshotPageCount = snap.pages.length;
        nextEntry.hasExternalSnapshot = true;
        delete nextEntry.smartPagesSnapshot;
      } else if (rawJson.length > INCOMING_DIRECT_B64_LIMIT) {
        const rawB64 = await blobToBase64(new Blob([rawJson], { type: 'application/json' }));
        const chunked = await uploadIncomingBase64InChunks(rawB64, null, unitId);
        if (chunked.ok === false) return chunked;
        nextEntry.snapshotUploadId = chunked.uploadId;
        nextEntry.snapshotTotalChunks = chunked.totalChunks;
        nextEntry.snapshotEncoding = 'raw_b64';
        nextEntry.snapshotPageCount = snap.pages.length;
        nextEntry.hasExternalSnapshot = true;
        delete nextEntry.smartPagesSnapshot;
      }
    }
  }

  return requestWorkspace('record_outgoing', {
    method: 'POST',
    body: {
      ...payload,
      entry: nextEntry
    },
    timeoutMs: 40000,
    ...(unitId ? { unitId } : {})
  });
}

export function fetchOutgoingDetailCloud(outgoingId, unitId = '') {
  return requestWorkspace('get_outgoing_detail', {
    method: 'GET',
    query: { id: outgoingId },
    timeoutMs: 30000,
    ...(unitId ? { unitId } : {})
  });
}

export function authorizeOutgoingCloud(payload, unitId = '') {
  return requestWorkspace('authorize_outgoing', {
    method: 'POST',
    body: payload,
    timeoutMs: 25000,
    ...(unitId ? { unitId } : {})
  });
}

export function revokeOutgoingCloud(payload) {
  return requestWorkspace('revoke_outgoing', { method: 'POST', body: payload, timeoutMs: 20000 });
}

export function deleteOutgoingCloud(outgoingId) {
  return requestWorkspace('delete_outgoing', { method: 'POST', body: { outgoingId } });
}

export function updatePermissionsCloud(permissions) {
  return requestWorkspace('update_permissions', { method: 'POST', body: { permissions } });
}

export function manageUsersCloud(payload) {
  return requestWorkspace('manage_users', { method: 'POST', body: payload });
}

export function changeOwnPasswordCloud({ oldPassword, newPassword }) {
  return requestWorkspace('change_password', { method: 'POST', body: { oldPassword, newPassword } });
}

export function configureDriveCloud(payload) {
  return requestWorkspace('configure_drive', { method: 'POST', body: payload, timeoutMs: 25000 });
}

export function syncDriveCloud(payload = {}) {
  return requestWorkspace('sync_drive', { method: 'POST', body: payload, timeoutMs: 35000 });
}

export function pollWorkspaceUpdates(sinceRev = 0, { lite = true, unitId = '' } = {}) {
  return requestWorkspace('poll_updates', {
    method: 'GET',
    query: {
      since: Number(sinceRev) || 0,
      ...(lite ? { lite: '1' } : {})
    },
    ...(unitId ? { unitId } : {}),
    timeoutMs: 12000
  });
}

export function requestAccCloud(payload, unitId = '') {
  return requestWorkspace('request_acc', {
    method: 'POST',
    body: payload,
    timeoutMs: 25000,
    ...(unitId ? { unitId } : {})
  });
}

export function approveAccCloud(payload) {
  return requestWorkspace('approve_acc', { method: 'POST', body: payload, timeoutMs: 35000 });
}

export function rejectAccCloud(payload) {
  return requestWorkspace('reject_acc', { method: 'POST', body: payload, timeoutMs: 20000 });
}

export function cancelAccCloud(outgoingId) {
  return requestWorkspace('cancel_acc', { method: 'POST', body: { outgoingId }, timeoutMs: 15000 });
}

const INCOMING_DIRECT_B64_LIMIT = 3_800_000; // ~2.85 MB biner aman dalam 1 request JSON Netlify (< 6 MB)
const INCOMING_CHUNK_B64_SIZE = 2_800_000;   // ~2.1 MB biner per chunk agar selalu jauh di bawah limit 6 MB Netlify

async function uploadIncomingBase64InChunks(fileBase64 = '', onProgress = null, unitId = '') {
  const b64 = String(fileBase64 || '').trim();
  if (!b64 || b64.length <= INCOMING_DIRECT_B64_LIMIT) {
    return { directFileBase64: b64, uploadId: '', totalChunks: 0 };
  }
  const uploadId = `up-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
  const totalChunks = Math.ceil(b64.length / INCOMING_CHUNK_B64_SIZE);
  for (let i = 0; i < totalChunks; i++) {
    const chunkData = b64.slice(i * INCOMING_CHUNK_B64_SIZE, (i + 1) * INCOMING_CHUNK_B64_SIZE);
    onProgress?.({
      percent: Math.round(((i + 0.5) / (totalChunks + 1)) * 100),
      label: `Mengunggah bagian ${i + 1}/${totalChunks} ke server...`
    });
    const chunkRes = await requestWorkspace('upload_incoming_chunk', {
      method: 'POST',
      body: { uploadId, chunkIndex: i, totalChunks, chunkData },
      timeoutMs: 35000,
      ...(unitId ? { unitId } : {})
    });
    if (!chunkRes.ok) {
      return { ok: false, error: chunkRes.error || `Gagal mengunggah bagian ${i + 1}/${totalChunks}.` };
    }
  }
  onProgress?.({ percent: 90, label: 'Menggabungkan berkas & mengirim ke Google Drive...' });
  return { ok: true, directFileBase64: '', uploadId, totalChunks };
}

export async function recordIncomingCloud(payload = {}, options = {}) {
  const onProgress = typeof options?.onProgress === 'function' ? options.onProgress : null;
  const rawB64 = String(payload.fileBase64 || '').trim();
  if (rawB64.length > INCOMING_DIRECT_B64_LIMIT) {
    const chunked = await uploadIncomingBase64InChunks(rawB64, onProgress);
    if (chunked.ok === false) return chunked;
    return requestWorkspace('record_incoming', {
      method: 'POST',
      body: {
        entry: payload.entry,
        uploadId: chunked.uploadId,
        totalChunks: chunked.totalChunks
      },
      timeoutMs: 60000
    });
  }
  return requestWorkspace('record_incoming', { method: 'POST', body: payload, timeoutMs: 45000 });
}

export async function fetchIncomingFileCloud(incomingId) {
  const firstRes = await requestWorkspace('get_incoming_file', {
    method: 'GET',
    query: { id: incomingId },
    timeoutMs: 35000
  });
  if (!firstRes.ok || !firstRes.chunked || !firstRes.totalChunks) {
    return firstRes;
  }
  const totalChunks = Number(firstRes.totalChunks) || 0;
  const chunkSize = Number(firstRes.chunkSize) || INCOMING_CHUNK_B64_SIZE;
  const pieces = [];
  for (let i = 0; i < totalChunks; i++) {
    const cRes = await requestWorkspace('get_incoming_file', {
      method: 'GET',
      query: { id: incomingId, chunkIndex: i, chunkSize },
      timeoutMs: 35000
    });
    if (!cRes.ok || typeof cRes.chunkData !== 'string') {
      return { ok: false, error: cRes.error || `Gagal mengambil bagian berkas ${i + 1}/${totalChunks}.` };
    }
    pieces.push(cRes.chunkData);
  }
  return {
    ...firstRes,
    fileBase64: pieces.join('')
  };
}

export async function syncIncomingDriveCloud(incomingId, fileBase64 = '', options = {}) {
  const onProgress = typeof options?.onProgress === 'function' ? options.onProgress : null;
  const rawB64 = String(fileBase64 || '').trim();
  if (rawB64.length > INCOMING_DIRECT_B64_LIMIT) {
    // Cek dulu apakah server cloud sudah menyimpan salinannya (hemat bandwidth)
    const directRes = await requestWorkspace('sync_incoming_drive', {
      method: 'POST',
      body: { incomingId },
      timeoutMs: 50000
    });
    if (directRes.ok || directRes.status !== 404) {
      return directRes;
    }
    const chunked = await uploadIncomingBase64InChunks(rawB64, onProgress);
    if (chunked.ok === false) return chunked;
    return requestWorkspace('sync_incoming_drive', {
      method: 'POST',
      body: { incomingId, uploadId: chunked.uploadId, totalChunks: chunked.totalChunks },
      timeoutMs: 60000
    });
  }
  return requestWorkspace('sync_incoming_drive', {
    method: 'POST',
    body: { incomingId, ...(rawB64 ? { fileBase64: rawB64 } : {}) },
    timeoutMs: 45000
  });
}

export function deleteIncomingCloud(incomingId) {
  return requestWorkspace('delete_incoming', { method: 'POST', body: { incomingId }, timeoutMs: 20000 });
}

// --- JEMBATAN DATA SEKOLAH LIVE (SIMDIK CORE API AL-HAWARI) ---
let cachedSimdikRombels = null;
let cachedSimdikRombelsAt = 0;
let cachedSimdikTeachers = null;
let cachedSimdikTeachersAt = 0;
const SIMDIK_CLIENT_CACHE_TTL_MS = 90_000;

export function clearSimdikClientCache() {
  cachedSimdikRombels = null;
  cachedSimdikRombelsAt = 0;
  cachedSimdikTeachers = null;
  cachedSimdikTeachersAt = 0;
}

export function fetchSimdikStudentsCloud(query = {}) {
  return requestWorkspace('simdik_students', {
    method: 'GET',
    query,
    timeoutMs: 28000
  });
}

export async function fetchSimdikTeachersCloud(query = {}, { forceRefresh = false } = {}) {
  const hasFilter = Boolean(query && (query.q || query.page));
  if (!forceRefresh && !hasFilter && cachedSimdikTeachers && (Date.now() - cachedSimdikTeachersAt < SIMDIK_CLIENT_CACHE_TTL_MS)) {
    return cachedSimdikTeachers;
  }
  const res = await requestWorkspace('simdik_teachers', {
    method: 'GET',
    query,
    timeoutMs: 22000
  });
  if (res.ok && !hasFilter) {
    cachedSimdikTeachers = res;
    cachedSimdikTeachersAt = Date.now();
  }
  return res;
}

export async function fetchSimdikRombelsCloud(query = {}, { forceRefresh = false } = {}) {
  const cacheKey = JSON.stringify(query || {});
  if (!forceRefresh && cachedSimdikRombels?.key === cacheKey && (Date.now() - cachedSimdikRombelsAt < SIMDIK_CLIENT_CACHE_TTL_MS)) {
    return cachedSimdikRombels.data;
  }
  const res = await requestWorkspace('simdik_rombels', {
    method: 'GET',
    query,
    timeoutMs: 20000
  });
  if (res.ok) {
    cachedSimdikRombels = { key: cacheKey, data: res };
    cachedSimdikRombelsAt = Date.now();
  }
  return res;
}

export async function configureSimdikCloud(payload = {}) {
  clearSimdikClientCache();
  return requestWorkspace('configure_simdik', {
    method: 'POST',
    body: payload,
    timeoutMs: 30000
  });
}

export async function syncSimdikDirectoryCloud() {
  clearSimdikClientCache();
  return requestWorkspace('sync_simdik_directory', {
    method: 'POST',
    body: {},
    timeoutMs: 30000
  });
}
