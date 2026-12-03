/**
 * src/editor/versionHistory.ts - AutoRecover & Riwayat Versi Dokumen berbasis IndexedDB
 * (dengan fallback otomatis ke in-memory Map di Node.js / Private Browsing).
 *
 * Fitur:
 * - Simpan snapshot otomatis tiap 30 detik & sebelum setiap revisi AI Copilot / impor dokumen
 * - Deduplikasi otomatis (tidak menyimpan snapshot duplikat bila teks tidak berubah)
 * - Batas retensi 30 snapshot terbaru per dokumen agar penyimpanan lokal tetap ringan
 * - Pemulihan 1-klik ke versi sebelumnya tanpa kehilangan tata letak maupun tabel
 */

import type { AutoRecoverSnapshot } from '../types/documentModel';

const DB_NAME = 'ai_docbuilder_autorecover_v1';
const DB_VERSION = 1;
const STORE_NAME = 'snapshots';
const MAX_SNAPSHOTS_PER_DOC = 30;

// Fallback penyimpanan untuk lingkungan Node.js (unit test) atau browser tanpa IndexedDB
const memoryStore = new Map<string, AutoRecoverSnapshot>();

function hasIndexedDb(): boolean {
  return typeof indexedDB !== 'undefined' && typeof indexedDB.open === 'function';
}

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        const store = db.createObjectStore(STORE_NAME, { keyPath: 'id' });
        store.createIndex('docKey', 'docKey', { unique: false });
        store.createIndex('savedAt', 'savedAt', { unique: false });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('Gagal membuka IndexedDB AutoRecover.'));
  });
}

function computeSnapshotSignature(snap: Partial<AutoRecoverSnapshot>): string {
  const pagesStr = (snap.pages || []).map((p) => `${p.id}|${p.isManualBreak ? '1' : '0'}|${p.html}`).join('\n---\n');
  return `${snap.title || ''}|${pagesStr}`;
}

export async function listAutoRecoverSnapshots(docKey: string, limit = 20): Promise<AutoRecoverSnapshot[]> {
  const key = String(docKey || 'default');
  if (!hasIndexedDb()) {
    return [...memoryStore.values()]
      .filter((s) => s.docKey === key)
      .sort((a, b) => String(b.savedAt).localeCompare(String(a.savedAt)))
      .slice(0, limit);
  }
  try {
    const db = await openDb();
    return await new Promise<AutoRecoverSnapshot[]>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const idx = tx.objectStore(STORE_NAME).index('docKey');
      const req = idx.getAll(IDBKeyRange.only(key));
      req.onsuccess = () => {
        const list = (Array.isArray(req.result) ? req.result : []) as AutoRecoverSnapshot[];
        list.sort((a, b) => String(b.savedAt).localeCompare(String(a.savedAt)));
        resolve(list.slice(0, limit));
      };
      req.onerror = () => reject(req.error);
    });
  } catch {
    return [...memoryStore.values()]
      .filter((s) => s.docKey === key)
      .sort((a, b) => String(b.savedAt).localeCompare(String(a.savedAt)))
      .slice(0, limit);
  }
}

export async function getLatestAutoRecoverSnapshot(docKey: string): Promise<AutoRecoverSnapshot | null> {
  const list = await listAutoRecoverSnapshots(docKey, 1);
  return list[0] || null;
}

export async function saveAutoRecoverSnapshot(
  input: Omit<AutoRecoverSnapshot, 'id' | 'savedAt'> & { id?: string; savedAt?: string },
  { force = false }: { force?: boolean } = {}
): Promise<{ saved: boolean; snapshot: AutoRecoverSnapshot }> {
  const docKey = String(input.docKey || 'default');
  const existing = await listAutoRecoverSnapshots(docKey, MAX_SNAPSHOTS_PER_DOC + 5);
  const latest = existing[0] || null;

  if (!force && latest && computeSnapshotSignature(latest) === computeSnapshotSignature(input)) {
    return { saved: false, snapshot: latest };
  }

  const snapshot: AutoRecoverSnapshot = {
    id: input.id || `ar-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
    docKey,
    title: String(input.title || 'Dokumen Tanpa Judul'),
    reason: input.reason || 'auto',
    savedAt: input.savedAt || new Date().toISOString(),
    wordCount: Number(input.wordCount) || 0,
    pageCount: Math.max(1, Number(input.pageCount) || (input.pages?.length || 1)),
    pages: Array.isArray(input.pages) ? JSON.parse(JSON.stringify(input.pages)) : [],
    docModel: input.docModel ? JSON.parse(JSON.stringify(input.docModel)) : null,
    letterOptions: input.letterOptions ? JSON.parse(JSON.stringify(input.letterOptions)) : null
  };

  if (!hasIndexedDb()) {
    memoryStore.set(snapshot.id, snapshot);
    const excess = existing.slice(MAX_SNAPSHOTS_PER_DOC - 1);
    for (const old of excess) memoryStore.delete(old.id);
    return { saved: true, snapshot };
  }

  try {
    const db = await openDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      store.put(snapshot);
      const excess = existing.slice(MAX_SNAPSHOTS_PER_DOC - 1);
      for (const old of excess) {
        store.delete(old.id);
      }
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    return { saved: true, snapshot };
  } catch {
    memoryStore.set(snapshot.id, snapshot);
    return { saved: true, snapshot };
  }
}

export async function deleteAutoRecoverSnapshot(id: string): Promise<void> {
  memoryStore.delete(id);
  if (!hasIndexedDb()) return;
  try {
    const db = await openDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).delete(id);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  } catch {}
}

export async function clearAutoRecoverHistory(docKey: string): Promise<void> {
  const existing = await listAutoRecoverSnapshots(docKey, 200);
  for (const snap of existing) {
    await deleteAutoRecoverSnapshot(snap.id);
  }
}

export interface AutoRecoverController {
  saveNow: (reason?: AutoRecoverSnapshot['reason'], force?: boolean) => Promise<{ saved: boolean; snapshot: AutoRecoverSnapshot } | null>;
  saveBeforeAi: () => Promise<{ saved: boolean; snapshot: AutoRecoverSnapshot } | null>;
  listHistory: (limit?: number) => Promise<AutoRecoverSnapshot[]>;
  getLatest: () => Promise<AutoRecoverSnapshot | null>;
  dispose: () => void;
}

/**
 * Mengelola penyimpanan AutoRecover periodik (default setiap 30 detik) dan checkpoint pra-AI.
 */
export function createAutoRecoverController({
  docKey = 'word-pro-active',
  intervalMs = 30000,
  captureSnapshot,
  onSaved
}: {
  docKey?: string;
  intervalMs?: number;
  captureSnapshot: () => Omit<AutoRecoverSnapshot, 'id' | 'savedAt' | 'docKey' | 'reason'> | null;
  onSaved?: (snapshot: AutoRecoverSnapshot) => void;
}): AutoRecoverController {
  let disposed = false;

  const saveNow = async (reason: AutoRecoverSnapshot['reason'] = 'auto', force = false) => {
    if (disposed) return null;
    const captured = captureSnapshot();
    if (!captured || !Array.isArray(captured.pages) || captured.pages.length === 0) return null;
    const res = await saveAutoRecoverSnapshot({ ...captured, docKey, reason }, { force });
    if (res.saved) {
      try { onSaved?.(res.snapshot); } catch {}
    }
    return res;
  };

  const timer = typeof setInterval === 'function' && intervalMs > 0
    ? setInterval(() => {
        saveNow('auto', false).catch(() => {});
      }, intervalMs)
    : null;

  return {
    saveNow,
    saveBeforeAi: () => saveNow('before_ai', true),
    listHistory: (limit = 20) => listAutoRecoverSnapshots(docKey, limit),
    getLatest: () => getLatestAutoRecoverSnapshot(docKey),
    dispose: () => {
      disposed = true;
      if (timer) clearInterval(timer);
    }
  };
}
