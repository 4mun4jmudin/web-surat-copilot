/**
 * unifiedEditorBridge.js - Jembatan UI untuk Mesin Editor Terpadu Tiptap/ProseMirror (Fase 3)
 * & AutoRecover / Riwayat Versi IndexedDB di Word Pro, Lembar Kerja, dan Mail Merge.
 */

import { showToast } from './notification.js';
import { escapeHtmlText } from '../utils/htmlAst.js';

let unifiedBundlePromise = null;
function loadUnifiedBundle() {
  if (!unifiedBundlePromise) {
    unifiedBundlePromise = import('../editor/unifiedEditor.bundle.js');
  }
  return unifiedBundlePromise;
}

export async function createUnifiedEditor(...args) {
  const mod = await loadUnifiedBundle();
  return mod.createUnifiedEditor(...args);
}

export async function docModelToEditorJson(...args) {
  const mod = await loadUnifiedBundle();
  return mod.docModelToEditorJson(...args);
}

export async function editorJsonToDocModel(...args) {
  const mod = await loadUnifiedBundle();
  return mod.editorJsonToDocModel(...args);
}

export async function validateEditorJsonWithSchema(...args) {
  const mod = await loadUnifiedBundle();
  return mod.validateEditorJsonWithSchema(...args);
}

export async function listAutoRecoverSnapshots(...args) {
  const mod = await loadUnifiedBundle();
  return mod.listAutoRecoverSnapshots(...args);
}

export async function saveAutoRecoverSnapshot(...args) {
  const mod = await loadUnifiedBundle();
  return mod.saveAutoRecoverSnapshot(...args);
}

export async function deleteAutoRecoverSnapshot(...args) {
  const mod = await loadUnifiedBundle();
  return mod.deleteAutoRecoverSnapshot(...args);
}

export function createAutoRecoverController(options = {}) {
  let innerPromise = null;
  let disposed = false;
  const ensureCtrl = async () => {
    if (disposed) return null;
    if (!innerPromise) {
      innerPromise = loadUnifiedBundle().then((mod) => {
        if (disposed) return null;
        return mod.createAutoRecoverController(options);
      });
    }
    return innerPromise;
  };
  // Tunda pemuatan bundle ProseMirror sampai interval AutoRecover pertama atau aksi pengguna
  const warmDelay = Math.max(4000, Math.min(15000, Math.floor((Number(options.intervalMs) || 30000) * 0.5)));
  const warmTimer = typeof setTimeout !== 'undefined' ? setTimeout(() => {
    ensureCtrl().catch(() => {});
  }, warmDelay) : null;
  return {
    async saveNow(reason = 'manual', force = true) {
      const ctrl = await ensureCtrl();
      return ctrl?.saveNow?.(reason, force) || null;
    },
    dispose() {
      disposed = true;
      if (warmTimer) clearTimeout(warmTimer);
      innerPromise?.then((ctrl) => ctrl?.dispose?.()).catch(() => {});
    }
  };
}

const REASON_LABELS = {
  auto: 'AutoRecover (30 dtk)',
  manual: 'Simpan Manual',
  before_ai: 'Sebelum Revisi AI',
  before_import: 'Sebelum Impor'
};

function formatTimeId(iso = '') {
  try {
    return new Date(iso).toLocaleString('id-ID', {
      day: '2-digit',
      month: 'short',
      hour: '2-digit',
      minute: '2-digit',
      second: '2-digit'
    });
  } catch {
    return String(iso || '-');
  }
}

/**
 * Menampilkan modal Riwayat Versi & AutoRecover (IndexedDB) dengan pemulihan 1-klik.
 */
export async function openAutoRecoverModal({
  docKey = 'word-pro-active',
  docLabel = 'Dokumen Aktif',
  onCaptureNow = null,
  onRestore = null
} = {}) {
  if (typeof document === 'undefined') return;
  document.getElementById('ar-history-modal')?.remove();

  const overlay = document.createElement('div');
  overlay.id = 'ar-history-modal';
  overlay.className = 'no-print';
  overlay.style.cssText = 'position:fixed;inset:0;z-index:12000;background:rgba(15,23,42,0.52);display:flex;align-items:center;justify-content:center;padding:16px;';

  const renderList = async () => {
    const snapshots = await listAutoRecoverSnapshots(docKey, 25);
    const rowsHtml = snapshots.length === 0
      ? `<div style="padding:28px 16px;text-align:center;color:#64748B;font-size:13px;">Belum ada snapshot AutoRecover tersimpan untuk <strong>${escapeHtmlText(docLabel)}</strong>. Snapshot dibuat otomatis tiap 30 detik &amp; sebelum revisi AI.</div>`
      : snapshots.map((s, idx) => `
        <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;padding:10px 12px;border:1px solid #E2E8F0;border-radius:8px;background:${idx === 0 ? '#F0FDF4' : '#FFFFFF'};">
          <div style="min-width:0;flex:1;">
            <div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;">
              <strong style="font-size:12.5px;color:#0F172A;">${escapeHtmlText(s.title || docLabel)}</strong>
              <span style="font-size:10.5px;padding:1px 7px;border-radius:999px;background:${s.reason === 'before_ai' ? '#DBEAFE' : '#E2E8F0'};color:${s.reason === 'before_ai' ? '#1D4ED8' : '#334155'};font-weight:600;">
                ${escapeHtmlText(REASON_LABELS[s.reason] || s.reason || 'Auto')}
              </span>
            </div>
            <div style="font-size:11.5px;color:#64748B;margin-top:3px;">
              ${escapeHtmlText(formatTimeId(s.savedAt))} • ${s.pageCount || 1} halaman • ${s.wordCount || 0} kata
            </div>
          </div>
          <div style="display:flex;align-items:center;gap:6px;flex-shrink:0;">
            <button type="button" data-ar-restore="${escapeHtmlText(s.id)}" style="padding:6px 11px;border-radius:6px;border:1px solid #2563EB;background:#2563EB;color:#FFFFFF;font-size:12px;font-weight:600;cursor:pointer;">Pulihkan</button>
            <button type="button" data-ar-del="${escapeHtmlText(s.id)}" title="Hapus snapshot" style="padding:6px 8px;border-radius:6px;border:1px solid #E2E8F0;background:#FFFFFF;color:#DC2626;font-size:12px;cursor:pointer;">✕</button>
          </div>
        </div>
      `).join('');

    overlay.innerHTML = `
      <div style="width:100%;max-width:580px;max-height:82vh;background:#FFFFFF;border-radius:12px;box-shadow:0 24px 64px rgba(15,23,42,0.28);display:flex;flex-direction:column;overflow:hidden;">
        <div style="display:flex;align-items:center;justify-content:space-between;padding:14px 18px;border-bottom:1px solid #E2E8F0;background:#F8FAFC;">
          <div>
            <h3 style="margin:0;font-size:15px;color:#0F172A;">AutoRecover &amp; Riwayat Versi (IndexedDB)</h3>
            <p style="margin:2px 0 0;font-size:11.5px;color:#64748B;">Simpan otomatis tiap 30 detik &amp; sebelum revisi AI • Anti hilang saat crash/refresh</p>
          </div>
          <button type="button" id="ar-close-btn" style="border:0;background:transparent;font-size:18px;color:#64748B;cursor:pointer;padding:4px 8px;">✕</button>
        </div>
        <div style="padding:14px 18px;overflow-y:auto;display:flex;flex-direction:column;gap:8px;flex:1;">
          ${rowsHtml}
        </div>
        <div style="display:flex;align-items:center;justify-content:space-between;padding:12px 18px;border-top:1px solid #E2E8F0;background:#F8FAFC;">
          <button type="button" id="ar-save-now-btn" style="padding:7px 13px;border-radius:7px;border:1px solid #059669;background:#ECFDF5;color:#047857;font-size:12px;font-weight:600;cursor:pointer;">+ Simpan Snapshot Sekarang</button>
          <button type="button" id="ar-done-btn" style="padding:7px 14px;border-radius:7px;border:1px solid #CBD5E1;background:#FFFFFF;color:#334155;font-size:12px;font-weight:600;cursor:pointer;">Tutup</button>
        </div>
      </div>
    `;

    const close = () => overlay.remove();
    overlay.querySelector('#ar-close-btn')?.addEventListener('click', close);
    overlay.querySelector('#ar-done-btn')?.addEventListener('click', close);
    overlay.querySelector('#ar-save-now-btn')?.addEventListener('click', async () => {
      if (typeof onCaptureNow === 'function') {
        await onCaptureNow();
        showToast('Snapshot AutoRecover berhasil disimpan ke IndexedDB.', 'success');
        await renderList();
      }
    });
    overlay.querySelectorAll('[data-ar-restore]').forEach((btn) => {
      btn.addEventListener('click', () => {
        const snap = snapshots.find((x) => x.id === btn.dataset.arRestore);
        if (snap && typeof onRestore === 'function') {
          onRestore(snap);
          showToast(`Dokumen dipulihkan ke versi ${formatTimeId(snap.savedAt)}.`, 'success');
          close();
        }
      });
    });
    overlay.querySelectorAll('[data-ar-del]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        await deleteAutoRecoverSnapshot(btn.dataset.arDel);
        await renderList();
      });
    });
  };

  overlay.addEventListener('click', (e) => {
    if (e.target === overlay) overlay.remove();
  });
  document.body.appendChild(overlay);
  await renderList();
}

/**
 * Membuka mode editor terpadu Tiptap/ProseMirror (Fase 3) di atas DocumentModel aktif
 * dengan Undo/Redo transaksional 150 langkah, tabel ProseMirror (merge/split/tambah baris-kolom),
 * format teks tanpa execCommand, dan sinkronisasi lossless kembali ke DocumentModel.
 */
export async function openProseMirrorWorkspaceModal({
  docModel,
  title = 'Editor Terpadu ProseMirror / Tiptap',
  onApplyDocModel = null
} = {}) {
  if (typeof document === 'undefined' || !docModel) return null;
  document.getElementById('pm-unified-modal')?.remove();

  const overlay = document.createElement('div');
  overlay.id = 'pm-unified-modal';
  overlay.className = 'no-print';
  overlay.style.cssText = 'position:fixed;inset:0;z-index:12100;background:#E2E8F0;display:flex;flex-direction:column;';

  overlay.innerHTML = `
    <div style="display:flex;align-items:center;justify-content:space-between;gap:12px;padding:10px 16px;background:#FFFFFF;border-bottom:1px solid #CBD5E1;flex-shrink:0;">
      <div style="display:flex;align-items:center;gap:10px;min-width:0;">
        <span style="padding:3px 9px;border-radius:999px;background:#EFF6FF;color:#1D4ED8;font-size:11px;font-weight:700;border:1px solid #BFDBFE;">ProseMirror v3</span>
        <strong style="font-size:14px;color:#0F172A;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${escapeHtmlText(title)}</strong>
        <span id="pm-word-count" style="font-size:11.5px;color:#64748B;">0 kata</span>
      </div>
      <div style="display:flex;align-items:center;gap:8px;flex-shrink:0;">
        <button type="button" id="pm-btn-cancel" style="padding:7px 14px;border-radius:7px;border:1px solid #CBD5E1;background:#FFFFFF;color:#334155;font-size:12.5px;font-weight:600;cursor:pointer;">Batal</button>
        <button type="button" id="pm-btn-apply" style="padding:7px 16px;border-radius:7px;border:1px solid #2563EB;background:#2563EB;color:#FFFFFF;font-size:12.5px;font-weight:600;cursor:pointer;">Simpan &amp; Terapkan ke Kanvas</button>
      </div>
    </div>

    <div id="pm-toolbar" style="display:flex;align-items:center;gap:5px;flex-wrap:wrap;padding:8px 16px;background:#F8FAFC;border-bottom:1px solid #DDE2E8;flex-shrink:0;">
      <button type="button" data-pm-cmd="undo" title="Urungkan (Ctrl+Z)" class="pm-tb-btn">↶ Undo</button>
      <button type="button" data-pm-cmd="redo" title="Ulangi (Ctrl+Y)" class="pm-tb-btn">↷ Redo</button>
      <span style="width:1px;height:20px;background:#CBD5E1;margin:0 4px;"></span>
      <button type="button" data-pm-cmd="bold" title="Tebal (Ctrl+B)" class="pm-tb-btn"><strong>B</strong></button>
      <button type="button" data-pm-cmd="italic" title="Miring (Ctrl+I)" class="pm-tb-btn"><em>I</em></button>
      <button type="button" data-pm-cmd="underline" title="Garis Bawah (Ctrl+U)" class="pm-tb-btn"><u>U</u></button>
      <button type="button" data-pm-cmd="strike" title="Coret" class="pm-tb-btn"><s>S</s></button>
      <span style="width:1px;height:20px;background:#CBD5E1;margin:0 4px;"></span>
      <button type="button" data-pm-cmd="align-left" class="pm-tb-btn">Kiri</button>
      <button type="button" data-pm-cmd="align-center" class="pm-tb-btn">Tengah</button>
      <button type="button" data-pm-cmd="align-right" class="pm-tb-btn">Kanan</button>
      <button type="button" data-pm-cmd="align-justify" class="pm-tb-btn">Rata Kanan-Kiri</button>
      <span style="width:1px;height:20px;background:#CBD5E1;margin:0 4px;"></span>
      <button type="button" data-pm-cmd="h2" class="pm-tb-btn">Judul</button>
      <button type="button" data-pm-cmd="p" class="pm-tb-btn">Normal</button>
      <button type="button" data-pm-cmd="ul" class="pm-tb-btn">• Daftar</button>
      <button type="button" data-pm-cmd="ol" class="pm-tb-btn">1. Nomor</button>
      <span style="width:1px;height:20px;background:#CBD5E1;margin:0 4px;"></span>
      <button type="button" data-pm-cmd="tbl-insert" class="pm-tb-btn">+ Tabel 3×3</button>
      <button type="button" data-pm-cmd="tbl-row-add" class="pm-tb-btn">+ Baris</button>
      <button type="button" data-pm-cmd="tbl-row-del" class="pm-tb-btn">− Baris</button>
      <button type="button" data-pm-cmd="tbl-col-add" class="pm-tb-btn">+ Kolom</button>
      <button type="button" data-pm-cmd="tbl-col-del" class="pm-tb-btn">− Kolom</button>
      <button type="button" data-pm-cmd="tbl-merge" class="pm-tb-btn">Gabung Sel</button>
      <button type="button" data-pm-cmd="tbl-split" class="pm-tb-btn">Pecah Sel</button>
      <button type="button" data-pm-cmd="page-break" class="pm-tb-btn">+ Halaman</button>
    </div>

    <style>
      #pm-unified-modal .pm-tb-btn {
        padding: 4px 9px;
        border: 1px solid #CBD5E1;
        border-radius: 5px;
        background: #FFFFFF;
        color: #1E293B;
        font-size: 12px;
        cursor: pointer;
      }
      #pm-unified-modal .pm-tb-btn:hover { background: #F1F5F9; }
      #pm-unified-modal .pm-tb-btn.is-active { background: #DBEAFE; border-color: #2563EB; color: #1D4ED8; }
      #pm-editor-host .ProseMirror {
        outline: none;
        min-height: 24cm;
        font-family: 'Times New Roman', serif;
        font-size: 12pt;
        line-height: 1.25;
        color: #000000;
      }
      #pm-editor-host .ProseMirror table {
        width: 100%;
        border-collapse: collapse;
        margin: 8pt 0;
      }
      #pm-editor-host .ProseMirror td,
      #pm-editor-host .ProseMirror th {
        border: 1px solid #000000;
        padding: 4pt 6pt;
        vertical-align: top;
      }
      #pm-editor-host .ProseMirror .unified-page-break {
        margin: 14pt 0;
        padding: 4pt 0;
        border-top: 1px dashed #64748B;
        text-align: center;
        font-size: 10pt;
        color: #64748B;
        font-family: sans-serif;
      }
    </style>

    <div style="flex:1;overflow-y:auto;padding:24px 16px;display:flex;justify-content:center;">
      <div id="pm-editor-host" style="width:21cm;min-height:29.7cm;background:#FFFFFF;padding:2cm 2cm 2cm 2.5cm;box-shadow:0 8px 30px rgba(15,23,42,0.16);border-radius:2px;"></div>
    </div>
  `;

  document.body.appendChild(overlay);
  const host = overlay.querySelector('#pm-editor-host');
  const wordCountEl = overlay.querySelector('#pm-word-count');
  if (host) {
    host.innerHTML = '<div style="padding:32px;text-align:center;color:#64748B;font-family:sans-serif;font-size:13px;">Memuat mesin editor ProseMirror / Tiptap v3...</div>';
  }

  const syncToolbarState = (state) => {
    const map = {
      bold: state.bold,
      italic: state.italic,
      underline: state.underline,
      strike: state.strike,
      'align-left': state.align === 'left',
      'align-center': state.align === 'center',
      'align-right': state.align === 'right',
      'align-justify': state.align === 'justify',
      h2: state.headingLevel === 2,
      ul: state.bulletList,
      ol: state.orderedList
    };
    overlay.querySelectorAll('[data-pm-cmd]').forEach((btn) => {
      const cmd = btn.dataset.pmCmd;
      if (cmd in map) btn.classList.toggle('is-active', Boolean(map[cmd]));
    });
  };

  let unified = null;
  const closeEarly = () => {
    try { unified?.destroy?.(); } catch {}
    overlay.remove();
  };
  overlay.querySelector('#pm-btn-cancel')?.addEventListener('click', closeEarly);

  try {
    const mod = await loadUnifiedBundle();
    if (!overlay.isConnected || !host) return null;
    host.innerHTML = '';
    unified = mod.createUnifiedEditor({
      element: host,
      initialDocModel: docModel,
      onUpdate: ({ wordCount }) => {
        if (wordCountEl) wordCountEl.textContent = `${wordCount} kata`;
      },
      onSelectionUpdate: syncToolbarState
    });
  } catch (err) {
    closeEarly();
    showToast(`Gagal memuat editor ProseMirror: ${err?.message || 'error'}`, 'error');
    return null;
  }

  if (wordCountEl) wordCountEl.textContent = `${unified.getWordCount()} kata`;
  syncToolbarState(unified.getActiveState());

  overlay.querySelectorAll('[data-pm-cmd]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const cmd = btn.dataset.pmCmd;
      if (cmd === 'undo') unified.undo();
      else if (cmd === 'redo') unified.redo();
      else if (cmd === 'bold') unified.toggleBold();
      else if (cmd === 'italic') unified.toggleItalic();
      else if (cmd === 'underline') unified.toggleUnderline();
      else if (cmd === 'strike') unified.toggleStrike();
      else if (cmd === 'align-left') unified.setTextAlign('left');
      else if (cmd === 'align-center') unified.setTextAlign('center');
      else if (cmd === 'align-right') unified.setTextAlign('right');
      else if (cmd === 'align-justify') unified.setTextAlign('justify');
      else if (cmd === 'h2') unified.setHeading(2);
      else if (cmd === 'p') unified.setHeading(null);
      else if (cmd === 'ul') unified.toggleBulletList();
      else if (cmd === 'ol') unified.toggleOrderedList();
      else if (cmd === 'tbl-insert') unified.insertTable(3, 3, true);
      else if (cmd === 'tbl-row-add') unified.addRowAfter();
      else if (cmd === 'tbl-row-del') unified.deleteRow();
      else if (cmd === 'tbl-col-add') unified.addColumnAfter();
      else if (cmd === 'tbl-col-del') unified.deleteColumn();
      else if (cmd === 'tbl-merge') unified.mergeCells();
      else if (cmd === 'tbl-split') unified.splitCell();
      else if (cmd === 'page-break') unified.insertPageBreak();
      syncToolbarState(unified.getActiveState());
    });
  });

  const cleanup = closeEarly;
  overlay.querySelector('#pm-btn-apply')?.addEventListener('click', () => {
    const nextModel = unified.getDocumentModel();
    cleanup();
    if (typeof onApplyDocModel === 'function') {
      onApplyDocModel(nextModel);
    }
    showToast('Perubahan dari Editor ProseMirror diterapkan ke kanvas dokumen.', 'success');
  });

  return unified;
}
