/**
 * mailMergeView.js - Studio "Surat Khusus & Mail Merge Massal"
 * Mendukung:
 * - Impor template rapi langsung dari Word Pro aktif, Halaman Kerja aktif, atau Gudang Surat.
 * - Kanvas Edit Bebas seperti Word Pro (contenteditable + ribbon format + klik sisip {{kolom}} & [[TABEL_MAIL_MERGE]]).
 * - Upload Excel (.xlsx/.csv) atau Tempel Excel + Analisa AI Struktur & Pemetaan Placeholder Otomatis.
 * - Ekspor massal (.docx gabungan, ZIP .docx terpisah, Cetak/PDF terpisah per halaman/penerima, & Buka di Word Pro).
 */

import { store } from '../state.js';
import { uiIcon } from './icons.js';
import { showToast } from './notification.js';
import { renderDocx } from '../docx/render.js';
import { prepareDocModelForDocxExport } from '../letters/imageMedia.js';
import { exportPaperSheetsToPdf } from '../utils/pdfExport.js';
import { attachInteractiveImages, attachInteractiveSignatureElements } from './imageCanvasHelper.js';
import {
  fetchSimdikRombelsCloud,
  fetchSimdikStudentsCloud,
  getStoredAuthToken,
  recordOutgoingCloud
} from '../sync/workspaceClient.js';
import { downloadFile } from '../utils/download.js';
import { createZipPackage } from '../utils/zip.js';
import { renderReadOnlyDocumentHtml } from './outgoingLettersView.js';
import { runSafeWindowPrint, normalizeMarginToCm, createSahkanProgressController } from './printChoiceModal.js';
import {
  docModelToSmartPages,
  buildDocModelFromSmartPagesData,
  renderTableBlockToHtml,
  renderSignatureTableHtml
} from './smartWordCanvas.js';
import { DEFAULT_KOP_DATA_URL } from '../letters/defaultKop.js';
import { sanitizeFilenamePart } from '../letters/smartNaming.js';
import { LETTER_TYPE_CODES } from '../letters/numbering.js';
import { resolveSchoolProfileForUnit } from '../letters/schoolProfile.js';
import {
  registerVerificationInCloud,
  registerBatchVerificationsInCloud,
  buildVerificationId,
  buildVerificationPayload,
  generateQrPngDataUrl
} from '../letters/verification.js';
import { setLastKnownSyncRev } from '../sync/liveSync.js';
import { canSignWithRole } from '../auth/permissions.js';
import {
  analyzeSpreadsheetForMailMergeWithAi,
  mapPlaceholdersToCanvasTemplateWithAi
} from '../ai/client.js';
import {
  SAMPLE_TAGIHAN_ROWS,
  MAIL_MERGE_PRESETS,
  cloneMailMergeTemplate,
  parseSpreadsheetInput,
  heuristicAnalyzeColumns,
  buildRecipientUnits,
  buildRecipientDocModel,
  buildCombinedMailMergeDocModel,
  buildSampleXlsxBytes,
  resolveRowValue,
  convertTemplateSourceToMailMerge,
  renderHtmlTemplateForRecipient,
  normalizeTemplatePageSetup,
  normalizeSignatureConfig,
  buildRecipientVerificationEntry,
  syncSignatureInCanvasPages,
  adaptMailMergeSessionToUnit,
  compactCombinedMailMergeMedia,
  cleanMailMergePerihal,
  buildMailMergeVerificationSummaryList
} from '../letters/mailMerge.js';

let cachedPreviewSampleQr = '';
function getSampleCanvasQrDataUrl() {
  if (!cachedPreviewSampleQr) {
    cachedPreviewSampleQr = generateQrPngDataUrl('https://copilot-dokumen-alhawari.netlify.app/?v=PREVIEW');
  }
  return cachedPreviewSampleQr;
}

function getBatchAuthKey(session, units = []) {
  const sigCfg = normalizeSignatureConfig(session?.template?.signatureConfig);
  return `${session?.activeSheetName || 's'}|${session?.startSequence || 1}|${session?.letterDateText || ''}|${session?.template?.signerRole || 'kepala_sekolah'}|${sigCfg.rightQrMode}|${units.map(u => u?.key || '').join(',')}`;
}

function isCurrentBatchAuthorized(session, units = []) {
  if (!session || !Array.isArray(units) || units.length === 0) return false;
  const expectedKey = getBatchAuthKey(session, units);
  if (!session.authorizedBatchKey || session.authorizedBatchKey !== expectedKey) return false;
  const sigCfg = normalizeSignatureConfig(session?.template?.signatureConfig);
  if (sigCfg.showRightKepsekSig && sigCfg.rightQrMode === 'qr') {
    if (!(session.qrCache instanceof Map)) return false;
    const seqStart = Math.max(1, Number(session.startSequence) || 1);
    return units.every((u, idx) => {
      const cacheKey = `${session.activeSheetName || 's'}__${u?.key || idx}__${seqStart + idx}`;
      return Boolean(session.qrCache.get(cacheKey)?.qrDataUrl);
    });
  }
  return true;
}

function syncMasterCanvasSignature(session, { preserveLayout = true, allowAppend = true } = {}) {
  const tpl = session?.template;
  if (!tpl || tpl.masterMode !== 'canvas_html' || !Array.isArray(tpl.masterPages) || tpl.masterPages.length === 0) return;
  const st = store.getState();
  const targetUnit = tpl.unitMode === 'smp' ? 'smp' : (tpl.unitMode === 'smk' ? 'smk' : (tpl.sourceUnitId || store.getActiveUnitId?.() || 'smk'));
  const resolvedSchool = resolveSchoolProfileForUnit(targetUnit, st.schoolProfile || {}, st.kopGallery || []);
  const sigCfg = normalizeSignatureConfig(tpl.signatureConfig);
  const sheet = getActiveSheet(session);
  const activeUnits = buildRecipientUnits(sheet?.records || [], tpl);
  const isAuthorized = isCurrentBatchAuthorized(session, activeUnits);
  tpl.masterPages = syncSignatureInCanvasPages(tpl.masterPages, tpl, resolvedSchool, {
    renderSignatureTableHtmlFn: renderSignatureTableHtml,
    formattedDate: session.letterDateText || '{{Tanggal_Surat}}',
    previewQrDataUrl: (sigCfg.showRightKepsekSig && sigCfg.rightQrMode === 'qr' && isAuthorized) ? getSampleCanvasQrDataUrl() : '',
    preserveLayout,
    allowAppend
  });
}

function esc(value) {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getDefaultDateIndonesian() {
  return new Date().toLocaleDateString('id-ID', {
    day: 'numeric',
    month: 'long',
    year: 'numeric'
  });
}

function initSessionState() {
  const initialRecords = SAMPLE_TAGIHAN_ROWS.map((row, idx) => ({
    _rowId: `sample_${idx + 1}`,
    _rowNum: idx + 1,
    _included: true,
    ...row
  }));
  const headers = Object.keys(SAMPLE_TAGIHAN_ROWS[0]);
  const preset = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan);
  preset.masterMode = 'structured';
  preset.hideZeroTableRows = true;
  preset.pageSetup = normalizeTemplatePageSetup(store.getLetterOptions?.() || {}, { paperSize: 'f4' });
  preset.paperSize = preset.pageSetup.paperSize;

  return {
    activePanel: 'data', // 'data' | 'letter' | 'table'
    rightViewMode: 'preview', // 'canvas' | 'preview'
    fileName: 'Contoh_Tagihan_Keuangan.xlsx',
    sourceType: 'sample',
    sheets: [
      {
        name: 'Tagihan_Keuangan',
        headers,
        records: initialRecords
      }
    ],
    activeSheetName: 'Tagihan_Keuangan',
    rowSearchQuery: '',
    pasteVisible: false,
    aiPrompt: '',
    aiBusy: false,
    aiAnalysisNote: 'Data contoh tagihan dimuat. Anda bisa langsung upload Excel (.xlsx/.csv) lalu impor surat rapi dari Word Pro / Halaman Kerja / Gudang Surat!',
    template: preset,
    startSequence: Math.max(1, Number(store.getNextOutgoingSequence?.()) || 1),
    letterDateText: getDefaultDateIndonesian(),
    previewIndex: 0,
    canvasZoom: 'auto', // 'auto' | '0.6' | '0.75' | '0.9' | '1'
    lastFocusedInputId: 'mm-input-opening',
    lastSavedRange: null,
    qrCache: new Map(),
    showSigTuneBar: false,
    authorizedBatchKey: '',
    authorizedSummary: '',
    simdikFilter: 'LEVEL:SMK',
    simdikBusy: false,
    simdikRombels: null
  };
}

let cachedSession = null;

function getSession() {
  if (!cachedSession) {
    cachedSession = initSessionState();
  }
  return cachedSession;
}

function getActiveSheet(session) {
  return session.sheets.find(s => s.name === session.activeSheetName) || session.sheets[0] || {
    name: 'Sheet1',
    headers: [],
    records: []
  };
}

function buildMergeOptions(session, { isAuthorized = false } = {}) {
  const st = store.getState();
  return {
    schoolProfile: st.schoolProfile || {},
    kopGallery: st.kopGallery || [],
    fallbackUnitId: store.getActiveUnitId?.() || 'smk',
    startSequence: Math.max(1, Number(session.startSequence) || 1),
    letterDateText: session.letterDateText || getDefaultDateIndonesian(),
    requireExplicitVerification: !isAuthorized,
    buildDocModelFromPages: buildDocModelFromSmartPagesData,
    renderTableBlockHtmlFn: renderTableBlockToHtml,
    renderSignatureTableHtmlFn: renderSignatureTableHtml
  };
}

function getCachedVerificationForRecipient(session, unitObj, rowIndex, opts) {
  const sigCfg = normalizeSignatureConfig(session.template?.signatureConfig);
  if (!sigCfg.showRightKepsekSig || sigCfg.rightQrMode !== 'qr') return null;
  if (!session.qrCache) session.qrCache = new Map();
  const seqStart = Math.max(1, Number(session.startSequence) || 1);
  const cacheKey = `${session.activeSheetName || 's'}__${unitObj?.key || rowIndex}__${seqStart + rowIndex}`;
  const existing = session.qrCache.get(cacheKey) || null;
  const entry = buildRecipientVerificationEntry(session.template, unitObj, rowIndex, {
    ...opts,
    existingCacheEntry: existing
  });
  session.qrCache.set(cacheKey, entry);
  return { cacheKey, entry };
}

function getAuthorizedEntriesForUnits(session, units = []) {
  if (!isCurrentBatchAuthorized(session, units)) {
    return [];
  }
  const sigCfg = normalizeSignatureConfig(session.template?.signatureConfig);
  if (!sigCfg.showRightKepsekSig || sigCfg.rightQrMode !== 'qr') {
    return [];
  }
  const seqStart = Math.max(1, Number(session.startSequence) || 1);
  return units.map((u, idx) => {
    const cacheKey = `${session.activeSheetName || 's'}__${u?.key || idx}__${seqStart + idx}`;
    return session.qrCache?.get(cacheKey) || null;
  });
}

async function authorizeBatchWithProgress(session, units, opts) {
  const sigCfg = normalizeSignatureConfig(session.template?.signatureConfig);
  const modeLabel = sigCfg.rightQrMode === 'qr'
    ? 'Barcode QR Unik / Halaman'
    : (sigCfg.rightQrMode === 'digital' ? 'TTD Digital Kepala Sekolah' : 'TTD Manual (Pulpen)');

  const steps = sigCfg.rightQrMode === 'qr'
    ? [
        'Validasi otorisasi & daftar penerima',
        `Membuat ${units.length} Barcode QR unik`,
        'Mendaftarkan verifikasi SAH ke server cloud',
        'Finalisasi stempel SAH & pratinjau'
      ]
    : [
        'Validasi data penerima & pejabat',
        'Memeriksa kelengkapan TTD digital',
        'Menyinkronkan tata letak seluruh surat',
        'Mengaktifkan status SAH'
      ];

  const progress = createSahkanProgressController({
    title: 'Proses Pengesahan Surat Massal',
    subtitle: `${units.length} surat aktif • Mode: ${modeLabel}`,
    steps
  });

  const yieldTick = () => new Promise(resolve => setTimeout(resolve, 0));

  progress.update(5, 'Memvalidasi data penerima & hak pengesahan...', 0);
  await yieldTick();

  const st = store.getState();
  if (sigCfg.rightQrMode === 'qr') {
    const signCheck = canSignWithRole(st.authUser, st.authPermissions, session.template?.signerRole || 'kepala_sekolah');
    if (!signCheck.allowed) {
      await progress.fail(`Pengesahan ditolak: ${signCheck.reason}`, 0);
      showToast(`Pengesahan Ditolak: ${signCheck.reason}`, 'error');
      return { ok: false };
    }

    const entries = [];
    const toRegister = [];
    const chunkBuildSize = Math.max(5, Math.min(20, Math.ceil(units.length / 12)));

    for (let i = 0; i < units.length; i++) {
      const res = getCachedVerificationForRecipient(session, units[i], i, opts);
      if (res?.entry) {
        entries.push(res.entry);
        if (!res.entry.registered) {
          toRegister.push({ cacheKey: res.cacheKey, entry: res.entry });
        }
      } else {
        entries.push(null);
      }
      if ((i + 1) % chunkBuildSize === 0 || i === units.length - 1) {
        const pct = 10 + Math.round(((i + 1) / units.length) * 50); // 10% -> 60%
        progress.update(pct, `Membuat Barcode QR unik (${i + 1} / ${units.length} surat)...`, 1);
        await yieldTick();
      }
    }

    if (toRegister.length > 0) {
      progress.update(62, `Mengirim ${toRegister.length} Barcode QR ke server verifikasi...`, 2);
      const regResult = await registerBatchVerificationsInCloud(
        toRegister.map(item => item.entry.payload),
        {
          chunkSize: 35,
          onProgress: ({ processed, total }) => {
            const ratio = total > 0 ? processed / total : 1;
            const pct = 62 + Math.round(ratio * 33); // 62% -> 95%
            progress.update(pct, `Mendaftarkan verifikasi QR ke cloud (${processed} / ${total})...`, 2);
          }
        }
      );

      if (!regResult.ok) {
        await progress.fail(
          `Gagal mendaftarkan pengesahan QR ke server (${regResult.error || 'offline'}). Barcode belum diaktifkan agar data tetap valid.`,
          2
        );
        showToast(`Pengesahan QR gagal: ${regResult.error || 'server tidak terjangkau'}`, 'error');
        return { ok: false, error: regResult.error || 'cloud_error' };
      }

      toRegister.forEach(item => {
        item.entry.registered = true;
        session.qrCache.set(item.cacheKey, item.entry);
      });
    }

    progress.update(98, 'Menyinkronkan pratinjau surat & status SAH...', 3);
    await yieldTick();
    session.authorizedBatchKey = getBatchAuthKey(session, units);
    await progress.complete(`✓ Pengesahan Berhasil! ${units.length} Barcode QR siap dicetak.`);
    return { ok: true, entries };
  }

  if (sigCfg.rightQrMode === 'digital') {
    progress.update(25, 'Memeriksa gambar TTD Digital Kepala Sekolah...', 1);
    await yieldTick();
    const unitCheck = session.template?.unitMode === 'smp'
      ? 'smp'
      : (session.template?.unitMode === 'smk' ? 'smk' : (session.template?.sourceUnitId || store.getActiveUnitId?.() || 'smk'));
    const resolved = resolveSchoolProfileForUnit(unitCheck, st.schoolProfile || {}, st.kopGallery || []);
    if (!resolved.principalSignatureImage) {
      await progress.fail('Gambar TTD Kepala Sekolah belum di-upload di Profil & Kop.', 1);
      showToast('Gambar TTD Kepala Sekolah belum di-upload di Profil & Kop. Mengarahkan ke pengaturan TTD...', 'warning');
      document.querySelector('.nav-tab[data-tab="school"]')?.click();
      return { ok: false };
    }
    progress.update(72, `Menerapkan TTD Digital ke ${units.length} surat...`, 2);
    await yieldTick();
    progress.update(95, 'Menyelesaikan pengesahan...', 3);
    await yieldTick();
    session.authorizedBatchKey = getBatchAuthKey(session, units);
    await progress.complete(`✓ Disahkan dengan TTD Digital Kepala Sekolah (${units.length} surat).`);
    return { ok: true, entries: [] };
  }

  progress.update(45, 'Menyiapkan ruang tanda tangan pulpen manual...', 1);
  await yieldTick();
  progress.update(85, 'Menyinkronkan tata letak surat...', 2);
  await yieldTick();
  session.authorizedBatchKey = getBatchAuthKey(session, units);
  await progress.complete(`✓ Mode TTD pulpen manual diterapkan (${units.length} surat).`);
  return { ok: true, entries: [] };
}

/**
 * Mengimpor template surat rapi dari Word Pro, Halaman Kerja, atau Gudang Surat ke sesi Mail Merge aktif.
 */
export function importDocumentToMailMergeSession({
  sourceType = 'wordpro', // 'wordpro' | 'canvas' | 'vault'
  smartDocument = null,
  canvasDocument = null,
  vaultLetter = null
} = {}) {
  const session = getSession();
  const st = store.getState();
  const nextTpl = convertTemplateSourceToMailMerge({
    sourceType,
    smartDocument: smartDocument || st.smartDocument,
    canvasDocument: canvasDocument || st.document,
    vaultLetter,
    docModelToSmartPagesFn: docModelToSmartPages,
    letterOptions: store.getLetterOptions?.() || {},
    schoolProfile: st.schoolProfile || {},
    currentTemplate: session.template
  });
  session.template = nextTpl;
  session.rightViewMode = 'canvas';
  session.previewIndex = 0;
  session.authorizedBatchKey = '';
  syncMasterCanvasSignature(session, { preserveLayout: true });
  session.aiAnalysisNote = `Template "${nextTpl.sourceLabel}" (${nextTpl.pageSetup?.paperSize?.toUpperCase() || 'A4'}) berhasil dimuat utuh. Edit bebas seperti Word atau klik "AI Petakan Placeholder" agar otomatis tersambung ke kolom Excel.`;
  return nextTpl;
}

/**
 * Mengonversi preset terstruktur menjadi HTML halaman editable untuk Mode Edit Kanvas Word.
 */
function materializeStructuredPresetToCanvas(session) {
  const tpl = session.template;
  if (tpl.masterMode === 'canvas_html' && Array.isArray(tpl.masterPages) && tpl.masterPages.length > 0) {
    syncMasterCanvasSignature(session, { preserveLayout: true });
    return;
  }
  const sheet = getActiveSheet(session);
  const virtualRow = {};
  (sheet.headers || []).forEach(h => {
    virtualRow[h] = `{{${h}}}`;
  });
  // Jika ada breakdownItems, gunakan marker [[TABEL_MAIL_MERGE]] di bawah paragraf pembuka agar fleksibel saat jumlah item tiap siswa berbeda!
  const st = store.getState();
  const cloned = cloneMailMergeTemplate(tpl);
  const origTableMode = cloned.tableConfig?.mode || 'breakdown_rows';
  const hadDynamicTable = origTableMode !== 'none';
  if (hadDynamicTable) {
    cloned.tableConfig = { ...cloned.tableConfig, mode: 'none' };
  }
  const placeholderModel = buildRecipientDocModel(
    cloned,
    { key: 'master', primaryRow: virtualRow, rows: [virtualRow] },
    0,
    {
      schoolProfile: st.schoolProfile || {},
      kopGallery: st.kopGallery || [],
      fallbackUnitId: store.getActiveUnitId?.() || 'smk',
      startSequence: session.startSequence,
      letterDateText: '{{Tanggal_Surat}}'
    }
  );
  // Ganti nomor surat spesifik menjadi placeholder dinamis {{Nomor_Surat}}
  const tb = (placeholderModel.blocks || []).find(b => b?.type === 'letterTitle');
  if (tb) tb.nomor = 'Nomor: {{Nomor_Surat}}';

  if (hadDynamicTable) {
    const idxSig = (placeholderModel.blocks || []).findIndex(b => b?.type === 'letterSignature');
    const closingStart = Math.max(2, idxSig - 1);
    placeholderModel.blocks.splice(closingStart > 2 ? 3 : 2, 0, {
      type: 'paragraph',
      runs: [{ text: '[[TABEL_MAIL_MERGE]]' }]
    });
  }

  const converted = docModelToSmartPages(placeholderModel, st.schoolProfile || {});
  const setup = normalizeTemplatePageSetup(tpl.pageSetup, store.getLetterOptions?.() || {});
  tpl.masterMode = 'canvas_html';
  tpl.masterPages = converted.pages.map((p, i) => ({
    id: p?.id || `mm-canvas-p-${i + 1}`,
    html: p?.html || '<p><br></p>'
  }));
  tpl.pageSetup = setup;
  tpl.paperSize = setup.paperSize;
  tpl.sourceLabel = tpl.name || 'Kanvas Master Editable';
}

function buildPreviewEnvelopeFromPages({
  pages = [],
  schoolProfile = {},
  pageSetup = {},
  nomorSurat = '-',
  title = 'Surat Mail Merge',
  recipientName = '-',
  signerRole = 'kepala_sekolah'
} = {}) {
  const cleanedPages = (Array.isArray(pages) ? pages : []).map((p) => ({
    ...p,
    html: String(p?.html || '<p><br></p>')
      .replace(/\b(sig-el-selected|sig-el-dragging|is-selected)\b/g, '')
  }));
  return {
    id: `mm_prev_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    title,
    nomorSurat,
    tanggalSurat: '',
    recipientName,
    signerRole,
    verificationStatus: 'manual',
    isVerifiedSah: false,
    documentSnapshot: {
      profile: pageSetup.paperSize === 'f4' ? 'suratDinasF4' : 'suratDinas',
      paperSize: pageSetup.paperSize,
      orientation: pageSetup.orientation,
      customMargins: pageSetup.margins,
      fontFamily: pageSetup.fontFamily,
      fontSize: pageSetup.fontSize,
      lineSpacing: pageSetup.lineSpacing,
      pageSetup,
      targetUnitId: schoolProfile?.unitId || 'smk',
      letterData: {
        schoolProfile,
        kopImage: schoolProfile?.kopImage,
        options: pageSetup,
        formData: { nomorSurat }
      },
      blocks: []
    },
    smartPagesSnapshot: {
      pages: cleanedPages,
      letterOptions: {
        ...pageSetup,
        showKop: pageSetup.showKop !== false
      }
    }
  };
}

function buildRecipientPreviewEnvelope(session, unitObj, rowIndex, opts) {
  const tpl = session.template;
  const pageSetup = normalizeTemplatePageSetup(tpl.pageSetup, store.getLetterOptions?.() || {});
  const isAuthorized = Boolean(opts?.isAuthorized);
  const authorizedEntry = isAuthorized
    ? (opts?.verificationEntry || getCachedVerificationForRecipient(session, unitObj, rowIndex, opts)?.entry || null)
    : null;
  const effOpts = {
    ...opts,
    requireExplicitVerification: !isAuthorized,
    verificationEntry: authorizedEntry
  };

  if (tpl.masterMode === 'canvas_html' && Array.isArray(tpl.masterPages) && tpl.masterPages.length > 0) {
    const merged = renderHtmlTemplateForRecipient(tpl, unitObj, rowIndex, effOpts);
    return {
      envelope: buildPreviewEnvelopeFromPages({
        pages: merged.pages,
        schoolProfile: merged.resolvedSchool,
        pageSetup: merged.pageSetup,
        nomorSurat: merged.nomorSurat,
        title: merged.titleText,
        recipientName: merged.recipientName,
        signerRole: tpl.signerRole || 'kepala_sekolah'
      }),
      targetUnitId: merged.targetUnitId,
      nomorSurat: merged.nomorSurat,
      pageSetup: merged.pageSetup
    };
  }

  const docModel = buildRecipientDocModel(tpl, unitObj, rowIndex, effOpts);
  const school = docModel.letterData?.schoolProfile || effOpts.schoolProfile || {};
  const pages = docModelToSmartPages(docModel, school).pages || [];
  return {
    envelope: buildPreviewEnvelopeFromPages({
      pages,
      schoolProfile: school,
      pageSetup,
      nomorSurat: docModel.letterData?.formData?.nomorSurat || '-',
      title: docModel.meta?.title || tpl.letterTitle,
      recipientName: docModel.letterData?.formData?.recipientName || '-',
      signerRole: tpl.signerRole || 'kepala_sekolah'
    }),
    targetUnitId: docModel.targetUnitId,
    nomorSurat: docModel.letterData?.formData?.nomorSurat || '-',
    pageSetup,
    docModel
  };
}

export function renderMailMergeView(container, { onNavigateTab = null } = {}) {
  if (!container) return;
  const session = getSession();

  const applyNewSpreadsheet = (parsed, { autoAnalyze = true } = {}) => {
    session.fileName = parsed.fileName || 'Spreadsheet';
    session.sourceType = parsed.sourceType || 'xlsx';
    session.sheets = Array.isArray(parsed.sheets) ? parsed.sheets : [];
    session.activeSheetName = parsed.activeSheetName || session.sheets[0]?.name || 'Sheet1';
    session.rowSearchQuery = '';
    session.previewIndex = 0;

    if (autoAnalyze) {
      const sheet = getActiveSheet(session);
      if (sheet.headers?.length > 0) {
        const analyzed = heuristicAnalyzeColumns(sheet.headers, sheet.records);
        if (session.template.masterMode === 'canvas_html') {
          // Pertahankan kanvas hasil impor Word Pro / Gudang, cukup update kolom penerima/tabel dinamisnya
          session.template.recipientField = analyzed.recipientField;
          session.template.groupByField = analyzed.groupByField;
          session.template.tableConfig = analyzed.tableConfig;
          session.aiAnalysisNote = `Data "${sheet.name}" (${sheet.records.length} baris) dimuat ke template kanvas Anda. Klik "AI Petakan Placeholder" di atas kanvas untuk menyambungkan otomatis ke template.`;
        } else {
          analyzed.pageSetup = normalizeTemplatePageSetup(session.template.pageSetup, store.getLetterOptions?.() || {});
          analyzed.paperSize = analyzed.pageSetup.paperSize;
          if (session.template?.signatureConfig) {
            analyzed.signatureConfig = normalizeSignatureConfig(session.template.signatureConfig);
          }
          session.template = analyzed;
          session.aiAnalysisNote = `Struktur kolom "${sheet.name}" (${sheet.records.length} baris) dipetakan otomatis secara lokal.`;
        }
      }
    }
  };

  const getFilteredRecords = (sheet) => {
    const q = String(session.rowSearchQuery || '').trim().toLowerCase();
    const list = sheet.records || [];
    if (!q) return list;
    return list.filter(row =>
      Object.entries(row)
        .filter(([k]) => !k.startsWith('_'))
        .some(([, v]) => String(v || '').toLowerCase().includes(q))
    );
  };

  const computePaperScale = (stageEl, paperSize = 'a4') => {
    if (!stageEl) return 0.72;
    if (session.canvasZoom && session.canvasZoom !== 'auto') {
      return Number(session.canvasZoom) || 0.75;
    }
    const wrapWidth = stageEl.parentElement?.clientWidth || stageEl.clientWidth || 640;
    const sheetMm = paperSize === 'f4' ? 215 : 210;
    const sheetPx = (sheetMm * 96) / 25.4;
    return Math.max(0.35, Math.min(0.92, (wrapWidth - 30) / sheetPx));
  };

  const renderRightWorkspace = () => {
    const sheet = getActiveSheet(session);
    const units = buildRecipientUnits(sheet.records, session.template);
    const totalUnits = units.length;
    if (session.previewIndex >= totalUnits) session.previewIndex = Math.max(0, totalUnits - 1);

    const rightModeArea = container.querySelector('#mm-right-body');
    const previewNavBar = container.querySelector('#mm-preview-nav-wrap');
    const previewNavInfo = container.querySelector('#mm-preview-nav-info');
    const previewSelect = container.querySelector('#mm-select-preview-unit');
    const btnPrev = container.querySelector('#mm-btn-prev-preview');
    const btnNext = container.querySelector('#mm-btn-next-preview');
    const batchCountBadges = container.querySelectorAll('[data-mm-batch-count]');
    batchCountBadges.forEach(el => { el.textContent = String(totalUnits); });

    if (session.rightViewMode === 'canvas') {
      if (previewNavBar) previewNavBar.classList.add('hidden');
      renderEditableCanvasWorkspace(rightModeArea, sheet);
      return;
    }

    if (previewNavBar) previewNavBar.classList.remove('hidden');
    if (previewSelect) {
      previewSelect.innerHTML = totalUnits === 0
        ? '<option value="0">Belum ada baris dicentang</option>'
        : units.map((u, idx) => {
            const labelName = session.template.recipientField
              ? (resolveRowValue(u.primaryRow, session.template.recipientField) || u.key)
              : u.key;
            const subHint = u.rows.length > 1 ? ` (${u.rows.length} baris)` : '';
            return `<option value="${idx}" ${idx === session.previewIndex ? 'selected' : ''}>${idx + 1}. ${esc(labelName)}${esc(subHint)}</option>`;
          }).join('');
    }
    if (btnPrev) btnPrev.disabled = totalUnits <= 1 || session.previewIndex <= 0;
    if (btnNext) btnNext.disabled = totalUnits <= 1 || session.previewIndex >= totalUnits - 1;

    if (!rightModeArea) return;
    if (totalUnits === 0) {
      if (previewNavInfo) previewNavInfo.textContent = '0 penerima aktif';
      rightModeArea.innerHTML = `
        <div class="mm-preview-scroll">
          <div class="mm-empty-preview">
            ${uiIcon('spreadsheet', 34)}
            <strong>Belum Ada Penerima Aktif</strong>
            <p>Centang minimal 1 baris data di panel "1. Data Excel" atau muat data contoh.</p>
          </div>
        </div>
      `;
      return;
    }

    const activeUnitsAll = buildRecipientUnits(sheet.records, session.template);
    const isAuthorized = isCurrentBatchAuthorized(session, activeUnitsAll);
    const opts = buildMergeOptions(session, { isAuthorized });
    const activeUnit = units[session.previewIndex];
    const built = buildRecipientPreviewEnvelope(session, activeUnit, session.previewIndex, {
      ...opts,
      isAuthorized
    });
    const unitBadge = (built.targetUnitId || 'smk').toUpperCase();

    if (previewNavInfo) {
      const navSigCfg = normalizeSignatureConfig(session.template?.signatureConfig);
      const isQrActive = navSigCfg.showRightKepsekSig && navSigCfg.rightQrMode === 'qr';
      const isDigitalActive = navSigCfg.showRightKepsekSig && navSigCfg.rightQrMode === 'digital';
      const modeBadgeText = isQrActive
        ? (isAuthorized ? `✅ SAH (${totalUnits} QR)` : '⏳ Belum Disahkan (Tanpa Barcode)')
        : (isDigitalActive
          ? (isAuthorized ? '✅ SAH (TTD Digital)' : '✒️ TTD Digital Kepsek')
          : '✍️ TTD Manual');
      const modeBadgeCls = isQrActive
        ? (isAuthorized ? 'status-chip-green' : 'status-chip-warn')
        : (isDigitalActive ? 'status-chip-green' : 'status-chip-muted');
      previewNavInfo.innerHTML = `
        <span class="status-chip ${unitBadge === 'SMP' ? 'status-chip-blue' : 'status-chip-green'}" style="font-size:10.5px;">Unit ${unitBadge}</span>
        <span class="status-chip ${modeBadgeCls}" style="font-size:10.5px;">${modeBadgeText}</span>
        <span style="font-family:Consolas,monospace;font-size:11.5px;color:#0f172a;font-weight:700;">${esc(built.nomorSurat)}</span>
        <span style="font-size:11.5px;color:#64748b;">(${session.previewIndex + 1} / ${totalUnits})</span>
      `;
    }

    rightModeArea.innerHTML = `
      <div class="mm-preview-scroll">
        <div id="mm-preview-stage" class="mm-preview-stage">
          ${renderReadOnlyDocumentHtml(built.envelope, { signatureMode: 'manual', isForPrint: false })}
        </div>
      </div>
    `;

    const stageEl = rightModeArea.querySelector('#mm-preview-stage');
    const stackEl = stageEl?.querySelector('.outgoing-preview-stack');
    if (stackEl) {
      const scale = computePaperScale(stageEl, built.pageSetup.paperSize);
      stackEl.style.setProperty('--prev-scale', scale.toFixed(3));
    }
  };

  const syncMasterPagesFromDom = () => {
    const editorEls = container.querySelectorAll('.mm-canvas-editable[data-page-idx]');
    if (!editorEls || editorEls.length === 0) return;
    session.template.masterPages = Array.from(editorEls).map((el, i) => ({
      id: session.template.masterPages?.[i]?.id || `mm-page-${i + 1}`,
      html: el.innerHTML
    }));
    // Sinkronkan atribut ukuran, wrap & posisi TTD/Barcode dari kanvas Word kembali ke signatureConfig
    for (const el of editorEls) {
      const tbl = el.querySelector('table.smart-sig-table, table[data-smart-role="signature"]');
      if (!tbl) continue;
      const cfg = normalizeSignatureConfig(session.template.signatureConfig);
      const readNumAttr = (attr, fallback) => {
        const raw = tbl.getAttribute(attr);
        if (raw === null || raw === '') return fallback;
        const n = Number(raw);
        return Number.isFinite(n) ? n : fallback;
      };
      const aWrapEl = tbl.querySelector('.smart-sig-admin-wrap, [data-sig-role="admin"]');
      const kWrapEl = tbl.querySelector('.smart-sig-kepsek-wrap, [data-sig-role="kepsek"]');
      const qWrapEl = tbl.querySelector('.smart-sig-qr-wrap, [data-sig-role="qr"]');
      cfg.leftColPct = readNumAttr('data-left-col-pct', cfg.leftColPct);
      cfg.sigGapPct = readNumAttr('data-gap-pct', cfg.sigGapPct);
      cfg.adminSigWidthCm = readNumAttr('data-admin-cm', cfg.adminSigWidthCm);
      cfg.kepsekSigWidthCm = readNumAttr('data-kepsek-cm', cfg.kepsekSigWidthCm);
      cfg.qrSizeCm = readNumAttr('data-qr-cm', cfg.qrSizeCm);
      const aW = aWrapEl?.getAttribute('data-wrap-mode') || tbl.getAttribute('data-admin-wrap');
      if (aW) cfg.adminWrapMode = aW;
      const aX = aWrapEl?.getAttribute('data-ox-cm') ?? tbl.getAttribute('data-admin-ox');
      if (aX !== null && aX !== '' && Number.isFinite(Number(aX))) cfg.adminOffsetXCm = Number(aX);
      const aY = aWrapEl?.getAttribute('data-oy-cm') ?? tbl.getAttribute('data-admin-oy');
      if (aY !== null && aY !== '' && Number.isFinite(Number(aY))) cfg.adminOffsetYCm = Number(aY);

      const kW = kWrapEl?.getAttribute('data-wrap-mode') || tbl.getAttribute('data-kepsek-wrap');
      if (kW) cfg.kepsekWrapMode = kW;
      const kX = kWrapEl?.getAttribute('data-ox-cm') ?? tbl.getAttribute('data-kepsek-ox');
      if (kX !== null && kX !== '' && Number.isFinite(Number(kX))) cfg.kepsekOffsetXCm = Number(kX);
      const kY = kWrapEl?.getAttribute('data-oy-cm') ?? tbl.getAttribute('data-kepsek-oy');
      if (kY !== null && kY !== '' && Number.isFinite(Number(kY))) cfg.kepsekOffsetYCm = Number(kY);

      const qW = qWrapEl?.getAttribute('data-wrap-mode') || tbl.getAttribute('data-qr-wrap');
      if (qW) cfg.qrWrapMode = qW;
      const qX = qWrapEl?.getAttribute('data-ox-cm') ?? tbl.getAttribute('data-qr-ox');
      if (qX !== null && qX !== '' && Number.isFinite(Number(qX))) cfg.qrOffsetXCm = Number(qX);
      const qY = qWrapEl?.getAttribute('data-oy-cm') ?? tbl.getAttribute('data-qr-oy');
      if (qY !== null && qY !== '' && Number.isFinite(Number(qY))) cfg.qrOffsetYCm = Number(qY);

      const leftNameDom = tbl.querySelector('.smart-sig-left u')?.textContent?.trim() || '';
      if (leftNameDom && leftNameDom !== cfg.leftName) {
        cfg.leftName = leftNameDom;
        cfg.leftNameCustom = true;
        const leftNameInp = container.querySelector('#mm-sig-left-name');
        if (leftNameInp && document.activeElement !== leftNameInp) {
          leftNameInp.value = leftNameDom;
        }
      }
      session.template.signatureConfig = normalizeSignatureConfig(cfg);
      break;
    }
  };

  const saveSelectionRange = (el) => {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return;
    const range = sel.getRangeAt(0);
    if (el && el.contains(range.commonAncestorContainer)) {
      session.lastSavedRange = range.cloneRange();
    }
  };

  const restoreSelectionAndFocus = () => {
    const targetEditable = container.querySelector('.mm-canvas-editable');
    if (session.lastSavedRange) {
      const sel = window.getSelection();
      if (sel) {
        try {
          sel.removeAllRanges();
          sel.addRange(session.lastSavedRange);
        } catch {}
      }
    } else if (targetEditable) {
      targetEditable.focus();
    }
  };

  const renderEditableCanvasWorkspace = (hostEl, sheet) => {
    if (!hostEl) return;
    materializeStructuredPresetToCanvas(session);
    const tpl = session.template;
    const st = store.getState();
    const setup = normalizeTemplatePageSetup(tpl.pageSetup, store.getLetterOptions?.() || {});
    const targetUnit = tpl.unitMode === 'smp' ? 'smp' : (tpl.unitMode === 'smk' ? 'smk' : (tpl.sourceUnitId || store.getActiveUnitId?.() || 'smk'));
    const school = resolveSchoolProfileForUnit(targetUnit, st.schoolProfile || {}, st.kopGallery || []);
    const kopUrl = tpl.sourceKopImage || school.kopImage || DEFAULT_KOP_DATA_URL;
    const headers = sheet.headers || [];
    const pages = Array.isArray(tpl.masterPages) && tpl.masterPages.length > 0
      ? tpl.masterPages
      : [{ id: 'mm-p-1', html: '<p><br></p>' }];

    const margins = setup.margins || { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 };
    const sheetStyle = `
      --margin-top: ${margins.top}cm;
      --margin-bottom: ${margins.bottom}cm;
      --margin-left: ${margins.left}cm;
      --margin-right: ${margins.right}cm;
      --doc-font: '${esc(setup.fontFamily)}', serif;
      --doc-font-size: ${esc(setup.fontSize)}pt;
      --doc-line-height: ${esc(setup.lineSpacing)};
    `.trim();

    hostEl.innerHTML = `
      <!-- Toolbar Gaya Word Pro -->
      <div class="mm-canvas-toolbar">
        <div class="mm-canvas-toolbar-row">
          <select id="mm-ce-font-family" class="ribbon-select" title="Jenis Huruf">
            ${['Times New Roman', 'Arial', 'Calibri', 'Georgia', 'Segoe UI'].map(f =>
              `<option value="${f}" ${setup.fontFamily === f ? 'selected' : ''}>${f}</option>`
            ).join('')}
          </select>
          <select id="mm-ce-font-size" class="ribbon-select" style="width:52px;" title="Ukuran Font">
            ${['8', '9', '10', '11', '12', '13', '14', '16', '18'].map(sz =>
              `<option value="${sz}" ${String(setup.fontSize) === sz ? 'selected' : ''}>${sz}</option>`
            ).join('')}
          </select>
          <button type="button" class="ribbon-btn-icon" data-ce-cmd="bold" title="Tebal (Ctrl+B)"><b>B</b></button>
          <button type="button" class="ribbon-btn-icon" data-ce-cmd="italic" title="Miring (Ctrl+I)"><i>I</i></button>
          <button type="button" class="ribbon-btn-icon" data-ce-cmd="underline" title="Garis Bawah (Ctrl+U)"><u>U</u></button>
          <button type="button" class="ribbon-btn-icon" data-ce-cmd="strikeThrough" title="Coret"><s>S</s></button>
          <div class="ribbon-divider"></div>
          <button type="button" class="ribbon-btn-icon" data-ce-cmd="justifyLeft" title="Rata Kiri">≡L</button>
          <button type="button" class="ribbon-btn-icon" data-ce-cmd="justifyCenter" title="Rata Tengah">≡C</button>
          <button type="button" class="ribbon-btn-icon" data-ce-cmd="justifyRight" title="Rata Kanan">≡R</button>
          <button type="button" class="ribbon-btn-icon" data-ce-cmd="justifyFull" title="Rata Kanan-Kiri">≡J</button>
          <div class="ribbon-divider"></div>
          <button type="button" class="ribbon-btn-icon" data-ce-cmd="insertUnorderedList" title="Daftar Bullet">•≡</button>
          <button type="button" class="ribbon-btn-icon" data-ce-cmd="insertOrderedList" title="Daftar Bernomor">1.</button>
          <button type="button" class="ribbon-btn-icon" data-ce-cmd="outdent" title="Kurangi Indentasi">⇤</button>
          <button type="button" class="ribbon-btn-icon" data-ce-cmd="indent" title="Tambah Indentasi">⇥</button>
          <div class="ribbon-divider"></div>
          <button type="button" class="btn btn-sm btn-secondary" id="mm-ce-insert-table" title="Sisipkan tabel 3x3 baru">+ Tabel</button>
          <button type="button" class="btn btn-sm btn-secondary" id="mm-ce-add-row" title="Tambah baris di bawah pada tabel yang diklik">+ Baris</button>
          <button type="button" class="btn btn-sm btn-secondary" id="mm-ce-del-row" title="Hapus baris tabel yang diklik">− Baris</button>
          <button type="button" class="btn btn-sm btn-primary" id="mm-ce-insert-marker" title="Sisipkan tabel dinamis Tab 3 ([[TABEL_MAIL_MERGE]]) di posisi kursor">
            📊 [[TABEL_MAIL_MERGE]]
          </button>
        </div>

        <div class="mm-canvas-toolbar-row" style="justify-content:space-between;">
          <div class="mm-chip-list" style="flex:1;">
            <span style="font-size:11px;font-weight:700;color:#475569;align-self:center;">Sisipkan Tag di Kursor:</span>
            ${headers.map(h => `
              <button type="button" class="mm-token-chip" data-ce-insert-tok="{{${esc(h)}}}">{{${esc(h)}}}</button>
            `).join('')}
            ${headers.filter(h => /spp|uang|biaya|total|tagihan|nominal|gedung|bayar|pkl|nilai/i.test(h)).map(h => `
              <button type="button" class="mm-token-chip is-currency" data-ce-insert-tok="{{rupiah:${esc(h)}}}">{{rupiah:${esc(h)}}}</button>
            `).join('')}
            <button type="button" class="mm-token-chip is-sys" data-ce-insert-tok="{{Nomor_Surat}}">{{Nomor_Surat}}</button>
            <button type="button" class="mm-token-chip is-sys" data-ce-insert-tok="{{Tanggal_Surat}}">{{Tanggal_Surat}}</button>
          </div>
          <button type="button" id="mm-btn-ai-map-canvas" class="btn btn-sm btn-primary" ${session.aiBusy ? 'disabled' : ''} title="Suruh AI otomatis menempatkan {{Nama_Kolom}} &amp; {{rupiah:...}} ke surat Word Anda">
            ${uiIcon('sparkle', 13)}
            <span>${session.aiBusy ? 'Memetakan AI...' : 'AI Petakan Placeholder'}</span>
          </button>
        </div>
      </div>

      <!-- Kertas Editable Gaya Word Pro -->
      <div class="mm-word-editor-scroll">
        <div class="mm-word-editor-pages" id="mm-word-editor-pages">
          ${pages.map((p, idx) => `
            <div class="mm-editable-sheet-wrap">
              ${pages.length > 1 ? `
                <div class="smart-page-header-bar" style="max-width:810px;">
                  <span class="smart-page-pill">Halaman Template ${idx + 1} dari ${pages.length}</span>
                  ${idx > 0 ? `<button type="button" class="btn btn-sm btn-danger mm-ce-del-page" data-page-idx="${idx}" style="font-size:10.5px;padding:2px 8px;">Hapus Hal</button>` : ''}
                </div>
              ` : ''}
              <div class="smart-paper-sheet paper-${esc(setup.paperSize)} ${setup.orientation === 'landscape' ? 'landscape' : ''} mm-editable-paper" style="${sheetStyle}">
                ${idx === 0 && setup.showKop !== false ? `<div class="sheet-kop-container"><img src="${kopUrl}" alt="Kop Surat" class="sheet-kop-image" /></div>` : ''}
                <div class="smart-editable-page mm-canvas-editable" contenteditable="true" spellcheck="false" data-page-idx="${idx}">${p.html || '<p><br></p>'}</div>
              </div>
            </div>
          `).join('')}
          <div style="display:flex;justify-content:center;padding:8px 0;">
            <button type="button" id="mm-ce-add-page" class="btn btn-sm btn-secondary">+ Tambah Halaman Template</button>
          </div>
        </div>
      </div>
    `;

    // Skala otomatis agar kertas Word nyaman diedit tanpa overflow samping
    const scrollBox = hostEl.querySelector('.mm-word-editor-scroll');
    const pagesBox = hostEl.querySelector('#mm-word-editor-pages');
    if (scrollBox && pagesBox) {
      const sheetMm = setup.paperSize === 'f4' ? 215 : 210;
      const sheetPx = (sheetMm * 96) / 25.4;
      const w = scrollBox.clientWidth || 680;
      const scale = session.canvasZoom !== 'auto'
        ? Number(session.canvasZoom) || 0.78
        : Math.max(0.42, Math.min(0.95, (w - 36) / sheetPx));
      pagesBox.style.transform = `scale(${scale.toFixed(3)})`;
      pagesBox.style.transformOrigin = 'top center';
    }

    // Bind event editor bebas
    const editableEls = hostEl.querySelectorAll('.mm-canvas-editable');
    editableEls.forEach(el => {
      el.addEventListener('mouseup', () => saveSelectionRange(el));
      el.addEventListener('keyup', () => saveSelectionRange(el));
      el.addEventListener('blur', () => {
        saveSelectionRange(el);
        syncMasterPagesFromDom();
      });
      el.addEventListener('input', () => {
        syncMasterPagesFromDom();
      });
    });

    hostEl.querySelectorAll('[data-ce-cmd]').forEach(btn => {
      btn.addEventListener('mousedown', e => e.preventDefault());
      btn.addEventListener('click', () => {
        restoreSelectionAndFocus();
        try {
          document.execCommand(btn.dataset.ceCmd, false, null);
        } catch {}
        syncMasterPagesFromDom();
      });
    });

    hostEl.querySelector('#mm-ce-font-family')?.addEventListener('change', e => {
      tpl.pageSetup.fontFamily = e.target.value;
      tpl.fontFamily = e.target.value;
      renderEditableCanvasWorkspace(hostEl, sheet);
    });
    hostEl.querySelector('#mm-ce-font-size')?.addEventListener('change', e => {
      tpl.pageSetup.fontSize = e.target.value;
      tpl.fontSize = e.target.value;
      renderEditableCanvasWorkspace(hostEl, sheet);
    });

    const insertHtmlAtCursor = (htmlStr) => {
      restoreSelectionAndFocus();
      try {
        document.execCommand('insertHTML', false, htmlStr);
      } catch {
        const firstEl = hostEl.querySelector('.mm-canvas-editable');
        if (firstEl) firstEl.insertAdjacentHTML('beforeend', htmlStr);
      }
      syncMasterPagesFromDom();
    };

    hostEl.querySelectorAll('[data-ce-insert-tok]').forEach(chip => {
      chip.addEventListener('mousedown', e => e.preventDefault());
      chip.addEventListener('click', () => {
        const tok = chip.dataset.ceInsertTok || '';
        restoreSelectionAndFocus();
        try {
          document.execCommand('insertText', false, tok);
        } catch {
          insertHtmlAtCursor(esc(tok));
        }
        syncMasterPagesFromDom();
      });
    });

    hostEl.querySelector('#mm-ce-insert-marker')?.addEventListener('mousedown', e => e.preventDefault());
    hostEl.querySelector('#mm-ce-insert-marker')?.addEventListener('click', () => {
      insertHtmlAtCursor('<p>[[TABEL_MAIL_MERGE]]</p>');
      showToast('✓ Marker [[TABEL_MAIL_MERGE]] disisipkan! Tabel akan mengikuti setting Tab 3 secara dinamis.', 'success');
    });

    hostEl.querySelector('#mm-ce-insert-table')?.addEventListener('mousedown', e => e.preventDefault());
    hostEl.querySelector('#mm-ce-insert-table')?.addEventListener('click', () => {
      const sampleTbl = `
        <table class="smart-word-table" data-col-widths="8,58,34">
          <colgroup><col style="width:8%;"><col style="width:58%;"><col style="width:34%;"></colgroup>
          <thead><tr data-header="true"><th style="text-align:center;">No</th><th style="text-align:center;">Jenis Tagihan / Uraian</th><th style="text-align:center;">Nominal</th></tr></thead>
          <tbody>
            <tr><td style="text-align:center;">1</td><td>Uraian Biaya</td><td style="text-align:right;">Rp 0</td></tr>
            <tr><td colspan="2" style="text-align:right;"><strong>JUMLAH TOTAL</strong></td><td style="text-align:right;"><strong>Rp 0</strong></td></tr>
          </tbody>
        </table><p><br></p>
      `.trim();
      insertHtmlAtCursor(sampleTbl);
    });

    const getSelectedTableRow = () => {
      const sel = window.getSelection();
      let node = sel?.anchorNode || session.lastSavedRange?.startContainer;
      if (node && node.nodeType === 3) node = node.parentNode;
      return node?.closest ? node.closest('tr') : null;
    };

    hostEl.querySelector('#mm-ce-add-row')?.addEventListener('mousedown', e => e.preventDefault());
    hostEl.querySelector('#mm-ce-add-row')?.addEventListener('click', () => {
      restoreSelectionAndFocus();
      const tr = getSelectedTableRow();
      if (!tr) {
        showToast('Klik dulu di dalam baris tabel yang ingin ditambah baris.', 'warning');
        return;
      }
      const newTr = tr.cloneNode(true);
      newTr.removeAttribute('data-header');
      newTr.querySelectorAll('td,th').forEach(c => {
        if (c.tagName.toLowerCase() === 'th') {
          const td = document.createElement('td');
          td.innerHTML = '-';
          c.replaceWith(td);
        } else {
          c.innerHTML = '-';
        }
      });
      tr.parentNode?.insertBefore(newTr, tr.nextSibling);
      syncMasterPagesFromDom();
    });

    hostEl.querySelector('#mm-ce-del-row')?.addEventListener('mousedown', e => e.preventDefault());
    hostEl.querySelector('#mm-ce-del-row')?.addEventListener('click', () => {
      restoreSelectionAndFocus();
      const tr = getSelectedTableRow();
      if (!tr) {
        showToast('Klik dulu di dalam baris tabel yang ingin dihapus.', 'warning');
        return;
      }
      const tbody = tr.closest('tbody');
      if (tbody && tbody.querySelectorAll('tr').length <= 1) {
        showToast('Minimal 1 baris harus tersisa di tabel.', 'warning');
        return;
      }
      tr.remove();
      syncMasterPagesFromDom();
    });

    hostEl.querySelector('#mm-ce-add-page')?.addEventListener('click', () => {
      syncMasterPagesFromDom();
      tpl.masterPages.push({ id: `mm-page-${Date.now()}`, html: '<p><br></p>' });
      renderEditableCanvasWorkspace(hostEl, sheet);
    });

    hostEl.querySelectorAll('.mm-ce-del-page').forEach(btn => {
      btn.addEventListener('click', () => {
        syncMasterPagesFromDom();
        const idx = Number(btn.dataset.pageIdx);
        if (tpl.masterPages.length > 1 && idx > 0) {
          tpl.masterPages.splice(idx, 1);
          renderEditableCanvasWorkspace(hostEl, sheet);
        }
      });
    });

    hostEl.querySelector('#mm-btn-ai-map-canvas')?.addEventListener('click', async () => {
      if (!sheet.headers || sheet.headers.length === 0) {
        showToast('Upload atau muat data Excel terlebih dahulu agar AI tahu kolomnya.', 'warning');
        return;
      }
      syncMasterPagesFromDom();
      const activeHtml = tpl.masterPages.map(p => p.html).join('\n<!-- PAGE BREAK -->\n');
      session.aiBusy = true;
      renderEditableCanvasWorkspace(hostEl, sheet);
      try {
        const res = await mapPlaceholdersToCanvasTemplateWithAi({
          masterHtml: activeHtml,
          headers: sheet.headers,
          sampleRows: sheet.records.slice(0, 4),
          userGoal: session.aiPrompt,
          currentTemplate: tpl
        });
        const splitPages = res.html.split(/\s*<!--\s*PAGE BREAK\s*-->\s*/i).map((h, i) => ({
          id: tpl.masterPages?.[i]?.id || `mm-ai-p-${i + 1}`,
          html: h.trim() || '<p><br></p>'
        }));
        tpl.masterPages = splitPages;
        if (res.recipientField) tpl.recipientField = res.recipientField;
        if (res.groupByField !== undefined) tpl.groupByField = res.groupByField;
        if (res.tableConfig) tpl.tableConfig = res.tableConfig;
        syncMasterCanvasSignature(session, { preserveLayout: true });
        session.aiAnalysisNote = res.analysisNote;
        session.aiBusy = false;
        showToast('✓ AI berhasil memetakan placeholder & tabel Excel ke template kanvas!', 'success');
        renderFull();
      } catch (err) {
        session.aiBusy = false;
        showToast(`Gagal pemetaan AI: ${err.message}`, 'error');
        renderEditableCanvasWorkspace(hostEl, sheet);
      }
    });

    if (pagesBox) {
      attachInteractiveImages(pagesBox, {
        onMutate: () => {
          syncMasterPagesFromDom();
        }
      });
      attachInteractiveSignatureElements(pagesBox, {
        onMutate: (_evt, detail) => {
          syncMasterPagesFromDom();
          if (detail?.role) {
            const cfg = normalizeSignatureConfig(session.template.signatureConfig);
            const r = detail.role;
            if (r === 'admin') {
              if (detail.wrapMode) cfg.adminWrapMode = detail.wrapMode;
              if (Number.isFinite(detail.oxCm)) cfg.adminOffsetXCm = detail.oxCm;
              if (Number.isFinite(detail.oyCm)) cfg.adminOffsetYCm = detail.oyCm;
              if (Number.isFinite(detail.widthCm)) cfg.adminSigWidthCm = detail.widthCm;
            } else if (r === 'kepsek') {
              if (detail.wrapMode) cfg.kepsekWrapMode = detail.wrapMode;
              if (Number.isFinite(detail.oxCm)) cfg.kepsekOffsetXCm = detail.oxCm;
              if (Number.isFinite(detail.oyCm)) cfg.kepsekOffsetYCm = detail.oyCm;
              if (Number.isFinite(detail.widthCm)) cfg.kepsekSigWidthCm = detail.widthCm;
            } else if (r === 'qr') {
              if (detail.wrapMode) cfg.qrWrapMode = detail.wrapMode;
              if (Number.isFinite(detail.oxCm)) cfg.qrOffsetXCm = detail.oxCm;
              if (Number.isFinite(detail.oyCm)) cfg.qrOffsetYCm = detail.oyCm;
              if (Number.isFinite(detail.widthCm)) cfg.qrSizeCm = detail.widthCm;
            }
            session.template.signatureConfig = cfg;
          }
        }
      });
    }
  };

  const openVaultTemplatePickerModal = () => {
    container.querySelector('#mm-vault-picker-modal')?.remove();
    const vault = store.getLetterVault?.() || [];
    const overlay = document.createElement('div');
    overlay.id = 'mm-vault-picker-modal';
    overlay.className = 'modal-overlay';

    let searchQ = '';
    const drawList = () => {
      const q = searchQ.trim().toLowerCase();
      const filtered = vault.filter(item => {
        if (!q) return true;
        return `${item.title || ''} ${item.category || ''} ${item.perihal || ''} ${item.targetPerson || ''}`
          .toLowerCase().includes(q);
      });

      const listEl = overlay.querySelector('#mm-vp-list');
      if (!listEl) return;
      if (filtered.length === 0) {
        listEl.innerHTML = '<div style="text-align:center;padding:24px;color:#64748b;">Tidak ada template di Gudang Surat yang cocok.</div>';
        return;
      }

      listEl.innerHTML = filtered.map(item => {
        const isSmart = Boolean(item.smartPagesSnapshot?.pages?.length);
        const paperLabel = String(
          item.smartPagesSnapshot?.letterOptions?.paperSize
          || item.document?.paperSize
          || item.document?.pageSetup?.paperSize
          || 'A4'
        ).toUpperCase();
        return `
          <div class="mm-vp-item">
            <div style="flex:1;min-width:0;">
              <div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;margin-bottom:3px;">
                <span class="status-chip status-chip-green" style="font-size:10px;">${esc(item.category || 'Surat')}</span>
                <span class="status-chip status-chip-blue" style="font-size:10px;">${isSmart ? 'Word Pro' : 'Halaman Kerja'} &bull; ${esc(paperLabel)}</span>
              </div>
              <strong style="font-size:13px;color:#0f172a;display:block;">${esc(item.title || 'Tanpa Judul')}</strong>
              <small style="color:#64748b;font-size:11.5px;">${esc(item.perihal || item.summary || '-')}</small>
            </div>
            <button type="button" class="btn btn-sm btn-primary mm-vp-pick" data-id="${esc(item.id)}">
              Pakai Template →
            </button>
          </div>
        `;
      }).join('');

      listEl.querySelectorAll('.mm-vp-pick').forEach(btn => {
        btn.addEventListener('click', () => {
          const picked = vault.find(v => v.id === btn.dataset.id);
          if (!picked) return;
          try {
            importDocumentToMailMergeSession({ sourceType: 'vault', vaultLetter: picked });
            overlay.remove();
            showToast(`✓ Template "${picked.title}" dimuat dari Gudang Surat!`, 'success');
            renderFull();
          } catch (err) {
            showToast(err.message || 'Gagal memuat template Gudang.', 'error');
          }
        });
      });
    };

    overlay.innerHTML = `
      <div class="modal-card" style="max-width: 680px; width: 95%;">
        <div class="modal-header">
          <h3 style="margin:0;display:inline-flex;align-items:center;gap:8px;">
            ${uiIcon('vault', 17)}
            <span>Pilih Surat dari Gudang untuk Template Mail Merge</span>
          </h3>
          <button type="button" class="btn btn-sm btn-secondary btn-square-sm" id="mm-vp-close">${uiIcon('x', 14)}</button>
        </div>
        <div class="modal-body" style="display:grid;gap:12px;">
          <input type="search" id="mm-vp-search" class="form-control" placeholder="Cari judul surat tagihan / undangan / keterangan di Gudang..." />
          <div id="mm-vp-list" class="mm-vp-list"></div>
        </div>
      </div>
    `;

    document.body.appendChild(overlay);
    overlay.addEventListener('click', e => { if (e.target === overlay) overlay.remove(); });
    overlay.querySelector('#mm-vp-close').onclick = () => overlay.remove();
    overlay.querySelector('#mm-vp-search').addEventListener('input', e => {
      searchQ = e.target.value;
      drawList();
    });
    drawList();
  };

  const buildDataPanelHtml = (sheet) => {
    const filtered = getFilteredRecords(sheet);
    const activeCount = (sheet.records || []).filter(r => r._included !== false).length;
    const displayCols = (sheet.headers || []).slice(0, 12);
    const activeRombels = Array.isArray(session.simdikRombels)
      ? session.simdikRombels.filter(r => r.isActiveSemester)
      : [];

    return `
      <div class="mm-panel-section">
        <div style="background:#f0fdf4;border:1px solid #86efac;border-radius:10px;padding:9px 11px;margin-bottom:8px;">
          <div style="display:flex;align-items:center;justify-content:space-between;gap:6px;margin-bottom:6px;flex-wrap:wrap;">
            <strong style="font-size:12px;color:#065f46;display:inline-flex;align-items:center;gap:5px;">
              ${uiIcon('school', 13)} <span>Tarik Data Siswa Live dari SIMDIK Sekolah</span>
            </strong>
            <span style="font-size:10.5px;color:#15803d;font-weight:600;">Otomatis SMP &amp; SMK</span>
          </div>
          <div style="display:flex;gap:6px;flex-wrap:wrap;align-items:center;">
            <select id="mm-simdik-filter" class="form-control" style="flex:1;min-width:155px;height:31px;font-size:11.5px;padding:3px 8px;">
              <option value="LEVEL:SMK" ${session.simdikFilter === 'LEVEL:SMK' ? 'selected' : ''}>Semua Siswa Aktif SMK</option>
              <option value="LEVEL:SMP" ${session.simdikFilter === 'LEVEL:SMP' ? 'selected' : ''}>Semua Siswa Aktif SMP</option>
              <option value="LEVEL:ALL" ${session.simdikFilter === 'LEVEL:ALL' ? 'selected' : ''}>Semua Siswa Aktif (SMP &amp; SMK)</option>
              ${activeRombels.length > 0 ? `
                <optgroup label="Per Rombel / Kelas Aktif">
                  ${activeRombels.map(r => {
                    const val = `ROMBEL:${r.id}`;
                    return `<option value="${esc(val)}" ${session.simdikFilter === val ? 'selected' : ''}>[${esc(r.schoolLevel)}] ${esc(r.className)} (${r.studentCount} siswa)</option>`;
                  }).join('')}
                </optgroup>
              ` : ''}
            </select>
            <button type="button" id="mm-btn-fetch-simdik" class="btn btn-sm btn-primary" ${session.simdikBusy ? 'disabled' : ''} title="Muat daftar siswa live dari SIMDIK ke tabel Mail Merge">
              ${uiIcon(session.simdikBusy ? 'loader' : 'download', 12, session.simdikBusy ? 'spin-icon' : '')}
              <span>${session.simdikBusy ? 'Memuat...' : 'Tarik Siswa'}</span>
            </button>
            <button type="button" id="mm-btn-enrich-simdik" class="btn btn-sm btn-secondary" ${session.simdikBusy ? 'disabled' : ''} title="Lengkapi NIS, Kelas, Orang Tua, &amp; Alamat pada tabel Excel aktif berdasarkan kecocokan NIS/Nama">
              ${uiIcon('plug', 12)} <span>Lengkapi Excel</span>
            </button>
          </div>
        </div>

        <div class="mm-upload-dropzone" id="mm-dropzone">
          <div class="mm-upload-icon">${uiIcon('upload', 20)}</div>
          <div style="flex:1;min-width:170px;">
            <strong style="display:block;font-size:13px;color:#0f172a;">Upload Excel (.xlsx) atau CSV</strong>
            <small style="display:block;font-size:11px;color:#475569;margin-top:2px;">
              Aktif: <strong>${esc(session.fileName)}</strong> (${sheet.records.length} baris, ${sheet.headers.length} kolom)
            </small>
          </div>
          <div style="display:flex;gap:6px;flex-wrap:wrap;">
            <label class="btn btn-sm btn-primary" style="cursor:pointer;">
              ${uiIcon('upload', 13)} <span>Pilih Excel</span>
              <input type="file" id="mm-file-input" accept=".xlsx,.xls,.csv,.tsv,.txt,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv" class="hidden" />
            </label>
            <button type="button" id="mm-btn-toggle-paste" class="btn btn-sm btn-secondary">
              ${uiIcon('clipboard', 13)} <span>Tempel</span>
            </button>
          </div>
        </div>

        ${session.pasteVisible ? `
          <div class="mm-paste-box">
            <label style="font-size:11.5px;font-weight:700;color:#0f172a;">Tempel (Ctrl+V) baris tabel dari Excel / Google Sheets:</label>
            <textarea id="mm-paste-textarea" class="form-control" rows="4" placeholder="Nama_Siswa&#9;Kelas&#9;SPP&#9;Total"></textarea>
            <div style="display:flex;gap:8px;justify-content:flex-end;">
              <button type="button" id="mm-btn-cancel-paste" class="btn btn-sm btn-secondary">Batal</button>
              <button type="button" id="mm-btn-apply-paste" class="btn btn-sm btn-primary">Proses Data</button>
            </div>
          </div>
        ` : ''}

        <!-- AI Analyzer Card -->
        <div class="mm-ai-card">
          <div class="mm-ai-card-head">
            <div style="display:inline-flex;align-items:center;gap:7px;">
              <span class="mm-ai-spark">${uiIcon('sparkle', 14)}</span>
              <div>
                <strong style="font-size:12.5px;color:#064e3b;">Analisa AI Struktur Excel &amp; Rancangan Surat</strong>
                <div style="font-size:11px;color:#047857;">Bisa menyusun tabel dinamis dari nol ATAU memetakan Excel ke template Word Pro / Gudang Anda.</div>
              </div>
            </div>
          </div>
          <div class="mm-ai-controls">
            <input type="text" id="mm-ai-goal" class="form-control" value="${esc(session.aiPrompt)}" placeholder="Arahan AI (opsional, mis. 'Petakan SPP XI, SPP XII, PKL ke tabel')..." />
            <button type="button" id="mm-btn-ai-analyze" class="btn btn-sm btn-primary" ${session.aiBusy ? 'disabled' : ''}>
              ${uiIcon('bot', 13)} <span>${session.aiBusy ? 'Menganalisa...' : 'Analisa AI'}</span>
            </button>
          </div>
          ${session.aiAnalysisNote ? `<div class="mm-ai-note">${uiIcon('checkCircle', 13)} <span>${esc(session.aiAnalysisNote)}</span></div>` : ''}
        </div>

        <div class="mm-data-toolbar">
          ${session.sheets.length > 1 ? `
            <select id="mm-select-sheet" class="form-control" style="max-width:170px;font-size:12px;">
              ${session.sheets.map(s => `<option value="${esc(s.name)}" ${s.name === sheet.name ? 'selected' : ''}>Sheet: ${esc(s.name)} (${s.records.length})</option>`).join('')}
            </select>
          ` : ''}
          <input type="search" id="mm-search-rows" class="form-control" value="${esc(session.rowSearchQuery)}" placeholder="Cari siswa / kelas / nominal..." style="flex:1;min-width:140px;font-size:12px;" />
          <button type="button" id="mm-btn-check-all" class="btn btn-sm btn-secondary">Semua</button>
          <button type="button" id="mm-btn-uncheck-all" class="btn btn-sm btn-secondary">Nol</button>
        </div>

        <div class="mm-data-summary-line">
          <span>Terpilih: <strong style="color:#15803d;">${activeCount}</strong> dari <strong>${sheet.records.length}</strong> baris</span>
          <span>${sheet.headers.length} kolom</span>
        </div>

        <div class="mm-table-scroll">
          <table class="mm-data-table">
            <thead>
              <tr>
                <th style="width:32px;text-align:center;">✓</th>
                <th style="width:32px;text-align:center;">#</th>
                ${displayCols.map(h => `<th>${esc(h)}</th>`).join('')}
                ${sheet.headers.length > displayCols.length ? `<th>+${sheet.headers.length - displayCols.length}</th>` : ''}
              </tr>
            </thead>
            <tbody>
              ${filtered.length === 0
                ? `<tr><td colspan="${displayCols.length + 3}" style="text-align:center;padding:18px;color:#64748b;">Tidak ada baris cocok.</td></tr>`
                : filtered.slice(0, 150).map((row) => `
                  <tr class="${row._included === false ? 'is-unchecked' : ''}">
                    <td style="text-align:center;">
                      <input type="checkbox" class="mm-row-chk" data-rowid="${esc(row._rowId)}" ${row._included !== false ? 'checked' : ''} />
                    </td>
                    <td style="text-align:center;color:#64748b;">${row._rowNum}</td>
                    ${displayCols.map(h => `<td title="${esc(row[h] || '')}">${esc(row[h] || '-')}</td>`).join('')}
                    ${sheet.headers.length > displayCols.length ? '<td style="color:#94a3b8;">…</td>' : ''}
                  </tr>
                `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;
  };

  const buildLetterPanelHtml = (sheet) => {
    const tpl = session.template;
    const isCanvasMode = tpl.masterMode === 'canvas_html';
    const setup = normalizeTemplatePageSetup(tpl.pageSetup, store.getLetterOptions?.() || {});
    const margins = setup.margins || { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 };
    const codeOptions = Object.entries(LETTER_TYPE_CODES).map(([code, meta]) =>
      `<option value="${esc(code)}" ${tpl.kodeJenisSurat === code ? 'selected' : ''}>${esc(code)} — ${esc(meta.label)}</option>`
    ).join('');

    return `
      <div class="mm-panel-section">
        <!-- Status Sumber Template & Akses Cepat Preset -->
        ${isCanvasMode ? `
          <div class="mm-source-status-box">
            <div>
              <strong style="font-size:12.5px;color:#064e3b;">✓ Mode Kanvas Bebas Aktif</strong>
              <div style="font-size:11.5px;color:#047857;margin-top:2px;">Sumber: <strong>${esc(tpl.sourceLabel || 'Dokumen Kanvas')}</strong></div>
            </div>
            <div style="display:flex;gap:6px;flex-wrap:wrap;margin-top:6px;">
              <button type="button" id="mm-btn-switch-right-canvas" class="btn btn-sm btn-primary">✏️ Edit Teks Surat di Kanvas</button>
              <button type="button" id="mm-btn-reset-to-preset" class="btn btn-sm btn-secondary">🔄 Ganti ke Preset Bawaan</button>
            </div>
          </div>
        ` : `
          <div class="mm-field-group">
            <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;margin-bottom:5px;">
              <label class="mm-label" style="margin:0;">Preset Cepat:</label>
              <button type="button" id="mm-btn-open-canvas-editor" class="btn btn-sm btn-secondary" style="font-size:11px;padding:3px 9px;">✏️ Edit Bebas seperti Word</button>
            </div>
            <div class="mm-preset-grid">
              ${Object.values(MAIL_MERGE_PRESETS).map(p => `
                <button type="button" class="mm-preset-card ${tpl.id === p.id ? 'is-active' : ''}" data-mm-preset="${esc(p.id)}">
                  <strong>${esc(p.name)}</strong>
                  <small>${esc(p.badge)}</small>
                </button>
              `).join('')}
            </div>
          </div>
        `}

        <!-- Setup Nomor, Unit, Kertas & Margin -->
        <div class="mm-form-grid-2">
          <div>
            <label class="mm-label" for="mm-input-code">Kode Jenis Surat</label>
            <select id="mm-input-code" class="form-control">${codeOptions}</select>
          </div>
          <div>
            <label class="mm-label" for="mm-input-unit">Unit Sekolah &amp; Kop</label>
            <select id="mm-input-unit" class="form-control">
              <option value="auto" ${tpl.unitMode === 'auto' ? 'selected' : ''}>Otomatis per Baris (SMP/SMK)</option>
              <option value="smk" ${tpl.unitMode === 'smk' ? 'selected' : ''}>Paksa Semua SMK</option>
              <option value="smp" ${tpl.unitMode === 'smp' ? 'selected' : ''}>Paksa Semua SMP</option>
            </select>
          </div>
          <div>
            <label class="mm-label" for="mm-input-seq">Nomor Urut Awal</label>
            <input type="number" id="mm-input-seq" class="form-control" min="1" value="${esc(session.startSequence)}" />
          </div>
          <div>
            <label class="mm-label" for="mm-input-date">Tanggal Surat</label>
            <input type="text" id="mm-input-date" class="form-control" value="${esc(session.letterDateText)}" />
          </div>
          <div>
            <label class="mm-label" for="mm-input-paper">Ukuran Kertas (Cetak &amp; Word)</label>
            <select id="mm-input-paper" class="form-control">
              <option value="a4" ${setup.paperSize === 'a4' ? 'selected' : ''}>A4 (21 x 29.7 cm)</option>
              <option value="f4" ${setup.paperSize === 'f4' ? 'selected' : ''}>F4 / Folio (21.5 x 33 cm)</option>
              <option value="letter" ${setup.paperSize === 'letter' ? 'selected' : ''}>Letter</option>
              <option value="legal" ${setup.paperSize === 'legal' ? 'selected' : ''}>Legal</option>
            </select>
          </div>
          <div>
            <label class="mm-label" for="mm-input-signer">Penanda Tangan</label>
            <select id="mm-input-signer" class="form-control">
              <option value="kepala_sekolah" ${tpl.signerRole !== 'tata_usaha' ? 'selected' : ''}>Kepala Sekolah</option>
              <option value="tata_usaha" ${tpl.signerRole === 'tata_usaha' ? 'selected' : ''}>Kepala Tata Usaha</option>
            </select>
          </div>
        </div>

        <!-- Pengaturan Margin Fisik -->
        <div class="mm-subcard">
          <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;flex-wrap:wrap;margin-bottom:6px;">
            <strong style="font-size:12px;color:#0f172a;">Margin Cetak &amp; Kertas (cm)</strong>
            <div style="display:flex;gap:4px;">
              <button type="button" class="btn btn-sm btn-secondary mm-margin-preset" data-m="1.27,1.27,1.27,1.27" style="font-size:10.5px;padding:2px 7px;">Sempit 1.27</button>
              <button type="button" class="btn btn-sm btn-secondary mm-margin-preset" data-m="1.5,1.5,1.5,1.5" style="font-size:10.5px;padding:2px 7px;">Sedang 1.5</button>
              <button type="button" class="btn btn-sm btn-secondary mm-margin-preset" data-m="2,2,2.5,2" style="font-size:10.5px;padding:2px 7px;">Dinas</button>
            </div>
          </div>
          <div style="display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:6px;">
            <div><label class="mm-label">Atas</label><input type="number" step="0.1" id="mm-m-top" class="form-control" value="${esc(margins.top)}" /></div>
            <div><label class="mm-label">Bawah</label><input type="number" step="0.1" id="mm-m-bottom" class="form-control" value="${esc(margins.bottom)}" /></div>
            <div><label class="mm-label">Kiri</label><input type="number" step="0.1" id="mm-m-left" class="form-control" value="${esc(margins.left)}" /></div>
            <div><label class="mm-label">Kanan</label><input type="number" step="0.1" id="mm-m-right" class="form-control" value="${esc(margins.right)}" /></div>
          </div>
          <div style="display:grid;gap:6px;margin-top:9px;">
            <label style="display:inline-flex;align-items:center;gap:7px;font-size:12px;font-weight:600;cursor:pointer;">
              <input type="checkbox" id="mm-chk-hide-zero-rows" ${tpl.hideZeroTableRows !== false ? 'checked' : ''} />
              <span>Otomatis sembunyikan baris tabel bernilai Rp 0 / kosong per siswa</span>
            </label>
            <label style="display:inline-flex;align-items:center;gap:7px;font-size:12px;font-weight:600;cursor:pointer;">
              <input type="checkbox" id="mm-chk-sync-nomor" ${tpl.autoSyncNomor !== false ? 'checked' : ''} />
              <span>Naikkan Nomor Surat otomatis berurutan tiap penerima</span>
            </label>
          </div>
        </div>

        <!-- Pengaturan Tanda Tangan Ganda (Kiri Admin Keuangan + Kanan Kepsek Barcode QR) -->
        ${(() => {
          const sigCfg = normalizeSignatureConfig(tpl.signatureConfig);
          const stProfile = store.getState().schoolProfile || {};
          const previewSchool = resolveSchoolProfileForUnit(
            tpl.unitMode === 'smp' ? 'smp' : 'smk',
            stProfile,
            store.getState().kopGallery || []
          );
          const hasAdminSig = Boolean(previewSchool.adminFinanceSignatureImage);
          const hasKepsekSig = Boolean(previewSchool.principalSignatureImage);
          return `
            <div id="mm-sig-card" class="mm-subcard" style="background:#f0fdf4;border-color:#bbf7d0;">
              <div style="display:flex;justify-content:space-between;align-items:center;gap:6px;flex-wrap:wrap;margin-bottom:8px;">
                <strong style="font-size:12.5px;color:#064e3b;">Tanda Tangan &amp; Pengesahan Surat</strong>
                <button type="button" id="mm-btn-goto-profile-sig" class="btn btn-sm btn-secondary" style="font-size:10.5px;padding:2px 8px;">⚙️ Kelola Gambar TTD di Profil</button>
              </div>
              <div style="display:grid;gap:7px;">
                <label style="display:inline-flex;align-items:center;gap:7px;font-size:12px;font-weight:700;color:#0f172a;cursor:pointer;">
                  <input type="checkbox" id="mm-chk-left-admin-sig" ${sigCfg.showLeftAdminSig ? 'checked' : ''} />
                  <span>Tampilkan TTD Administrasi Keuangan di Kiri</span>
                </label>
                ${sigCfg.showLeftAdminSig ? `
                  <div style="padding-left:20px;display:grid;gap:6px;">
                    <label style="display:inline-flex;align-items:center;gap:7px;font-size:11.5px;cursor:pointer;">
                      <input type="checkbox" id="mm-chk-left-admin-img" ${sigCfg.useAdminSigImage ? 'checked' : ''} />
                      <span>Tempel gambar TTD digital Admin langsung ${hasAdminSig ? '✓ (Siap)' : '(Belum upload di Profil)'}</span>
                    </label>
                    <div class="mm-form-grid-2">
                      <div><label class="mm-label">Salam Kiri</label><input type="text" id="mm-sig-left-lead" class="form-control" value="${esc(sigCfg.leftLead || previewSchool.adminFinanceLead || 'Hormat kami')}" /></div>
                      <div><label class="mm-label">Jabatan Kiri</label><input type="text" id="mm-sig-left-title" class="form-control" value="${esc(sigCfg.leftTitle || previewSchool.adminFinanceTitle || 'Bagian Administrasi')}" /></div>
                    </div>
                    <div><label class="mm-label">Nama Admin Keuangan</label><input type="text" id="mm-sig-left-name" class="form-control" value="${esc(sigCfg.leftName || previewSchool.adminFinanceName || previewSchool.tuName || 'Tanti Nurkomalasari, S.Pd')}" /></div>
                  </div>
                ` : ''}
                <div style="border-top:1px dashed #86efac;padding-top:7px;margin-top:2px;">
                  <label style="display:inline-flex;align-items:center;gap:7px;font-size:12px;font-weight:700;color:#0f172a;cursor:pointer;">
                    <input type="checkbox" id="mm-chk-right-kepsek-sig" ${sigCfg.showRightKepsekSig ? 'checked' : ''} />
                    <span>Tampilkan TTD Kepala Sekolah / TU di Kanan</span>
                  </label>
                  ${sigCfg.showRightKepsekSig ? `
                    <div style="margin-top:6px;">
                      <label class="mm-label" for="mm-sig-right-qr-mode">Pengesahan TTD Kanan</label>
                      <select id="mm-sig-right-qr-mode" class="form-control">
                        <option value="qr" ${sigCfg.rightQrMode === 'qr' ? 'selected' : ''}>📱 Sahkan Barcode QR Unik per Halaman</option>
                        <option value="digital" ${sigCfg.rightQrMode === 'digital' ? 'selected' : ''}>✒️ TTD Digital Kepala Sekolah ${hasKepsekSig ? '✓' : '(Belum upload)'}</option>
                        <option value="manual" ${sigCfg.rightQrMode === 'manual' ? 'selected' : ''}>✍️ Kosongan TTD Manual (Pulpen)</option>
                      </select>
                    </div>
                  ` : ''}
                </div>
                <div style="border-top:1px dashed #86efac;padding-top:7px;margin-top:2px;display:grid;gap:6px;">
                  <div class="mm-form-grid-2">
                    <div>
                      <label class="mm-label">Geser TTD Kanan (<span id="mm-tab-val-gap">${sigCfg.sigGapPct}%</span>)</label>
                      <input type="range" id="mm-tab-range-gap" min="0" max="30" step="2" value="${sigCfg.sigGapPct}" style="width:100%;" />
                    </div>
                    <div>
                      <label class="mm-label">Ukuran Barcode QR (<span id="mm-tab-val-qr">${sigCfg.qrSizeCm} cm</span>)</label>
                      <input type="range" id="mm-tab-range-qr" min="1.6" max="3.8" step="0.1" value="${sigCfg.qrSizeCm}" style="width:100%;" />
                    </div>
                    <div>
                      <label class="mm-label">Ukuran TTD Admin Kiri (<span id="mm-tab-val-admin-img">${sigCfg.adminSigWidthCm} cm</span>)</label>
                      <input type="range" id="mm-tab-range-admin-img" min="1.8" max="5.0" step="0.1" value="${sigCfg.adminSigWidthCm}" style="width:100%;" />
                    </div>
                    <div>
                      <label class="mm-label">Ukuran TTD Kepsek (<span id="mm-tab-val-kepsek-img">${sigCfg.kepsekSigWidthCm} cm</span>)</label>
                      <input type="range" id="mm-tab-range-kepsek-img" min="1.8" max="5.0" step="0.1" value="${sigCfg.kepsekSigWidthCm}" style="width:100%;" />
                    </div>
                  </div>
                </div>
              </div>
            </div>
          `;
        })()}

        ${!isCanvasMode ? `
          <div class="mm-placeholder-bar">
            <div style="font-size:11px;font-weight:700;color:#0f172a;margin-bottom:4px;">Klik tag untuk menyisipkan ke kolom teks di bawah:</div>
            <div class="mm-chip-list">
              ${(sheet.headers || []).map(h => `<button type="button" class="mm-token-chip" data-mm-token="{{${esc(h)}}}">{{${esc(h)}}}</button>`).join('')}
            </div>
          </div>
          <div>
            <label class="mm-label" for="mm-input-title">Judul Surat</label>
            <input type="text" id="mm-input-title" class="form-control mm-track-focus" value="${esc(tpl.letterTitle)}" />
          </div>
          <div>
            <label class="mm-label" for="mm-input-hal">Perihal</label>
            <input type="text" id="mm-input-hal" class="form-control mm-track-focus" value="${esc(tpl.halTemplate || '')}" />
          </div>
          <div>
            <label class="mm-label" for="mm-input-tujuan">Tujuan (Kepada Yth.)</label>
            <textarea id="mm-input-tujuan" class="form-control mm-track-focus" rows="3">${esc(tpl.tujuanTemplate || '')}</textarea>
          </div>
          <div>
            <label class="mm-label" for="mm-input-opening">Paragraf Pembuka</label>
            <textarea id="mm-input-opening" class="form-control mm-track-focus" rows="4">${esc(tpl.openingText || '')}</textarea>
          </div>
          <div>
            <label class="mm-label" for="mm-input-closing">Paragraf Penutup</label>
            <textarea id="mm-input-closing" class="form-control mm-track-focus" rows="3">${esc(tpl.closingText || '')}</textarea>
          </div>
        ` : ''}
      </div>
    `;
  };

  const buildTablePanelHtml = (sheet) => {
    const tpl = session.template;
    const cfg = tpl.tableConfig || {};
    const mode = cfg.mode || 'breakdown_rows';
    const headers = sheet.headers || [];

    const headerOptions = (selectedVal, emptyLabel = '-- Pilih Kolom Excel --') => `
      <option value="">${emptyLabel}</option>
      ${headers.map(h => `<option value="${esc(h)}" ${h === selectedVal ? 'selected' : ''}>${esc(h)}</option>`).join('')}
    `;

    let rowsEditorHtml = '';
    if (mode === 'breakdown_rows') {
      const items = cfg.breakdownItems || [];
      rowsEditorHtml = `
        <div class="mm-subcard">
          <strong style="font-size:12px;color:#0f172a;display:block;margin-bottom:6px;">Header Kolom Tabel Rincian</strong>
          <div class="mm-form-grid-2">
            <div><label class="mm-label">No</label><input type="text" id="mm-tbl-col-no" class="form-control" value="${esc(cfg.colNoHeader || 'No')}" /></div>
            <div><label class="mm-label">Uraian</label><input type="text" id="mm-tbl-col-label" class="form-control" value="${esc(cfg.colLabelHeader || 'Jenis Biaya / Uraian')}" /></div>
            <div><label class="mm-label">Nominal</label><input type="text" id="mm-tbl-col-val" class="form-control" value="${esc(cfg.colValueHeader || 'Nominal')}" /></div>
            <div><label class="mm-label">Keterangan</label><input type="text" id="mm-tbl-col-note" class="form-control" value="${esc(cfg.colNoteHeader || 'Keterangan')}" /></div>
          </div>
          <div style="display:flex;gap:12px;flex-wrap:wrap;margin-top:8px;">
            <label style="display:inline-flex;align-items:center;gap:5px;font-size:11.5px;"><input type="checkbox" id="mm-chk-no-col" ${cfg.showNoCol !== false ? 'checked' : ''}/> Kolom No</label>
            <label style="display:inline-flex;align-items:center;gap:5px;font-size:11.5px;"><input type="checkbox" id="mm-chk-note-col" ${cfg.showNoteCol !== false ? 'checked' : ''}/> Kolom Keterangan</label>
            <label style="display:inline-flex;align-items:center;gap:5px;font-size:11.5px;"><input type="checkbox" id="mm-chk-skip-zero" ${cfg.skipZeroOrEmpty !== false ? 'checked' : ''}/> Skip Rp 0</label>
          </div>
        </div>
        <div class="mm-subcard">
          <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;">
            <strong style="font-size:12px;color:#0f172a;">Daftar Baris Item (${items.length})</strong>
            <button type="button" id="mm-btn-add-breakdown" class="btn btn-sm btn-primary">${uiIcon('plus', 13)} <span>Tambah</span></button>
          </div>
          <div class="mm-builder-list">
            ${items.map((it, idx) => `
              <div class="mm-builder-item" data-bk-idx="${idx}">
                <div class="mm-builder-row-fields">
                  <input type="text" class="form-control mm-bk-label" value="${esc(it.label || '')}" placeholder="Label di surat" />
                  <select class="form-control mm-bk-field">${headerOptions(it.field, '-- Manual --')}</select>
                  <select class="form-control mm-bk-format">
                    <option value="currency" ${it.format === 'currency' ? 'selected' : ''}>Rupiah (Rp)</option>
                    <option value="number" ${it.format === 'number' ? 'selected' : ''}>Angka</option>
                    <option value="text" ${it.format === 'text' ? 'selected' : ''}>Teks</option>
                  </select>
                  <input type="text" class="form-control mm-bk-note" value="${esc(it.note || '')}" placeholder="Catatan" />
                </div>
                <div class="mm-builder-item-actions">
                  <button type="button" class="btn btn-sm btn-secondary mm-bk-up" ${idx === 0 ? 'disabled' : ''}>↑</button>
                  <button type="button" class="btn btn-sm btn-secondary mm-bk-down" ${idx === items.length - 1 ? 'disabled' : ''}>↓</button>
                  <button type="button" class="btn btn-sm btn-danger mm-bk-del">✕</button>
                </div>
              </div>
            `).join('')}
          </div>
        </div>
      `;
    } else if (mode === 'columns_grid') {
      const cols = cfg.columns || [];
      rowsEditorHtml = `
        <div class="mm-subcard">
          <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;">
            <strong style="font-size:12px;color:#0f172a;">Kolom Tabel Bebas (${cols.length})</strong>
            <button type="button" id="mm-btn-add-col" class="btn btn-sm btn-primary">${uiIcon('plus', 13)} <span>Tambah Kolom</span></button>
          </div>
          <label style="display:inline-flex;align-items:center;gap:6px;font-size:11.5px;margin-bottom:8px;">
            <input type="checkbox" id="mm-chk-no-col" ${cfg.showNoCol ? 'checked' : ''}/> Kolom Nomor (No)
          </label>
          <div class="mm-builder-list">
            ${cols.map((col, idx) => `
              <div class="mm-builder-item" data-col-idx="${idx}">
                <div class="mm-builder-row-fields">
                  <input type="text" class="form-control mm-cg-header" value="${esc(col.header || '')}" placeholder="Header" />
                  <input type="text" class="form-control mm-cg-tpl" value="${esc(col.valueTemplate || (col.field ? `{{${col.field}}}` : ''))}" placeholder="{{Kolom}}" />
                  <select class="form-control mm-cg-format">
                    <option value="text" ${col.format === 'text' ? 'selected' : ''}>Teks</option>
                    <option value="currency" ${col.format === 'currency' ? 'selected' : ''}>Rupiah (Rp)</option>
                    <option value="number" ${col.format === 'number' ? 'selected' : ''}>Angka</option>
                  </select>
                  <select class="form-control mm-cg-align">
                    <option value="left" ${col.align === 'left' ? 'selected' : ''}>Kiri</option>
                    <option value="center" ${col.align === 'center' ? 'selected' : ''}>Tengah</option>
                    <option value="right" ${col.align === 'right' ? 'selected' : ''}>Kanan</option>
                  </select>
                </div>
                <div class="mm-builder-item-actions">
                  <button type="button" class="btn btn-sm btn-secondary mm-cg-up" ${idx === 0 ? 'disabled' : ''}>↑</button>
                  <button type="button" class="btn btn-sm btn-secondary mm-cg-down" ${idx === cols.length - 1 ? 'disabled' : ''}>↓</button>
                  <button type="button" class="btn btn-sm btn-danger mm-cg-del">✕</button>
                </div>
              </div>
            `).join('')}
          </div>
        </div>
      `;
    } else if (mode === 'identity_kv') {
      const kvRows = cfg.identityRows || [];
      rowsEditorHtml = `
        <div class="mm-subcard">
          <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;">
            <strong style="font-size:12px;color:#0f172a;">Baris Label : Nilai (${kvRows.length})</strong>
            <button type="button" id="mm-btn-add-kv" class="btn btn-sm btn-primary">${uiIcon('plus', 13)} <span>Tambah</span></button>
          </div>
          <div class="mm-builder-list">
            ${kvRows.map((r, idx) => `
              <div class="mm-builder-item" data-kv-idx="${idx}">
                <div class="mm-builder-row-fields" style="grid-template-columns:1fr 1.2fr 105px;">
                  <input type="text" class="form-control mm-kv-label" value="${esc(r.label || '')}" placeholder="Label" />
                  <input type="text" class="form-control mm-kv-val" value="${esc(r.valueTemplate || '')}" placeholder="{{Kolom}}" />
                  <select class="form-control mm-kv-fmt">
                    <option value="text" ${r.format !== 'currency' && r.format !== 'number' ? 'selected' : ''}>Teks</option>
                    <option value="currency" ${r.format === 'currency' ? 'selected' : ''}>Rupiah</option>
                    <option value="number" ${r.format === 'number' ? 'selected' : ''}>Angka</option>
                  </select>
                </div>
                <div class="mm-builder-item-actions">
                  <button type="button" class="btn btn-sm btn-secondary mm-kv-up" ${idx === 0 ? 'disabled' : ''}>↑</button>
                  <button type="button" class="btn btn-sm btn-secondary mm-kv-down" ${idx === kvRows.length - 1 ? 'disabled' : ''}>↓</button>
                  <button type="button" class="btn btn-sm btn-danger mm-kv-del">✕</button>
                </div>
              </div>
            `).join('')}
          </div>
        </div>
      `;
    }

    return `
      <div class="mm-panel-section">
        <div class="mm-field-group">
          <label class="mm-label">Format Tabel Dinamis (Untuk [[TABEL_MAIL_MERGE]] / Preset):</label>
          <div class="mm-mode-grid">
            <button type="button" class="mm-mode-card ${mode === 'breakdown_rows' ? 'is-active' : ''}" data-tbl-mode="breakdown_rows">
              <strong>📋 Rincian Item</strong><small>Item biaya ke bawah + total</small>
            </button>
            <button type="button" class="mm-mode-card ${mode === 'columns_grid' ? 'is-active' : ''}" data-tbl-mode="columns_grid">
              <strong>📊 Kolom Bebas</strong><small>Kolom Excel / Multi-baris siswa</small>
            </button>
            <button type="button" class="mm-mode-card ${mode === 'identity_kv' ? 'is-active' : ''}" data-tbl-mode="identity_kv">
              <strong>🪪 Label : Nilai</strong><small>Biodata / Jadwal</small>
            </button>
            <button type="button" class="mm-mode-card ${mode === 'none' ? 'is-active' : ''}" data-tbl-mode="none">
              <strong>📝 Tanpa Tabel</strong><small>Teks penuh</small>
            </button>
          </div>
        </div>

        <div class="mm-form-grid-2">
          <div>
            <label class="mm-label" for="mm-tbl-recipient">Kolom Nama Penerima</label>
            <select id="mm-tbl-recipient" class="form-control">${headerOptions(tpl.recipientField)}</select>
          </div>
          <div>
            <label class="mm-label" for="mm-tbl-groupby">Gabung Multi-Baris per Siswa</label>
            <select id="mm-tbl-groupby" class="form-control">${headerOptions(tpl.groupByField, '-- 1 Baris = 1 Surat --')}</select>
          </div>
          ${mode === 'breakdown_rows' || mode === 'columns_grid' ? `
            <div>
              <label class="mm-label" for="mm-tbl-border">Gaya Garis Tabel</label>
              <select id="mm-tbl-border" class="form-control">
                <option value="grid" ${cfg.borderStyle === 'grid' ? 'selected' : ''}>Kotak Penuh (Grid)</option>
                <option value="sppd" ${cfg.borderStyle === 'sppd' ? 'selected' : ''}>Garis Dinas / SPPD</option>
                <option value="none" ${cfg.borderStyle === 'none' ? 'selected' : ''}>Tanpa Garis</option>
              </select>
            </div>
            <div style="display:flex;align-items:flex-end;padding-bottom:6px;">
              <label style="display:inline-flex;align-items:center;gap:6px;font-size:12px;font-weight:600;cursor:pointer;">
                <input type="checkbox" id="mm-chk-total-row" ${cfg.showTotalRow ? 'checked' : ''} /> <span>Baris Total</span>
              </label>
            </div>
          ` : ''}
        </div>

        ${(mode === 'breakdown_rows' || mode === 'columns_grid') && cfg.showTotalRow ? `
          <div class="mm-form-grid-2">
            <div><label class="mm-label">Teks Label Total</label><input type="text" id="mm-tbl-total-label" class="form-control" value="${esc(cfg.totalLabel || 'JUMLAH TOTAL')}" /></div>
            <div><label class="mm-label">Sumber Kolom Total</label><select id="mm-tbl-total-field" class="form-control">${headerOptions(cfg.totalField, '-- Hitung Otomatis --')}</select></div>
          </div>
        ` : ''}

        ${rowsEditorHtml}
      </div>
    `;
  };

  const renderFull = () => {
    const sheet = getActiveSheet(session);
    const units = buildRecipientUnits(sheet.records, session.template);
    const activePanelHtml = session.activePanel === 'data'
      ? buildDataPanelHtml(sheet)
      : (session.activePanel === 'letter' ? buildLetterPanelHtml(sheet) : buildTablePanelHtml(sheet));

    container.innerHTML = `
      <div class="view-atmosphere view-atmosphere-scroll mm-atmosphere-full">
        <div class="view-shell mm-shell mm-shell-full">
          <!-- Compact Full-Width Top Command Bar -->
          <div class="mm-top-commandbar">
            <div class="mm-top-cmd-left">
              <span class="mm-top-badge">
                ${uiIcon('spreadsheet', 13)}
                <span>MAIL MERGE MASSAL</span>
              </span>
              <h2 class="mm-top-title">Generator Surat Massal + Kanvas Word Pro</h2>
            </div>
            <div class="mm-top-cmd-actions">
              <div class="mm-unit-switch-bar" role="group" title="Alihkan Kop, Kepala Sekolah, TU/Admin, kode nomor &amp; isi dokumen (SMK / SMP)">
                <button type="button" class="mm-unit-pill ${(session.template.unitMode || 'auto') === 'auto' ? 'is-active' : ''}" data-mm-switch-unit="auto">Auto</button>
                <button type="button" class="mm-unit-pill ${session.template.unitMode === 'smk' ? 'is-active' : ''}" data-mm-switch-unit="smk">SMK</button>
                <button type="button" class="mm-unit-pill ${session.template.unitMode === 'smp' ? 'is-active' : ''}" data-mm-switch-unit="smp">SMP</button>
              </div>
              <button type="button" id="mm-btn-import-wordpro" class="btn btn-sm btn-primary" title="Pakai dokumen aktif di Word Pro sebagai template">
                ${uiIcon('sparkle', 13)} <span>Ambil Word Pro</span>
              </button>
              <button type="button" id="mm-btn-import-canvas" class="btn btn-sm btn-secondary" title="Pakai surat dari Halaman Kerja">
                ${uiIcon('docClean', 13)} <span>Halaman Kerja</span>
              </button>
              <button type="button" id="mm-btn-import-vault" class="btn btn-sm btn-secondary" title="Pilih template surat dari Gudang Surat">
                ${uiIcon('vault', 13)} <span>Gudang Surat</span>
              </button>
              <button type="button" id="mm-btn-load-sample" class="btn btn-sm btn-secondary" title="Muat data & surat contoh bawaan">
                ${uiIcon('refresh', 13)} <span>Contoh Data</span>
              </button>
              <button type="button" id="mm-btn-download-sample-xlsx" class="btn btn-sm btn-secondary" title="Unduh template file Excel .xlsx">
                ${uiIcon('download', 13)} <span>Contoh .xlsx</span>
              </button>
            </div>
          </div>

          <!-- 2-Column Studio (Edge-to-Edge Desktop Split) -->
          <div class="mm-studio-grid">
            <section class="ui-card mm-editor-card">
              <div class="mm-tabs-bar">
                <button type="button" class="mm-tab-btn ${session.activePanel === 'data' ? 'is-active' : ''}" data-mm-panel="data">
                  <span>1. Data Excel</span>
                  <span class="mm-tab-pill">${sheet.records.length}</span>
                </button>
                <button type="button" class="mm-tab-btn ${session.activePanel === 'letter' ? 'is-active' : ''}" data-mm-panel="letter">
                  <span>2. Kertas &amp; No</span>
                </button>
                <button type="button" class="mm-tab-btn ${session.activePanel === 'table' ? 'is-active' : ''}" data-mm-panel="table">
                  <span>3. Tabel Dinamis</span>
                </button>
              </div>
              <div class="mm-editor-body ${session.activePanel === 'data' ? 'is-data-tab' : ''}">${activePanelHtml}</div>
            </section>

            <section class="ui-card mm-preview-card">
              <div class="mm-preview-header">
                <div class="mm-right-mode-pills">
                  <button type="button" class="mm-rmode-btn ${session.rightViewMode === 'canvas' ? 'is-active' : ''}" data-mm-rmode="canvas">
                    ${uiIcon('edit', 13)} <span>Edit Kanvas Word</span>
                  </button>
                  <button type="button" class="mm-rmode-btn ${session.rightViewMode === 'preview' ? 'is-active' : ''}" data-mm-rmode="preview">
                    ${uiIcon('eye', 13)} <span>Pratinjau Merge (<span data-mm-batch-count>${units.length}</span>)</span>
                  </button>
                </div>

                <div id="mm-preview-nav-wrap" class="mm-preview-inline-nav ${session.rightViewMode === 'canvas' ? 'hidden' : ''}">
                  <div id="mm-preview-nav-info" class="mm-nav-pills-inline"></div>
                  <div class="mm-preview-nav-btns">
                    <button type="button" id="mm-btn-prev-preview" class="btn btn-sm btn-secondary">‹</button>
                    <select id="mm-select-preview-unit" class="form-control" style="max-width:175px;font-size:11.5px;padding:3px 6px;"></select>
                    <button type="button" id="mm-btn-next-preview" class="btn btn-sm btn-secondary">›</button>
                  </div>
                </div>

                <div style="display:flex;align-items:center;gap:6px;flex-shrink:0;">
                  <select id="mm-select-zoom" class="form-control" style="width:86px;font-size:11.5px;padding:3px 6px;" title="Zoom Kertas">
                    <option value="auto" ${session.canvasZoom === 'auto' ? 'selected' : ''}>Zoom Fit</option>
                    <option value="0.6" ${session.canvasZoom === '0.6' ? 'selected' : ''}>60%</option>
                    <option value="0.75" ${session.canvasZoom === '0.75' ? 'selected' : ''}>75%</option>
                    <option value="0.9" ${session.canvasZoom === '0.9' ? 'selected' : ''}>90%</option>
                    <option value="1" ${session.canvasZoom === '1' ? 'selected' : ''}>100%</option>
                  </select>
                </div>
              </div>

              ${(() => {
                const qSigCfg = normalizeSignatureConfig(session.template?.signatureConfig);
                const isAuthorized = isCurrentBatchAuthorized(session, units);
                const sahkanBtnLabel = qSigCfg.rightQrMode === 'qr'
                  ? (isAuthorized ? `✅ Disahkan (${units.length} QR)` : `🛡️ Sahkan & Buat QR (${units.length})`)
                  : (qSigCfg.rightQrMode === 'digital'
                    ? (isAuthorized ? `✅ Disahkan (TTD Digital)` : `✒️ Sahkan TTD Digital`)
                    : `✍️ Terapkan TTD Manual`);
                return `
                  <div class="mm-quick-sig-bar">
                    <div class="mm-auth-ctl-group">
                      <select id="mm-quick-right-mode" class="form-control mm-quick-select" title="Pilih metode pengesahan Kepala Sekolah / TU">
                        <option value="qr" ${qSigCfg.rightQrMode === 'qr' ? 'selected' : ''}>📱 Barcode QR Unik / Hal</option>
                        <option value="digital" ${qSigCfg.rightQrMode === 'digital' ? 'selected' : ''}>✒️ TTD Digital Kepsek</option>
                        <option value="manual" ${qSigCfg.rightQrMode === 'manual' ? 'selected' : ''}>✍️ TTD Manual</option>
                      </select>
                      <button type="button" id="mm-btn-sahkan" class="btn btn-sm ${isAuthorized ? 'btn-success' : 'btn-primary'}" title="Proses pengesahan surat (membuat Barcode QR / TTD Digital sebelum cetak)">
                        <span>${sahkanBtnLabel}</span>
                      </button>
                    </div>
                    <label class="mm-quick-sig-pill ${qSigCfg.showLeftAdminSig ? 'is-active' : ''}" title="Tampilkan TTD Administrasi Keuangan di sebelah kiri (juga muncul di Edit Kanvas Word)">
                      <input type="checkbox" id="mm-quick-left-admin-toggle" ${qSigCfg.showLeftAdminSig ? 'checked' : ''} />
                      <span>✍️ TTD Admin Kiri</span>
                    </label>
                    <button type="button" id="mm-btn-toggle-sig-tune" class="btn btn-sm ${session.showSigTuneBar ? 'btn-primary' : 'btn-secondary'}" title="Atur ukuran TTD Admin, ukuran TTD Kepsek, Barcode QR, dan geser posisi kolom kanan">
                      📐 Ukuran &amp; Posisi
                    </button>
                    <button type="button" id="mm-quick-goto-sig-tab" class="btn btn-sm btn-secondary" title="Buka pengaturan teks & upload gambar TTD di Profil">
                      ⚙️ Atur TTD
                    </button>
                  </div>
                  ${session.showSigTuneBar ? `
                    <div class="mm-sig-tune-strip">
                      <label class="mm-tune-item">
                        <span>Geser Kanan: <strong id="mm-val-gap">${qSigCfg.sigGapPct}%</strong></span>
                        <input type="range" id="mm-range-sig-gap" min="0" max="30" step="2" value="${qSigCfg.sigGapPct}" />
                      </label>
                      <label class="mm-tune-item">
                        <span>Barcode QR: <strong id="mm-val-qr">${qSigCfg.qrSizeCm} cm</strong></span>
                        <input type="range" id="mm-range-qr-size" min="1.6" max="3.8" step="0.1" value="${qSigCfg.qrSizeCm}" />
                      </label>
                      <label class="mm-tune-item">
                        <span>TTD Admin Kiri: <strong id="mm-val-admin-img">${qSigCfg.adminSigWidthCm} cm</strong></span>
                        <input type="range" id="mm-range-admin-img" min="1.8" max="5.0" step="0.1" value="${qSigCfg.adminSigWidthCm}" />
                      </label>
                      <label class="mm-tune-item">
                        <span>TTD Kepsek: <strong id="mm-val-kepsek-img">${qSigCfg.kepsekSigWidthCm} cm</strong></span>
                        <input type="range" id="mm-range-kepsek-img" min="1.8" max="5.0" step="0.1" value="${qSigCfg.kepsekSigWidthCm}" />
                      </label>
                      <button type="button" id="mm-btn-reset-sig-layout" class="btn btn-sm btn-secondary" title="Kembalikan posisi TTD ke tata letak default rapi di kanan">
                        ↺ Reset
                      </button>
                    </div>
                  ` : ''}
                `;
              })()}

              <div class="mm-batch-actions">
                <button type="button" id="mm-btn-export-combined-docx" class="btn btn-sm btn-primary">
                  ${uiIcon('download', 13)} <span>1 File .docx (<span data-mm-batch-count>${units.length}</span>)</span>
                </button>
                <button type="button" id="mm-btn-export-zip" class="btn btn-sm btn-secondary">
                  ${uiIcon('archive', 13)} <span>ZIP (.docx Terpisah)</span>
                </button>
                <button type="button" id="mm-btn-export-pdf" class="btn btn-sm btn-secondary" title="Unduh langsung semua surat gabungan menjadi 1 berkas PDF">
                  ${uiIcon('filePdf', 13)} <span>Unduh PDF</span>
                </button>
                <button type="button" id="mm-btn-print-all" class="btn btn-sm btn-secondary">
                  ${uiIcon('printer', 13)} <span>Cetak (1 Hal/Siswa)</span>
                </button>
                <button type="button" id="mm-btn-save-outgoing" class="btn btn-sm btn-success" title="Simpan semua surat Mail Merge menjadi 1 arsip gabungan di Surat Keluar">
                  ${uiIcon('sendOut', 13)} <span>Simpan ke Surat Keluar</span>
                </button>
                <button type="button" id="mm-btn-open-wordpro" class="btn btn-sm btn-secondary" title="Buka surat siswa yang dipilih ke Word Pro">
                  ${uiIcon('externalLink', 13)} <span>Buka Word Pro</span>
                </button>
              </div>

              <div id="mm-right-body"></div>
            </section>
          </div>
        </div>
      </div>
    `;

    bindEvents();
    renderRightWorkspace();
  };

  const bindEvents = () => {
    const sheet = getActiveSheet(session);

    // Import from Word Pro / Halaman Kerja / Gudang Surat
    container.querySelector('#mm-btn-import-wordpro')?.addEventListener('click', () => {
      try {
        importDocumentToMailMergeSession({ sourceType: 'wordpro' });
        showToast('✓ Dokumen Word Pro aktif berhasil dimuat sebagai template Mail Merge!', 'success');
        renderFull();
      } catch (err) {
        showToast(err.message || 'Buka dulu dokumen di Word Pro sebelum mengimpor.', 'warning');
      }
    });

    container.querySelector('#mm-btn-import-canvas')?.addEventListener('click', () => {
      try {
        importDocumentToMailMergeSession({ sourceType: 'canvas' });
        showToast('✓ Dokumen Halaman Kerja aktif berhasil dimuat sebagai template Mail Merge!', 'success');
        renderFull();
      } catch (err) {
        showToast(err.message || 'Buka atau isi dulu Halaman Kerja sebelum mengimpor.', 'warning');
      }
    });

    container.querySelector('#mm-btn-import-vault')?.addEventListener('click', () => {
      openVaultTemplatePickerModal();
    });

    // Left tabs & right mode tabs
    container.querySelectorAll('[data-mm-panel]').forEach(btn => {
      btn.addEventListener('click', () => {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        session.activePanel = btn.dataset.mmPanel;
        renderFull();
      });
    });

    container.querySelectorAll('[data-mm-rmode]').forEach(btn => {
      btn.addEventListener('click', () => {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        session.rightViewMode = btn.dataset.mmRmode;
        renderFull();
      });
    });

    container.querySelector('#mm-select-zoom')?.addEventListener('change', (e) => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      session.canvasZoom = e.target.value;
      renderRightWorkspace();
    });

    // Top sample & excel downloads
    container.querySelector('#mm-btn-load-sample')?.addEventListener('click', () => {
      const sampleRecords = SAMPLE_TAGIHAN_ROWS.map((row, idx) => ({
        _rowId: `sample_${idx + 1}`,
        _rowNum: idx + 1,
        _included: true,
        ...row
      }));
      applyNewSpreadsheet({
        sourceType: 'sample',
        fileName: 'Contoh_Tagihan_Keuangan.xlsx',
        activeSheetName: 'Tagihan_Keuangan',
        sheets: [{ name: 'Tagihan_Keuangan', headers: Object.keys(SAMPLE_TAGIHAN_ROWS[0]), records: sampleRecords }]
      }, { autoAnalyze: false });
      showToast('✓ Data contoh Tagihan Keuangan dimuat.', 'success');
      renderFull();
    });

    container.querySelector('#mm-btn-download-sample-xlsx')?.addEventListener('click', async () => {
      try {
        const bytes = await buildSampleXlsxBytes(SAMPLE_TAGIHAN_ROWS, 'blob');
        downloadFile(bytes, 'Contoh_MailMerge_Tagihan_Keuangan.xlsx');
        showToast('✓ File Contoh_MailMerge_Tagihan_Keuangan.xlsx diunduh.', 'success');
      } catch (err) {
        showToast(`Gagal membuat contoh .xlsx: ${err.message}`, 'error');
      }
    });

    // Spreadsheet file upload + paste + SIMDIK Live Pull
    const mapStudentToRowObj = (stu, idx) => ({
      _rowId: `simdik_${stu.id || idx + 1}`,
      _rowNum: idx + 1,
      _included: true,
      NO: String(idx + 1),
      NIS: stu.nis || '',
      NISN: stu.nisn || '',
      NAMA_SISWA: stu.name || '',
      KELAS_JURUSAN: stu.kelasJurusan || stu.className || '',
      KELAS: stu.className || '',
      JURUSAN: stu.majorName || stu.majorCode || '',
      JENJANG: stu.schoolLevel || '',
      JENIS_KELAMIN: stu.gender || '',
      TTL: stu.ttl || '',
      ALAMAT: stu.address || '',
      NAMA_ORTU: stu.parentName || '',
      NO_HP_ORTU: stu.parentPhone || '',
      WALI_KELAS: stu.homeroomTeacher || '',
      TAHUN_AJARAN: stu.academicYear || ''
    });

    container.querySelector('#mm-simdik-filter')?.addEventListener('change', (e) => {
      session.simdikFilter = e.target.value || 'LEVEL:SMK';
    });

    container.querySelector('#mm-btn-fetch-simdik')?.addEventListener('click', async () => {
      if (!getStoredAuthToken()) {
        showToast('Silakan login ke ruang kerja untuk menarik data live dari SIMDIK.', 'warning');
        return;
      }
      const filterVal = container.querySelector('#mm-simdik-filter')?.value || session.simdikFilter || 'LEVEL:SMK';
      session.simdikFilter = filterVal;
      session.simdikBusy = true;
      renderFull();

      try {
        const query = { activeOnly: 'true', allPages: 'true' };
        let selectedRombel = null;
        if (filterVal.startsWith('ROMBEL:')) {
          const rId = filterVal.slice('ROMBEL:'.length);
          query.rombelId = rId;
          query.allPages = 'false';
          query.limit = 200;
          selectedRombel = (session.simdikRombels || []).find(r => r.id === rId) || null;
        } else if (filterVal === 'LEVEL:SMP') {
          query.schoolLevel = 'SMP';
        } else if (filterVal === 'LEVEL:SMK') {
          query.schoolLevel = 'SMK';
        }

        const res = await fetchSimdikStudentsCloud(query);
        if (!res.ok || !Array.isArray(res.students)) {
          showToast(res.error || 'Gagal menarik data siswa dari SIMDIK.', 'error');
          return;
        }
        if (res.students.length === 0) {
          showToast('Tidak ada data siswa aktif pada filter yang dipilih.', 'warning');
          return;
        }

        const headers = [
          'NO', 'NIS', 'NISN', 'NAMA_SISWA', 'KELAS_JURUSAN', 'KELAS', 'JURUSAN',
          'JENJANG', 'JENIS_KELAMIN', 'TTL', 'ALAMAT', 'NAMA_ORTU', 'NO_HP_ORTU',
          'WALI_KELAS', 'TAHUN_AJARAN'
        ];

        const sheetsToLoad = [];
        if (filterVal === 'LEVEL:ALL') {
          const allRecs = res.students.map((s, i) => mapStudentToRowObj(s, i));
          const smkRecs = res.students.filter(s => s.schoolLevel === 'SMK').map((s, i) => mapStudentToRowObj(s, i));
          const smpRecs = res.students.filter(s => s.schoolLevel === 'SMP').map((s, i) => mapStudentToRowObj(s, i));
          sheetsToLoad.push({ name: 'SEMUA_SISWA_AKTIF', headers, records: allRecs });
          if (smkRecs.length > 0) sheetsToLoad.push({ name: 'SISWA_SMK', headers, records: smkRecs });
          if (smpRecs.length > 0) sheetsToLoad.push({ name: 'SISWA_SMP', headers, records: smpRecs });
          session.template.unitMode = 'auto';
        } else {
          const sheetName = selectedRombel
            ? `ROMBEL_${selectedRombel.className.replace(/[^A-Za-z0-9]+/g, '_')}`
            : (filterVal === 'LEVEL:SMP' ? 'SISWA_SMP_AKTIF' : 'SISWA_SMK_AKTIF');
          sheetsToLoad.push({
            name: sheetName,
            headers,
            records: res.students.map((s, i) => mapStudentToRowObj(s, i))
          });
          session.template.unitMode = (filterVal === 'LEVEL:SMP' || selectedRombel?.schoolLevel === 'SMP') ? 'smp' : 'smk';
        }

        const labelSource = selectedRombel
          ? `SIMDIK_${selectedRombel.className}.xlsx`
          : `SIMDIK_${filterVal.replace(':', '_')}.xlsx`;

        applyNewSpreadsheet({
          sourceType: 'simdik',
          fileName: labelSource,
          activeSheetName: sheetsToLoad[0].name,
          sheets: sheetsToLoad
        }, { autoAnalyze: false });
        session.aiAnalysisNote = `✓ ${res.students.length} siswa aktif berhasil ditarik live dari database SIMDIK Core. Klik tag seperti {{NAMA_SISWA}}, {{NIS}}, {{KELAS}}, atau {{NAMA_ORTU}} untuk menyisipkan ke surat.`;
        showToast(`✓ ${res.students.length} siswa aktif berhasil ditarik dari SIMDIK!`, 'success');
      } catch (err) {
        showToast(err.message || 'Gagal menghubungi server SIMDIK.', 'error');
      } finally {
        session.simdikBusy = false;
        renderFull();
      }
    });

    container.querySelector('#mm-btn-enrich-simdik')?.addEventListener('click', async () => {
      if (!getStoredAuthToken()) {
        showToast('Silakan login ke ruang kerja terlebih dahulu.', 'warning');
        return;
      }
      const activeSheet = getActiveSheet(session);
      if (!activeSheet.records.length) {
        showToast('Tabel masih kosong. Upload Excel terlebih dahulu atau klik Tarik Siswa.', 'warning');
        return;
      }
      session.simdikBusy = true;
      renderFull();
      try {
        const res = await fetchSimdikStudentsCloud({ activeOnly: 'false', allPages: 'true' });
        if (!res.ok || !Array.isArray(res.students)) {
          showToast(res.error || 'Gagal memuat referensi siswa SIMDIK.', 'error');
          return;
        }
        const byNis = new Map();
        const byName = new Map();
        const normName = (v) => String(v || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
        for (const s of res.students) {
          if (s.nis) byNis.set(String(s.nis).trim(), s);
          const nKey = normName(s.name);
          if (nKey && (!byName.has(nKey) || s.isActive)) byName.set(nKey, s);
        }

        const extraCols = ['NIS', 'NISN', 'JENJANG', 'WALI_KELAS', 'NAMA_ORTU', 'NO_HP_ORTU', 'ALAMAT'];
        const existingUpper = new Set(activeSheet.headers.map(h => h.toUpperCase()));
        for (const col of extraCols) {
          if (!existingUpper.has(col)) activeSheet.headers.push(col);
        }

        let matchedCount = 0;
        activeSheet.records = activeSheet.records.map((rec) => {
          const nisCandidate = String(rec.NIS || rec.nis || rec.USERNAME || '').trim();
          const nameKey = Object.keys(rec).find(k => /nama/i.test(k) && !/ortu|ayah|ibu|wali/i.test(k));
          const nameCandidate = nameKey ? normName(rec[nameKey]) : '';
          const match = (nisCandidate && byNis.get(nisCandidate)) || (nameCandidate && byName.get(nameCandidate)) || null;
          if (!match) return rec;
          matchedCount += 1;
          return {
            ...rec,
            NIS: rec.NIS || match.nis || '',
            NISN: rec.NISN || match.nisn || '',
            JENJANG: rec.JENJANG || match.schoolLevel || '',
            WALI_KELAS: rec.WALI_KELAS || match.homeroomTeacher || '',
            NAMA_ORTU: rec.NAMA_ORTU || match.parentName || '',
            NO_HP_ORTU: rec.NO_HP_ORTU || match.parentPhone || '',
            ALAMAT: rec.ALAMAT || match.address || ''
          };
        });

        session.authorizedBatchKey = '';
        session.aiAnalysisNote = `✓ ${matchedCount} dari ${activeSheet.records.length} baris berhasil dilengkapi biodata live SIMDIK (NIS, Jenjang, Wali Kelas, Ortu, Alamat).`;
        showToast(`✓ ${matchedCount} siswa berhasil dicocokkan & dilengkapi dari SIMDIK!`, 'success');
      } catch (err) {
        showToast(err.message || 'Gagal melengkapi data dari SIMDIK.', 'error');
      } finally {
        session.simdikBusy = false;
        renderFull();
      }
    });

    const handleSpreadsheetFile = async (file) => {
      if (!file) return;
      try {
        const parsed = await parseSpreadsheetInput(file, file.name);
        applyNewSpreadsheet(parsed, { autoAnalyze: true });
        const loadedSheet = getActiveSheet(session);
        showToast(`✓ File "${file.name}" terbaca (${loadedSheet.records.length} baris, ${loadedSheet.headers.length} kolom).`, 'success');
        renderFull();
      } catch (err) {
        showToast(err.message || 'Gagal membaca file Excel.', 'error');
      }
    };

    container.querySelector('#mm-file-input')?.addEventListener('change', (e) => {
      const f = e.target.files?.[0];
      if (f) handleSpreadsheetFile(f);
    });

    const dropzone = container.querySelector('#mm-dropzone');
    if (dropzone) {
      dropzone.addEventListener('dragover', (e) => { e.preventDefault(); dropzone.classList.add('is-dragover'); });
      dropzone.addEventListener('dragleave', () => dropzone.classList.remove('is-dragover'));
      dropzone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropzone.classList.remove('is-dragover');
        const f = e.dataTransfer?.files?.[0];
        if (f) handleSpreadsheetFile(f);
      });
    }

    container.querySelector('#mm-btn-toggle-paste')?.addEventListener('click', () => {
      session.pasteVisible = !session.pasteVisible;
      renderFull();
    });
    container.querySelector('#mm-btn-cancel-paste')?.addEventListener('click', () => {
      session.pasteVisible = false;
      renderFull();
    });
    container.querySelector('#mm-btn-apply-paste')?.addEventListener('click', async () => {
      const text = container.querySelector('#mm-paste-textarea')?.value || '';
      if (!text.trim()) {
        showToast('Tempel dulu baris data dari Excel.', 'warning');
        return;
      }
      try {
        const parsed = await parseSpreadsheetInput(text, 'Tempelan_Excel.tsv');
        applyNewSpreadsheet(parsed, { autoAnalyze: true });
        session.pasteVisible = false;
        showToast(`✓ ${getActiveSheet(session).records.length} baris dimuat.`, 'success');
        renderFull();
      } catch (err) {
        showToast(err.message, 'error');
      }
    });

    // AI Analyzer
    container.querySelector('#mm-ai-goal')?.addEventListener('input', (e) => { session.aiPrompt = e.target.value; });
    container.querySelector('#mm-btn-ai-analyze')?.addEventListener('click', async () => {
      if (sheet.headers.length === 0 || sheet.records.length === 0) {
        showToast('Upload atau muat data Excel terlebih dahulu.', 'warning');
        return;
      }
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      session.aiBusy = true;
      renderFull();
      try {
        if (session.template.masterMode === 'canvas_html' && session.template.masterPages?.length > 0) {
          const activeHtml = session.template.masterPages.map(p => p.html).join('\n<!-- PAGE BREAK -->\n');
          const res = await mapPlaceholdersToCanvasTemplateWithAi({
            masterHtml: activeHtml,
            headers: sheet.headers,
            sampleRows: sheet.records.slice(0, 4),
            userGoal: session.aiPrompt,
            currentTemplate: session.template
          });
          session.template.masterPages = res.html.split(/\s*<!--\s*PAGE BREAK\s*-->\s*/i).map((h, i) => ({
            id: session.template.masterPages?.[i]?.id || `mm-ai-p-${i + 1}`,
            html: h.trim() || '<p><br></p>'
          }));
          if (res.recipientField) session.template.recipientField = res.recipientField;
          if (res.groupByField !== undefined) session.template.groupByField = res.groupByField;
          if (res.tableConfig) session.template.tableConfig = res.tableConfig;
          syncMasterCanvasSignature(session, { preserveLayout: true });
          session.aiAnalysisNote = res.analysisNote;
          showToast('✓ AI memetakan kolom & tabel Excel ke template kanvas Anda tanpa mengubah tata letaknya!', 'success');
        } else {
          const st = store.getState();
          const result = await analyzeSpreadsheetForMailMergeWithAi({
            headers: sheet.headers,
            sampleRows: sheet.records.slice(0, 6),
            sheetName: sheet.name,
            totalRows: sheet.records.length,
            userGoal: session.aiPrompt,
            schoolProfile: st.schoolProfile || {},
            currentTemplate: session.template
          });
          result.template.pageSetup = normalizeTemplatePageSetup(session.template.pageSetup, store.getLetterOptions?.() || {});
          result.template.paperSize = result.template.pageSetup.paperSize;
          session.template = result.template;
          session.aiAnalysisNote = result.analysisNote || 'Analisa AI selesai.';
          showToast('✓ AI berhasil merancang surat & format tabel sesuai Excel!', 'success');
        }
        session.aiBusy = false;
        session.previewIndex = 0;
        renderFull();
      } catch (err) {
        session.aiBusy = false;
        showToast(`Analisa AI gagal: ${err.message}`, 'error');
        renderFull();
      }
    });

    // Sheet switch & filter rows
    container.querySelector('#mm-select-sheet')?.addEventListener('change', (e) => {
      session.activeSheetName = e.target.value;
      const nextSheet = getActiveSheet(session);
      const analyzed = heuristicAnalyzeColumns(nextSheet.headers, nextSheet.records);
      if (session.template.masterMode === 'canvas_html') {
        session.template.recipientField = analyzed.recipientField;
        session.template.groupByField = analyzed.groupByField;
        session.template.tableConfig = analyzed.tableConfig;
      } else {
        analyzed.pageSetup = session.template.pageSetup;
        analyzed.paperSize = session.template.paperSize;
        session.template = analyzed;
      }
      session.previewIndex = 0;
      renderFull();
    });

    container.querySelector('#mm-search-rows')?.addEventListener('input', (e) => {
      session.rowSearchQuery = e.target.value;
      renderFull();
    });
    container.querySelector('#mm-btn-check-all')?.addEventListener('click', () => {
      getFilteredRecords(sheet).forEach(r => { r._included = true; });
      renderFull();
    });
    container.querySelector('#mm-btn-uncheck-all')?.addEventListener('click', () => {
      getFilteredRecords(sheet).forEach(r => { r._included = false; });
      renderFull();
    });
    container.querySelectorAll('.mm-row-chk').forEach(chk => {
      chk.addEventListener('change', () => {
        const target = sheet.records.find(r => r._rowId === chk.dataset.rowid);
        if (target) target._included = chk.checked;
        chk.closest('tr')?.classList.toggle('is-unchecked', !chk.checked);
        renderRightWorkspace();
      });
    });

    // Panel 2 handlers
    container.querySelector('#mm-btn-switch-right-canvas')?.addEventListener('click', () => {
      session.rightViewMode = 'canvas';
      renderFull();
    });
    container.querySelector('#mm-btn-open-canvas-editor')?.addEventListener('click', () => {
      session.rightViewMode = 'canvas';
      renderFull();
    });
    container.querySelector('#mm-btn-reset-to-preset')?.addEventListener('click', () => {
      const next = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan);
      next.pageSetup = session.template.pageSetup;
      next.paperSize = session.template.paperSize;
      session.template = next;
      session.rightViewMode = 'preview';
      renderFull();
    });

    container.querySelectorAll('[data-mm-preset]').forEach(btn => {
      btn.addEventListener('click', () => {
        const preset = MAIL_MERGE_PRESETS[btn.dataset.mmPreset];
        if (!preset) return;
        const next = cloneMailMergeTemplate(preset);
        next.pageSetup = session.template.pageSetup || normalizeTemplatePageSetup({}, { paperSize: 'f4' });
        next.paperSize = next.pageSetup.paperSize;
        session.template = next;
        showToast(`✓ Preset "${preset.name}" diterapkan.`, 'success');
        renderFull();
      });
    });

    container.querySelectorAll('.mm-track-focus').forEach(el => {
      el.addEventListener('focus', () => { if (el.id) session.lastFocusedInputId = el.id; });
    });

    container.querySelectorAll('[data-mm-token]').forEach(chip => {
      chip.addEventListener('click', () => {
        const tok = chip.dataset.mmToken || '';
        const targetEl = container.querySelector(`#${session.lastFocusedInputId}`) || container.querySelector('#mm-input-opening');
        if (targetEl && typeof targetEl.value === 'string') {
          const start = targetEl.selectionStart ?? targetEl.value.length;
          const end = targetEl.selectionEnd ?? targetEl.value.length;
          targetEl.value = targetEl.value.slice(0, start) + tok + targetEl.value.slice(end);
          targetEl.focus();
          targetEl.setSelectionRange(start + tok.length, start + tok.length);
          targetEl.dispatchEvent(new Event('input', { bubbles: true }));
        }
      });
    });

    const ensureSetup = () => {
      session.template.pageSetup = normalizeTemplatePageSetup(session.template.pageSetup, store.getLetterOptions?.() || {});
      return session.template.pageSetup;
    };

    const bindVal = (sel, evtName, cb, fullRedraw = false) => {
      container.querySelector(sel)?.addEventListener(evtName, (e) => {
        cb(e.target);
        if (fullRedraw) renderFull();
        else renderRightWorkspace();
      });
    };

    const applyUnitSwitch = (nextUnit) => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      session.authorizedBatchKey = '';
      session.qrCache?.clear?.();
      const stNow = store.getState();
      const adapted = adaptMailMergeSessionToUnit(session, nextUnit, {
        schoolProfile: stNow.schoolProfile || {},
        kopGallery: stNow.kopGallery || [],
        renderSignatureTableHtmlFn: renderSignatureTableHtml
      });
      session.template = adapted.template;
      const unitSelect = container.querySelector('#mm-input-unit');
      if (unitSelect) unitSelect.value = session.template.unitMode || 'auto';
      const msg = nextUnit === 'smp'
        ? '✓ Dialihkan ke SMP IT Al-Hawari (Kop SMP, Yangyang Budiman, S.Pd. & Yoga Yudistira).'
        : (nextUnit === 'smk'
          ? '✓ Dialihkan ke SMK IT Al-Hawari (Kop SMK, Dian Nurhamdani, S.Pd. & Tanti Nurkomalasari).'
          : '✓ Mode unit otomatis (mendeteksi SMP/SMK dari tiap baris Excel).');
      showToast(msg, 'success');
      renderFull();
    };

    container.querySelectorAll('[data-mm-switch-unit]').forEach((btn) => {
      btn.addEventListener('click', () => {
        applyUnitSwitch(btn.dataset.mmSwitchUnit || 'auto');
      });
    });

    bindVal('#mm-input-code', 'change', el => { session.template.kodeJenisSurat = el.value; });
    container.querySelector('#mm-input-unit')?.addEventListener('change', (e) => {
      applyUnitSwitch(e.target.value || 'auto');
    });
    bindVal('#mm-input-signer', 'change', el => { session.template.signerRole = el.value; });
    bindVal('#mm-input-seq', 'input', el => {
      session.startSequence = Math.max(1, parseInt(el.value || '1', 10) || 1);
      session.authorizedBatchKey = '';
      syncMasterCanvasSignature(session, { preserveLayout: true });
    });
    bindVal('#mm-input-date', 'input', el => {
      session.letterDateText = el.value;
      session.authorizedBatchKey = '';
      syncMasterCanvasSignature(session, { preserveLayout: true });
    });
    bindVal('#mm-input-paper', 'change', el => {
      const s = ensureSetup();
      s.paperSize = el.value;
      session.template.paperSize = el.value;
    });
    bindVal('#mm-m-top', 'input', el => { ensureSetup().margins.top = normalizeMarginToCm(el.value, 2.0); });
    bindVal('#mm-m-bottom', 'input', el => { ensureSetup().margins.bottom = normalizeMarginToCm(el.value, 2.0); });
    bindVal('#mm-m-left', 'input', el => { ensureSetup().margins.left = normalizeMarginToCm(el.value, 2.5); });
    bindVal('#mm-m-right', 'input', el => { ensureSetup().margins.right = normalizeMarginToCm(el.value, 2.0); });

    container.querySelectorAll('.mm-margin-preset').forEach(btn => {
      btn.addEventListener('click', () => {
        const [t, b, l, r] = (btn.dataset.m || '2,2,2.5,2').split(',').map(Number);
        const s = ensureSetup();
        s.margins = { top: t, bottom: b, left: l, right: r };
        renderFull();
      });
    });

    bindVal('#mm-chk-hide-zero-rows', 'change', el => { session.template.hideZeroTableRows = el.checked; });
    bindVal('#mm-chk-sync-nomor', 'change', el => { session.template.autoSyncNomor = el.checked; });

    const ensureSigCfg = () => {
      session.template.signatureConfig = normalizeSignatureConfig(session.template.signatureConfig);
      return session.template.signatureConfig;
    };
    const invalidateSahkanAndSync = ({ preserveLayout = true } = {}) => {
      session.authorizedBatchKey = '';
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      syncMasterCanvasSignature(session, { preserveLayout });
    };

    container.querySelector('#mm-btn-goto-profile-sig')?.addEventListener('click', () => {
      document.querySelector('.nav-tab[data-tab="school"]')?.click();
    });
    bindVal('#mm-chk-left-admin-sig', 'change', el => {
      ensureSigCfg().showLeftAdminSig = el.checked;
      syncMasterCanvasSignature(session, { preserveLayout: true });
    }, true);
    bindVal('#mm-chk-left-admin-img', 'change', el => {
      ensureSigCfg().useAdminSigImage = el.checked;
      syncMasterCanvasSignature(session, { preserveLayout: true });
    });
    bindVal('#mm-sig-left-lead', 'input', el => { ensureSigCfg().leftLead = el.value; syncMasterCanvasSignature(session, { preserveLayout: true }); });
    bindVal('#mm-sig-left-title', 'input', el => { ensureSigCfg().leftTitle = el.value; syncMasterCanvasSignature(session, { preserveLayout: true }); });
    bindVal('#mm-sig-left-name', 'input', el => {
      const c = ensureSigCfg();
      c.leftName = el.value;
      c.leftNameCustom = true;
      syncMasterCanvasSignature(session, { preserveLayout: true });
    });
    bindVal('#mm-chk-right-kepsek-sig', 'change', el => {
      ensureSigCfg().showRightKepsekSig = el.checked;
      session.authorizedBatchKey = '';
      syncMasterCanvasSignature(session, { preserveLayout: true });
    }, true);
    bindVal('#mm-sig-right-qr-mode', 'change', el => {
      ensureSigCfg().rightQrMode = el.value;
      session.authorizedBatchKey = '';
      syncMasterCanvasSignature(session, { preserveLayout: true });
    }, true);

    container.querySelector('#mm-quick-right-mode')?.addEventListener('change', (e) => {
      invalidateSahkanAndSync({ preserveLayout: true });
      const cfg = ensureSigCfg();
      cfg.rightQrMode = e.target.value;
      if (cfg.rightQrMode !== 'manual') cfg.showRightKepsekSig = true;
      syncMasterCanvasSignature(session, { preserveLayout: true });
      renderFull();
    });

    container.querySelector('#mm-btn-sahkan')?.addEventListener('click', async () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      const activeUnits = buildRecipientUnits(sheet.records, session.template);
      if (activeUnits.length === 0) {
        showToast('Centang minimal 1 penerima terlebih dahulu untuk disahkan.', 'warning');
        return;
      }
      const cfg = ensureSigCfg();
      cfg.showRightKepsekSig = true;
      const opts = buildMergeOptions(session, { isAuthorized: false });

      const authRes = await authorizeBatchWithProgress(session, activeUnits, opts);
      if (!authRes.ok) {
        renderFull();
        return;
      }

      session.rightViewMode = 'preview';
      syncMasterCanvasSignature(session, { preserveLayout: true });
      showToast(
        cfg.rightQrMode === 'qr'
          ? `✓ ${activeUnits.length} surat resmi SAH dengan Barcode QR unik & siap dicetak!`
          : (cfg.rightQrMode === 'digital'
            ? `✓ Disahkan dengan TTD Digital Kepala Sekolah untuk ${activeUnits.length} surat!`
            : 'Mode TTD pulpen manual diterapkan.'),
        cfg.rightQrMode === 'manual' ? 'info' : 'success'
      );
      renderFull();
    });

    container.querySelector('#mm-quick-left-admin-toggle')?.addEventListener('change', (e) => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      ensureSigCfg().showLeftAdminSig = Boolean(e.target.checked);
      syncMasterCanvasSignature(session, { preserveLayout: true });
      renderFull();
    });

    container.querySelector('#mm-btn-toggle-sig-tune')?.addEventListener('click', () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      session.showSigTuneBar = !session.showSigTuneBar;
      renderFull();
    });

    const wireTuneRange = (selector, mirrorSelector, labelSels, propName, unitSuffix) => {
      const el = container.querySelector(selector);
      if (!el) return;
      el.addEventListener('input', (e) => {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        const nextCfg = ensureSigCfg();
        const val = Number(e.target.value);
        nextCfg[propName] = val;
        if (mirrorSelector) {
          const mirrorEl = container.querySelector(mirrorSelector);
          if (mirrorEl) mirrorEl.value = String(val);
        }
        (Array.isArray(labelSels) ? labelSels : [labelSels]).filter(Boolean).forEach((ls) => {
          const lbl = container.querySelector(ls);
          if (lbl) lbl.textContent = `${val}${unitSuffix}`;
        });
        syncMasterCanvasSignature(session, { preserveLayout: true });
        renderRightWorkspace();
      });
    };
    wireTuneRange('#mm-range-sig-gap', '#mm-tab-range-gap', ['#mm-val-gap', '#mm-tab-val-gap'], 'sigGapPct', '%');
    wireTuneRange('#mm-tab-range-gap', '#mm-range-sig-gap', ['#mm-val-gap', '#mm-tab-val-gap'], 'sigGapPct', '%');
    wireTuneRange('#mm-range-qr-size', '#mm-tab-range-qr', ['#mm-val-qr', '#mm-tab-val-qr'], 'qrSizeCm', ' cm');
    wireTuneRange('#mm-tab-range-qr', '#mm-range-qr-size', ['#mm-val-qr', '#mm-tab-val-qr'], 'qrSizeCm', ' cm');
    wireTuneRange('#mm-range-admin-img', '#mm-tab-range-admin-img', ['#mm-val-admin-img', '#mm-tab-val-admin-img'], 'adminSigWidthCm', ' cm');
    wireTuneRange('#mm-tab-range-admin-img', '#mm-range-admin-img', ['#mm-val-admin-img', '#mm-tab-val-admin-img'], 'adminSigWidthCm', ' cm');
    wireTuneRange('#mm-range-kepsek-img', '#mm-tab-range-kepsek-img', ['#mm-val-kepsek-img', '#mm-tab-val-kepsek-img'], 'kepsekSigWidthCm', ' cm');
    wireTuneRange('#mm-tab-range-kepsek-img', '#mm-range-kepsek-img', ['#mm-val-kepsek-img', '#mm-tab-val-kepsek-img'], 'kepsekSigWidthCm', ' cm');

    container.querySelector('#mm-btn-reset-sig-layout')?.addEventListener('click', () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      const cfg = ensureSigCfg();
      cfg.sigGapPct = 18;
      cfg.leftColPct = 38;
      cfg.qrSizeCm = 2.4;
      cfg.sigImgWidthCm = 3.1;
      cfg.adminSigWidthCm = 3.1;
      cfg.kepsekSigWidthCm = 3.1;
      cfg.adminWrapMode = 'in_line';
      cfg.adminOffsetXCm = 0;
      cfg.adminOffsetYCm = 0;
      cfg.kepsekWrapMode = 'in_line';
      cfg.kepsekOffsetXCm = 0;
      cfg.kepsekOffsetYCm = 0;
      cfg.qrWrapMode = 'in_line';
      cfg.qrOffsetXCm = 0;
      cfg.qrOffsetYCm = 0;
      cfg.leftNameCustom = false;
      syncMasterCanvasSignature(session, { preserveLayout: false });
      showToast('✓ Posisi & ukuran TTD dikembalikan ke tata letak standar kanan yang rapi.', 'success');
      renderFull();
    });

    container.querySelector('#mm-quick-goto-sig-tab')?.addEventListener('click', () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      session.activePanel = 'letter';
      renderFull();
      setTimeout(() => {
        container.querySelector('#mm-sig-card')?.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }, 40);
    });

    bindVal('#mm-input-title', 'input', el => { session.template.letterTitle = el.value; });
    bindVal('#mm-input-hal', 'input', el => { session.template.halTemplate = el.value; });
    bindVal('#mm-input-tujuan', 'input', el => { session.template.tujuanTemplate = el.value; });
    bindVal('#mm-input-opening', 'input', el => { session.template.openingText = el.value; });
    bindVal('#mm-input-closing', 'input', el => { session.template.closingText = el.value; });

    // Panel 3: Dynamic Table Builder events
    container.querySelectorAll('[data-tbl-mode]').forEach(btn => {
      btn.addEventListener('click', () => {
        const nextMode = btn.dataset.tblMode;
        const cfg = session.template.tableConfig || {};
        cfg.mode = nextMode;
        if (nextMode === 'columns_grid' && (!cfg.columns || cfg.columns.length === 0)) {
          cfg.columns = (sheet.headers || []).slice(0, 4).map(h => ({
            header: h.replace(/_/g, ' '),
            field: h,
            valueTemplate: `{{${h}}}`,
            format: /spp|uang|biaya|total|tagihan|nominal/i.test(h) ? 'currency' : 'text',
            align: /spp|uang|biaya|total|tagihan|nominal/i.test(h) ? 'right' : 'left'
          }));
        }
        if (nextMode === 'identity_kv' && (!cfg.identityRows || cfg.identityRows.length === 0)) {
          cfg.identityRows = (sheet.headers || []).slice(0, 6).map(h => ({
            label: h.replace(/_/g, ' '),
            valueTemplate: `{{${h}}}`,
            format: /spp|uang|biaya|total|tagihan|nominal/i.test(h) ? 'currency' : 'text'
          }));
        }
        if (nextMode === 'breakdown_rows' && (!cfg.breakdownItems || cfg.breakdownItems.length === 0)) {
          cfg.breakdownItems = (sheet.headers || []).slice(0, 3).map(h => ({
            label: h.replace(/_/g, ' '),
            field: h,
            format: /spp|uang|biaya|total|tagihan|nominal/i.test(h) ? 'currency' : 'text',
            note: ''
          }));
        }
        session.template.tableConfig = cfg;
        renderFull();
      });
    });

    bindVal('#mm-tbl-recipient', 'change', el => { session.template.recipientField = el.value; });
    bindVal('#mm-tbl-groupby', 'change', el => {
      session.template.groupByField = el.value;
      session.template.tableConfig.sourceMode = el.value ? 'grouped_rows' : 'columns';
      session.previewIndex = 0;
    }, true);
    bindVal('#mm-tbl-border', 'change', el => { session.template.tableConfig.borderStyle = el.value; });
    bindVal('#mm-chk-total-row', 'change', el => { session.template.tableConfig.showTotalRow = el.checked; }, true);
    bindVal('#mm-tbl-total-label', 'input', el => { session.template.tableConfig.totalLabel = el.value; });
    bindVal('#mm-tbl-total-field', 'change', el => { session.template.tableConfig.totalField = el.value; });
    bindVal('#mm-tbl-col-no', 'input', el => { session.template.tableConfig.colNoHeader = el.value; });
    bindVal('#mm-tbl-col-label', 'input', el => { session.template.tableConfig.colLabelHeader = el.value; });
    bindVal('#mm-tbl-col-val', 'input', el => { session.template.tableConfig.colValueHeader = el.value; });
    bindVal('#mm-tbl-col-note', 'input', el => { session.template.tableConfig.colNoteHeader = el.value; });
    bindVal('#mm-chk-no-col', 'change', el => { session.template.tableConfig.showNoCol = el.checked; });
    bindVal('#mm-chk-note-col', 'change', el => { session.template.tableConfig.showNoteCol = el.checked; });
    bindVal('#mm-chk-skip-zero', 'change', el => { session.template.tableConfig.skipZeroOrEmpty = el.checked; });

    container.querySelector('#mm-btn-add-breakdown')?.addEventListener('click', () => {
      session.template.tableConfig.breakdownItems = session.template.tableConfig.breakdownItems || [];
      session.template.tableConfig.breakdownItems.push({ label: 'Item Biaya Baru', field: sheet.headers[0] || '', format: 'currency', note: '' });
      renderFull();
    });
    container.querySelectorAll('[data-bk-idx]').forEach(rowEl => {
      const idx = Number(rowEl.dataset.bkIdx);
      const list = session.template.tableConfig.breakdownItems;
      rowEl.querySelector('.mm-bk-label')?.addEventListener('input', e => { list[idx].label = e.target.value; renderRightWorkspace(); });
      rowEl.querySelector('.mm-bk-field')?.addEventListener('change', e => { list[idx].field = e.target.value; renderRightWorkspace(); });
      rowEl.querySelector('.mm-bk-format')?.addEventListener('change', e => { list[idx].format = e.target.value; renderRightWorkspace(); });
      rowEl.querySelector('.mm-bk-note')?.addEventListener('input', e => { list[idx].note = e.target.value; renderRightWorkspace(); });
      rowEl.querySelector('.mm-bk-up')?.addEventListener('click', () => { if (idx > 0) { [list[idx - 1], list[idx]] = [list[idx], list[idx - 1]]; renderFull(); } });
      rowEl.querySelector('.mm-bk-down')?.addEventListener('click', () => { if (idx < list.length - 1) { [list[idx], list[idx + 1]] = [list[idx + 1], list[idx]]; renderFull(); } });
      rowEl.querySelector('.mm-bk-del')?.addEventListener('click', () => { list.splice(idx, 1); renderFull(); });
    });

    container.querySelector('#mm-btn-add-col')?.addEventListener('click', () => {
      session.template.tableConfig.columns = session.template.tableConfig.columns || [];
      const col = sheet.headers[0] || 'Kolom';
      session.template.tableConfig.columns.push({ header: col.replace(/_/g, ' '), field: col, valueTemplate: `{{${col}}}`, format: 'text', align: 'left' });
      renderFull();
    });
    container.querySelectorAll('[data-col-idx]').forEach(rowEl => {
      const idx = Number(rowEl.dataset.colIdx);
      const list = session.template.tableConfig.columns;
      rowEl.querySelector('.mm-cg-header')?.addEventListener('input', e => { list[idx].header = e.target.value; renderRightWorkspace(); });
      rowEl.querySelector('.mm-cg-tpl')?.addEventListener('input', e => { list[idx].valueTemplate = e.target.value; renderRightWorkspace(); });
      rowEl.querySelector('.mm-cg-format')?.addEventListener('change', e => { list[idx].format = e.target.value; renderRightWorkspace(); });
      rowEl.querySelector('.mm-cg-align')?.addEventListener('change', e => { list[idx].align = e.target.value; renderRightWorkspace(); });
      rowEl.querySelector('.mm-cg-up')?.addEventListener('click', () => { if (idx > 0) { [list[idx - 1], list[idx]] = [list[idx], list[idx - 1]]; renderFull(); } });
      rowEl.querySelector('.mm-cg-down')?.addEventListener('click', () => { if (idx < list.length - 1) { [list[idx], list[idx + 1]] = [list[idx + 1], list[idx]]; renderFull(); } });
      rowEl.querySelector('.mm-cg-del')?.addEventListener('click', () => { list.splice(idx, 1); renderFull(); });
    });

    container.querySelector('#mm-btn-add-kv')?.addEventListener('click', () => {
      session.template.tableConfig.identityRows = session.template.tableConfig.identityRows || [];
      session.template.tableConfig.identityRows.push({ label: 'Keterangan Baru', valueTemplate: '-', format: 'text' });
      renderFull();
    });
    container.querySelectorAll('[data-kv-idx]').forEach(rowEl => {
      const idx = Number(rowEl.dataset.kvIdx);
      const list = session.template.tableConfig.identityRows;
      rowEl.querySelector('.mm-kv-label')?.addEventListener('input', e => { list[idx].label = e.target.value; renderRightWorkspace(); });
      rowEl.querySelector('.mm-kv-val')?.addEventListener('input', e => { list[idx].valueTemplate = e.target.value; renderRightWorkspace(); });
      rowEl.querySelector('.mm-kv-fmt')?.addEventListener('change', e => { list[idx].format = e.target.value; renderRightWorkspace(); });
      rowEl.querySelector('.mm-kv-up')?.addEventListener('click', () => { if (idx > 0) { [list[idx - 1], list[idx]] = [list[idx], list[idx - 1]]; renderFull(); } });
      rowEl.querySelector('.mm-kv-down')?.addEventListener('click', () => { if (idx < list.length - 1) { [list[idx], list[idx + 1]] = [list[idx + 1], list[idx]]; renderFull(); } });
      rowEl.querySelector('.mm-kv-del')?.addEventListener('click', () => { list.splice(idx, 1); renderFull(); });
    });

    // Preview Navigation
    container.querySelector('#mm-btn-prev-preview')?.addEventListener('click', () => {
      if (session.previewIndex > 0) {
        session.previewIndex--;
        renderRightWorkspace();
      }
    });
    container.querySelector('#mm-btn-next-preview')?.addEventListener('click', () => {
      const units = buildRecipientUnits(sheet.records, session.template);
      if (session.previewIndex < units.length - 1) {
        session.previewIndex++;
        renderRightWorkspace();
      }
    });
    container.querySelector('#mm-select-preview-unit')?.addEventListener('change', (e) => {
      session.previewIndex = Math.max(0, Number(e.target.value) || 0);
      renderRightWorkspace();
    });

    // Batch Exports (TIDAK memicu pengesahan otomatis — Barcode QR hanya muncul bila Pengesahan sudah berhasil!)
    container.querySelector('#mm-btn-export-combined-docx')?.addEventListener('click', async () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      const units = buildRecipientUnits(sheet.records, session.template);
      if (units.length === 0) {
        showToast('Centang minimal 1 penerima terlebih dahulu.', 'warning');
        return;
      }
      try {
        const isAuthorized = isCurrentBatchAuthorized(session, units);
        const opts = buildMergeOptions(session, { isAuthorized });
        const verificationEntries = getAuthorizedEntriesForUnits(session, units);
        showToast(
          isAuthorized
            ? `Menyusun 1 file Word (.docx) berisi ${units.length} surat dengan pengesahan SAH...`
            : `Menyusun 1 file Word (.docx) berisi ${units.length} surat (tanpa barcode — belum disahkan)...`,
          'info'
        );
        const combinedDoc = buildCombinedMailMergeDocModel(session.template, units, {
          ...opts,
          ...(isAuthorized && verificationEntries.length > 0 ? { verificationEntries } : {})
        });
        const exportCombinedDoc = await prepareDocModelForDocxExport(combinedDoc);
        const blob = await renderDocx(exportCombinedDoc, 'blob');
        const safeTitle = sanitizeFilenamePart(session.template.letterTitle || 'Mail_Merge', 'Mail_Merge');
        downloadFile(blob, `${safeTitle}_${units.length}_Surat.docx`);
        showToast(`✓ Berhasil mengunduh ${units.length} surat dalam 1 file Word!`, 'success');
      } catch (err) {
        showToast(`Gagal mengekspor .docx gabungan: ${err.message}`, 'error');
      }
    });

    container.querySelector('#mm-btn-export-zip')?.addEventListener('click', async () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      const units = buildRecipientUnits(sheet.records, session.template);
      if (units.length === 0) {
        showToast('Centang minimal 1 penerima terlebih dahulu.', 'warning');
        return;
      }
      try {
        const isAuthorized = isCurrentBatchAuthorized(session, units);
        const opts = buildMergeOptions(session, { isAuthorized });
        const verificationEntries = getAuthorizedEntriesForUnits(session, units);
        showToast(`Membuat ${units.length} file .docx terpisah dalam arsip .zip...`, 'info');
        const zipFiles = {};
        const usedNames = new Map();
        const safeTitle = sanitizeFilenamePart(session.template.letterTitle || 'Surat', 'Surat');

        for (let idx = 0; idx < units.length; idx++) {
          const docModel = buildRecipientDocModel(session.template, units[idx], idx, {
            ...opts,
            verificationEntry: isAuthorized ? (verificationEntries[idx] || null) : null
          });
          const exportDoc = await prepareDocModelForDocxExport(docModel);
          const recipient = docModel.letterData?.formData?.recipientName || `Penerima_${idx + 1}`;
          const safeRec = sanitizeFilenamePart(recipient, `Penerima_${idx + 1}`);
          const unitTag = (docModel.targetUnitId || 'smk').toUpperCase();
          const seqStr = String(idx + 1).padStart(3, '0');
          let baseName = `${seqStr}_${unitTag}_${safeTitle}_${safeRec}`;
          const dupCount = usedNames.get(baseName) || 0;
          usedNames.set(baseName, dupCount + 1);
          if (dupCount > 0) baseName = `${baseName}_${dupCount + 1}`;
          zipFiles[`${baseName}.docx`] = await renderDocx(exportDoc, 'uint8array');
        }

        const zipBlob = await createZipPackage(zipFiles, 'blob');
        downloadFile(zipBlob, `${safeTitle}_${units.length}_Dokumen.zip`);
        showToast(`✓ Paket ZIP berisi ${units.length} file Word berhasil diunduh.`, 'success');
      } catch (err) {
        showToast(`Gagal membuat paket ZIP: ${err.message}`, 'error');
      }
    });

    container.querySelector('#mm-btn-export-pdf')?.addEventListener('click', async () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      const units = buildRecipientUnits(sheet.records, session.template);
      if (units.length === 0) {
        showToast('Centang minimal 1 penerima terlebih dahulu.', 'warning');
        return;
      }
      const pageSetup = normalizeTemplatePageSetup(session.template.pageSetup, store.getLetterOptions?.() || {});
      const isAuthorized = isCurrentBatchAuthorized(session, units);
      const opts = buildMergeOptions(session, { isAuthorized });
      const verificationEntries = getAuthorizedEntriesForUnits(session, units);
      const safeTitle = sanitizeFilenamePart(session.template.letterTitle || 'Mail_Merge', 'Mail_Merge');
      const progress = createSahkanProgressController({
        title: 'Menyusun Berkas PDF Massal',
        completeTitle: 'Berkas PDF Siap (100%)',
        failTitle: 'Ekspor PDF Gagal',
        subtitle: `${units.length} surat aktif • Kertas ${(pageSetup.paperSize || 'a4').toUpperCase()}`,
        steps: [
          'Menyiapkan tata letak seluruh halaman',
          'Mengonversi halaman menjadi lembaran PDF',
          'Menggabungkan & mengunduh berkas PDF'
        ]
      });
      try {
        progress.update(5, `Menyusun ${units.length} halaman surat...`, 0);
        const parser = document.createElement('div');
        const sheetHtmlList = [];
        for (let idx = 0; idx < units.length; idx++) {
          const built = buildRecipientPreviewEnvelope(session, units[idx], idx, {
            ...opts,
            isAuthorized,
            verificationEntry: isAuthorized ? (verificationEntries[idx] || null) : null
          });
          parser.innerHTML = renderReadOnlyDocumentHtml(built.envelope, { signatureMode: 'manual', isForPrint: true });
          parser.querySelectorAll('.smart-paper-sheet').forEach((shEl) => {
            sheetHtmlList.push({
              html: shEl.outerHTML,
              paperSize: built.pageSetup?.paperSize || pageSetup.paperSize,
              orientation: built.pageSetup?.orientation || pageSetup.orientation
            });
          });
          if (idx % 20 === 19) {
            progress.update(5 + Math.round(((idx + 1) / units.length) * 20), `Mempersiapkan data ${idx + 1}/${units.length}...`, 0);
            await new Promise(r => setTimeout(r, 0));
          }
        }
        const res = await exportPaperSheetsToPdf({
          sheetHtmlList,
          paperSize: pageSetup.paperSize,
          orientation: pageSetup.orientation,
          fileName: `${safeTitle}_${units.length}_Surat.pdf`,
          scale: units.length > 50 ? 1.35 : 1.5,
          onProgress: ({ done, total }) => {
            const pct = 25 + Math.round((done / Math.max(1, total)) * 70);
            progress.update(pct, `Merender halaman ${done} dari ${total} ke PDF...`, done >= total ? 2 : 1);
          }
        });
        await progress.complete(`✓ PDF ${res.pageCount} halaman selesai diunduh!`);
        showToast(`✓ Berhasil mengunduh ${safeTitle}_${units.length}_Surat.pdf (${res.pageCount} halaman)!`, 'success');
      } catch (err) {
        await progress.fail(`Gagal membuat PDF: ${err.message || 'kesalahan tidak diketahui'}`);
        showToast(`Gagal mengekspor PDF: ${err.message}`, 'error');
      }
    });

    container.querySelector('#mm-btn-print-all')?.addEventListener('click', () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      const units = buildRecipientUnits(sheet.records, session.template);
      if (units.length === 0) {
        showToast('Centang minimal 1 penerima terlebih dahulu.', 'warning');
        return;
      }
      // Tombol Cetak tidak boleh memicu pengesahan: langsung pratinjau cetak
      // tanpa barcode jika Pengesahan belum dilakukan/gagal, atau dengan barcode bila sudah SAH!
      const isAuthorized = isCurrentBatchAuthorized(session, units);
      const opts = buildMergeOptions(session, { isAuthorized });
      const verificationEntries = getAuthorizedEntriesForUnits(session, units);
      const htmlUnits = units.map((u, idx) => {
        const built = buildRecipientPreviewEnvelope(session, u, idx, {
          ...opts,
          isAuthorized,
          verificationEntry: isAuthorized ? (verificationEntries[idx] || null) : null
        });
        return `<div class="mm-print-doc-unit">${renderReadOnlyDocumentHtml(built.envelope, { signatureMode: 'manual', isForPrint: true })}</div>`;
      }).join('');

      document.getElementById('outgoing-print-sandbox')?.remove();
      const sandbox = document.createElement('div');
      sandbox.id = 'outgoing-print-sandbox';
      sandbox.className = 'print-only-sheet';
      sandbox.innerHTML = htmlUnits;
      document.body.appendChild(sandbox);
      document.body.classList.add('printing-outgoing-item');

      const pageSetup = normalizeTemplatePageSetup(session.template.pageSetup, store.getLetterOptions?.() || {});
      runSafeWindowPrint({
        paperSize: pageSetup.paperSize,
        orientation: pageSetup.orientation,
        margins: pageSetup.margins,
        onAfterPrint: () => {
          document.body.classList.remove('printing-outgoing-item');
          sandbox.remove();
        }
      });
    });

    container.querySelector('#mm-btn-save-outgoing')?.addEventListener('click', async () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      const units = buildRecipientUnits(sheet.records, session.template);
      if (units.length === 0) {
        showToast('Centang minimal 1 penerima terlebih dahulu.', 'warning');
        return;
      }
      const isAuthorized = isCurrentBatchAuthorized(session, units);
      const opts = buildMergeOptions(session, { isAuthorized });
      const verificationEntries = getAuthorizedEntriesForUnits(session, units);
      const pageSetup = normalizeTemplatePageSetup(session.template.pageSetup, store.getLetterOptions?.() || {});
      const sigCfg = normalizeSignatureConfig(session.template.signatureConfig);
      const progress = createSahkanProgressController({
        title: 'Menyimpan Gabungan ke Surat Keluar',
        completeTitle: 'Tersimpan & Tersinkron (100%)',
        failTitle: 'Gagal Menyimpan Surat',
        subtitle: `Menggabungkan ${units.length} surat penerima ke dalam 1 arsip Surat Keluar`,
        steps: [
          'Menggabungkan seluruh halaman siswa',
          'Menyinkronkan verifikasi QR & aset bersama',
          'Mencatat ke Buku Surat Keluar'
        ]
      });

      try {
        progress.update(10, `Menyusun ${units.length} surat penerima menjadi 1 arsip gabungan...`, 0);
        const combinedPages = [];
        let firstBuilt = null;
        let lastBuilt = null;
        const unitSet = new Set();
        const resolvedVerEntries = [];

        for (let idx = 0; idx < units.length; idx++) {
          let verEntry = isAuthorized ? (verificationEntries[idx] || null) : null;
          if (isAuthorized && sigCfg.rightQrMode === 'qr' && !verEntry) {
            verEntry = getCachedVerificationForRecipient(session, units[idx], idx, opts)?.entry || null;
          }
          resolvedVerEntries.push(verEntry);

          const built = buildRecipientPreviewEnvelope(session, units[idx], idx, {
            ...opts,
            isAuthorized,
            verificationEntry: verEntry
          });
          if (idx === 0) firstBuilt = built;
          lastBuilt = built;
          if (built.targetUnitId) unitSet.add(built.targetUnitId);
          const recSchool = built.envelope?.documentSnapshot?.letterData?.schoolProfile || opts.schoolProfile || {};
          const recKop = built.envelope?.documentSnapshot?.letterData?.kopImage || recSchool.kopImage || '';
          const recPages = Array.isArray(built.envelope?.smartPagesSnapshot?.pages) ? built.envelope.smartPagesSnapshot.pages : [];
          recPages.forEach((p, pIdx) => {
            combinedPages.push({
              id: `mm-out-${idx + 1}-${pIdx + 1}`,
              html: String(p?.html || '<p><br></p>'),
              showKop: pIdx === 0 && pageSetup.showKop !== false,
              kopImage: pIdx === 0 ? recKop : '',
              targetUnitId: built.targetUnitId || recSchool.unitId || 'smk'
            });
          });
          if (idx % 25 === 24) {
            progress.update(10 + Math.round(((idx + 1) / units.length) * 40), `Menggabungkan surat ${idx + 1}/${units.length}...`, 0);
            await new Promise(r => setTimeout(r, 0));
          }
        }

        progress.update(55, 'Meringkas aset & memeriksa sinkronisasi publik...', 1);
        const compacted = compactCombinedMailMergeMedia(combinedPages);
        const startSeq = Math.max(1, Number(session.startSequence) || 1);
        const endSeq = startSeq + units.length - 1;
        const firstNomor = firstBuilt?.nomorSurat || '-';
        const nomorLabel = units.length > 1
          ? `${firstNomor} s.d. #${String(endSeq).padStart(3, '0')} (${units.length} Surat)`
          : firstNomor;
        const sampleNames = units
          .slice(0, 3)
          .map((u, i) => (session.template.recipientField ? resolveRowValue(u.primaryRow, session.template.recipientField) : u.key) || `Penerima ${i + 1}`)
          .filter(Boolean)
          .join(', ');
        const recipientLabel = units.length === 1
          ? (firstBuilt?.envelope?.recipientName || sampleNames || '-')
          : `Gabungan ${units.length} Penerima (${sampleNames}${units.length > 3 ? ', dst.' : ''})`;

        const firstSchool = firstBuilt?.envelope?.documentSnapshot?.letterData?.schoolProfile || store.getSchoolProfile() || {};
        const primaryUnitId = session.template.unitMode === 'smp'
          ? 'smp'
          : (session.template.unitMode === 'smk' ? 'smk' : (firstBuilt?.targetUnitId || store.getActiveUnitId?.() || 'smk'));
        const baseTitle = (firstBuilt?.envelope?.title || session.template.letterTitle || 'SURAT MAIL MERGE').trim();
        const firstBuiltPerihal = firstBuilt?.envelope?.documentSnapshot?.letterData?.formData?.perihal || firstBuilt?.envelope?.perihal || '';
        const cleanPerihal = cleanMailMergePerihal(session.template.halTemplate, baseTitle, units.length, firstBuiltPerihal);
        const isSahCombined = Boolean(isAuthorized && (sigCfg.rightQrMode === 'qr' || sigCfg.rightQrMode === 'digital'));

        let allChildrenPublicSynced = true;
        if (isAuthorized && sigCfg.rightQrMode === 'qr') {
          const unsyncedEntries = resolvedVerEntries.filter(v => v && !v.registered && v.payload);
          if (unsyncedEntries.length > 0) {
            progress.update(62, `Menyinkronkan ${unsyncedEntries.length} barcode QR siswa ke server publik...`, 1);
            const batchRes = await registerBatchVerificationsInCloud(unsyncedEntries.map(v => v.payload), {
              chunkSize: 35,
              onProgress: ({ processed, total }) => {
                const p = 62 + Math.round((processed / Math.max(1, total)) * 16);
                progress.update(p, `Sinkron QR publik ${processed}/${total} siswa...`, 1);
              }
            });
            if (batchRes.ok && batchRes.registeredCount > 0) {
              unsyncedEntries.slice(0, batchRes.registeredCount).forEach((v) => { v.registered = true; });
            }
            allChildrenPublicSynced = Boolean(batchRes.ok && batchRes.registeredCount === unsyncedEntries.length);
          }
        }

        const mailMergeVerifications = isAuthorized && sigCfg.rightQrMode === 'qr'
          ? buildMailMergeVerificationSummaryList(resolvedVerEntries, primaryUnitId)
          : [];

        const typeCode = (session.template.kodeJenisSurat || 'PBR').toUpperCase();
        const yearNow = new Date().getFullYear();
        let batchVerificationPayload = null;
        let batchSyncOk = false;
        if (isSahCombined) {
          const batchVerId = buildVerificationId(typeCode, yearNow);
          batchVerificationPayload = buildVerificationPayload({
            entry: {
              typeCode,
              sequenceNumber: startSeq,
              year: yearNow,
              nomorSurat: nomorLabel,
              title: units.length > 1 ? `${baseTitle} (Gabungan ${units.length} Surat)` : baseTitle,
              perihal: cleanPerihal,
              recipientName: recipientLabel,
              tanggalSurat: opts.letterDateText,
              summary: `Arsip gabungan Mail Merge ${units.length} penerima (${Array.from(unitSet).map(u => u.toUpperCase()).join('/') || primaryUnitId.toUpperCase()}), nomor ${firstNomor} s.d. ${lastBuilt?.nomorSurat || firstNomor}.`,
              verificationId: batchVerId
            },
            school: firstSchool,
            signerRole: session.template.signerRole || 'kepala_sekolah',
            verificationId: batchVerId
          });
        }

        const authUser = store.getState().authUser;
        const canAccessPrimaryUnit = authUser?.unitId === 'all'
          || authUser?.role === 'admin'
          || authUser?.unitId === primaryUnitId;
        const cloudRequestUnitId = canAccessPrimaryUnit ? primaryUnitId : (store.getActiveUnitId?.() || 'smk');
        const hasAuthToken = Boolean(getStoredAuthToken());

        if (isSahCombined && batchVerificationPayload && !hasAuthToken) {
          const pubRes = await registerVerificationInCloud(batchVerificationPayload);
          batchSyncOk = Boolean(pubRes.ok);
        }

        const entryPayload = {
          sequenceNumber: startSeq,
          typeCode,
          nomorSurat: nomorLabel,
          title: units.length > 1 ? `${baseTitle} (Gabungan ${units.length} Surat)` : baseTitle,
          recipientName: recipientLabel,
          perihal: cleanPerihal,
          tanggalSurat: opts.letterDateText,
          summary: `Gabungan Mail Merge ${units.length} surat (${Array.from(unitSet).map(u => u.toUpperCase()).join('/') || primaryUnitId.toUpperCase()}): ${firstNomor} s.d. ${lastBuilt?.nomorSurat || firstNomor}.`,
          signerRole: session.template.signerRole || 'kepala_sekolah',
          signerTitle: session.template.signerRole === 'tata_usaha' ? (firstSchool.tuTitle || 'Kepala Tata Usaha') : (firstSchool.principalTitle || 'Kepala Sekolah'),
          signerName: session.template.signerRole === 'tata_usaha' ? (firstSchool.tuName || '-') : (firstSchool.principalName || 'Kepala Sekolah'),
          signerNip: session.template.signerRole === 'tata_usaha' ? (firstSchool.tuNip || '-') : (firstSchool.principalNip || '-'),
          signerRank: session.template.signerRole === 'tata_usaha' ? (firstSchool.tuRank || '') : (firstSchool.principalRank || ''),
          isVerifiedSah: isSahCombined,
          verificationStatus: isSahCombined ? 'sah' : 'unverified',
          verificationMode: isSahCombined ? sigCfg.rightQrMode : '',
          ...(batchVerificationPayload ? {
            verificationId: batchVerificationPayload.verificationId,
            verificationUrl: batchVerificationPayload.verificationUrl,
            manageToken: batchVerificationPayload.manageToken,
            verificationStatement: batchVerificationPayload.verificationStatement,
            verificationDetails: batchVerificationPayload.details
          } : {}),
          mailMergeVerifications,
          cloudSynced: false,
          pendingCloudSync: false,
          cloudSyncError: '',
          authorizedAt: isSahCombined ? new Date().toISOString() : null,
          sourceMode: 'mail_merge_combined',
          isCombinedMailMerge: true,
          showKopEachPage: true,
          mergeCount: units.length,
          unitId: primaryUnitId,
          document: {
            profile: pageSetup.paperSize === 'f4' ? 'suratDinasF4' : 'suratDinas',
            paperSize: pageSetup.paperSize,
            orientation: pageSetup.orientation,
            customMargins: pageSetup.margins,
            fontFamily: pageSetup.fontFamily,
            fontSize: pageSetup.fontSize,
            lineSpacing: pageSetup.lineSpacing,
            pageSetup,
            targetUnitId: primaryUnitId,
            letterData: {
              schoolProfile: firstSchool,
              kopImage: firstSchool?.kopImage || '',
              options: pageSetup,
              formData: {
                nomorSurat: nomorLabel,
                tanggalSurat: opts.letterDateText,
                perihal: cleanPerihal,
                recipientName: recipientLabel
              }
            },
            blocks: []
          },
          smartPagesSnapshot: {
            pages: compacted.pages,
            sharedMedia: compacted.sharedMedia,
            letterOptions: {
              ...pageSetup,
              showKop: pageSetup.showKop !== false
            }
          },
          skipAutoAdvanceNumber: true
        };

        progress.update(82, 'Menyimpan arsip gabungan & menerbitkan ke Surat Keluar semua pengguna...', 2);
        const memorySnapshot = entryPayload.smartPagesSnapshot;
        let savedCloud = false;
        let cloudErrMsg = '';
        if (hasAuthToken) {
          const cloudRes = await recordOutgoingCloud({
            authorizeSah: false,
            signerRole: entryPayload.signerRole,
            verificationPayload: batchVerificationPayload,
            entry: {
              ...entryPayload,
              documentSnapshot: entryPayload.document
            }
          }, cloudRequestUnitId);
          if (cloudRes.ok && cloudRes.item) {
            const finalCloudItem = {
              ...cloudRes.item,
              ...(cloudRes.item.hasExternalSnapshot && !cloudRes.item.smartPagesSnapshot?.pages?.length && memorySnapshot
                ? { smartPagesSnapshot: memorySnapshot }
                : {}),
              cloudSynced: isSahCombined
                ? Boolean(allChildrenPublicSynced && (cloudRes.item.cloudSynced || cloudRes.verification))
                : true,
              pendingCloudSync: false,
              cloudSyncError: ''
            };
            store.upsertOutgoingLetterFromCloud(finalCloudItem);
            if (cloudRes.syncRev) setLastKnownSyncRev(cloudRes.syncRev);
            savedCloud = true;
          } else {
            cloudErrMsg = cloudRes.error || 'Gagal tersambung ke server workspace.';
          }
        }
        if (!savedCloud) {
          store.addOutgoingLetter({
            ...entryPayload,
            cloudSynced: hasAuthToken ? false : Boolean(isSahCombined && batchSyncOk && allChildrenPublicSynced),
            pendingCloudSync: hasAuthToken,
            cloudSyncError: cloudErrMsg
          });
        }

        if (hasAuthToken && !savedCloud) {
          await progress.fail(
            `Gagal menyimpan ke server cloud (${cloudErrMsg}). Arsip disimpan sementara secara LOKAL — buka tab Surat Keluar lalu klik "Sync Server" agar muncul di browser lain & HP.`
          );
          showToast(`Arsip disimpan LOKAL saja — gagal upload ke server: ${cloudErrMsg}`, 'error');
        } else {
          await progress.complete(
            hasAuthToken
              ? `✓ ${units.length} surat tersimpan di Server Cloud & dapat dilihat di seluruh perangkat!`
              : `✓ ${units.length} surat tersimpan secara lokal (Mode Offline).`
          );
          showToast(
            hasAuthToken
              ? `✓ ${units.length} surat Mail Merge tersimpan di Server Cloud & aktif untuk semua perangkat.`
              : `✓ ${units.length} surat Mail Merge tersimpan secara lokal.`,
            'success'
          );
        }
      } catch (err) {
        await progress.fail(`Gagal menyimpan ke Surat Keluar: ${err.message || 'kesalahan tidak diketahui'}`);
        showToast(`Gagal menyimpan ke Surat Keluar: ${err.message}`, 'error');
      }
    });

    container.querySelector('#mm-btn-open-wordpro')?.addEventListener('click', () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      const units = buildRecipientUnits(sheet.records, session.template);
      if (units.length === 0) {
        showToast('Tidak ada surat yang bisa dibuka.', 'warning');
        return;
      }
      const idx = Math.min(session.previewIndex, units.length - 1);
      const isAuthorized = isCurrentBatchAuthorized(session, units);
      const opts = buildMergeOptions(session, { isAuthorized });
      const verificationEntries = getAuthorizedEntriesForUnits(session, units);
      const built = buildRecipientPreviewEnvelope(session, units[idx], idx, {
        ...opts,
        isAuthorized,
        verificationEntry: isAuthorized ? (verificationEntries[idx] || null) : null
      });
      const docModel = built.docModel || buildRecipientDocModel(session.template, units[idx], idx, {
        ...opts,
        verificationEntry: isAuthorized ? (verificationEntries[idx] || null) : null
      });
      const pages = built.envelope?.smartPagesSnapshot?.pages || [];
      const school = built.envelope?.documentSnapshot?.letterData?.schoolProfile || store.getSchoolProfile();

      store.updateLetterOptions?.(built.pageSetup);
      store.setState({
        activeUploadedDocx: null,
        activeSmartVaultId: null,
        document: docModel,
        smartDocument: {
          pages,
          targetUnitId: built.targetUnitId || school.unitId || 'smk',
          schoolProfile: school,
          meta: {
            title: docModel.meta?.title || 'Surat Mail Merge',
            nomorSurat: built.nomorSurat
          }
        }
      }, true);
      showToast(`✓ Surat "${built.envelope?.recipientName || ''}" dibuka di Word Pro.`, 'success');
      if (typeof onNavigateTab === 'function') {
        onNavigateTab('smart-canvas');
      } else {
        document.querySelector('.nav-tab[data-tab="smart-canvas"]')?.click();
      }
    });
  };

  renderFull();

  if (session.simdikRombels === null && getStoredAuthToken()) {
    session.simdikRombels = [];
    fetchSimdikRombelsCloud({ activeOnly: 'true' }).then((res) => {
      if (res?.ok && Array.isArray(res.rombels)) {
        session.simdikRombels = res.rombels;
        const sel = container.querySelector('#mm-simdik-filter');
        if (sel && document.body.contains(sel)) {
          renderFull();
        }
      }
    }).catch(() => {});
  }
}
