/**
 * mailMergeHelper.js — Modul Utilitas Reusable untuk Mail Merge Enterprise Workspace
 * Menyediakan:
 * 1. Persistensi lebar & state panel (sidebar kiri, inspector kanan, ribbon, ruler, pola nama file)
 * 2. Ekstraksi placeholder dokumen, auto-mapping cerdas, validasi mapping, dan alias resolusi data
 * 3. Kategorisasi field merge (Identitas, Sekolah, Keuangan, Surat, Tanggal, Custom)
 * 4. Diagnostik kualitas dataset lokal (kolom kosong, duplikasi, format nominal/tanggal tidak konsisten, placeholder tak terpetakan)
 * 5. Dekorasi & pembersihan visual placeholder editor-only (tidak pernah masuk ke cetakan / DOCX)
 * 6. Pola penamaan file dinamis untuk ekspor massal
 */

import { sanitizeFilenamePart } from '../letters/smartNaming.js';

export const MM_STORAGE_KEYS = {
  leftWidth: 'docbuilder_mm_left_width_v1',
  leftCollapsed: 'docbuilder_mm_left_collapsed_v1',
  inspectorWidth: 'docbuilder_mm_inspector_width_v1',
  activeInspector: 'docbuilder_mm_active_inspector_v1',
  ribbonCollapsed: 'docbuilder_mm_ribbon_collapsed_v1',
  showRulers: 'docbuilder_mm_show_rulers_v1',
  filenamePattern: 'docbuilder_mm_filename_pattern_v1'
};

export const MM_SYSTEM_TOKENS = [
  { token: 'Nomor_Surat', label: 'Nomor Surat Otomatis', category: 'Surat' },
  { token: 'Tanggal_Surat', label: 'Tanggal Surat', category: 'Tanggal' },
  { token: 'No_Urut', label: 'Nomor Urut Penerima', category: 'Surat' },
  { token: 'Total_Tagihan', label: 'Total Nominal (Rp)', category: 'Keuangan' },
  { token: 'Total_Tagihan_Terbilang', label: 'Total Terbilang', category: 'Keuangan' },
  { token: 'Nama_Sekolah', label: 'Nama Sekolah Aktif', category: 'Sekolah' },
  { token: 'Nama_Kepsek', label: 'Nama Kepala Sekolah', category: 'Sekolah' },
  { token: 'NIP_Kepsek', label: 'NIP / NIY Kepala Sekolah', category: 'Sekolah' },
  { token: 'Rincian_Tagihan_Teks', label: 'Ringkasan Rincian Teks', category: 'Keuangan' }
];

const SYSTEM_TOKEN_SET = new Set(MM_SYSTEM_TOKENS.map(t => t.token.toUpperCase()));

function readLs(key, fallback) {
  try {
    const v = localStorage.getItem(key);
    return v === null ? fallback : v;
  } catch {
    return fallback;
  }
}

function writeLs(key, value) {
  try {
    localStorage.setItem(key, String(value));
  } catch {}
}

export function getMailMergeUiPrefs() {
  const lw = Number(readLs(MM_STORAGE_KEYS.leftWidth, '320'));
  const iw = Number(readLs(MM_STORAGE_KEYS.inspectorWidth, '312'));
  return {
    leftWidth: Number.isFinite(lw) ? Math.max(260, Math.min(460, lw)) : 320,
    leftCollapsed: readLs(MM_STORAGE_KEYS.leftCollapsed, 'false') === 'true',
    inspectorWidth: Number.isFinite(iw) ? Math.max(260, Math.min(440, iw)) : 312,
    // Default tertutup agar kanvas dokumen mengambil ruang terbesar
    activeInspector: readLs(MM_STORAGE_KEYS.activeInspector, ''),
    ribbonCollapsed: readLs(MM_STORAGE_KEYS.ribbonCollapsed, 'false') === 'true',
    showRulers: readLs(MM_STORAGE_KEYS.showRulers, 'true') !== 'false',
    filenamePattern: readLs(MM_STORAGE_KEYS.filenamePattern, 'Surat_{{Nama_Siswa}}_{{Kelas}}')
  };
}

export function saveMailMergeUiPrefs(patch = {}) {
  if (patch.leftWidth !== undefined) writeLs(MM_STORAGE_KEYS.leftWidth, patch.leftWidth);
  if (patch.leftCollapsed !== undefined) writeLs(MM_STORAGE_KEYS.leftCollapsed, patch.leftCollapsed ? 'true' : 'false');
  if (patch.inspectorWidth !== undefined) writeLs(MM_STORAGE_KEYS.inspectorWidth, patch.inspectorWidth);
  if (patch.activeInspector !== undefined) writeLs(MM_STORAGE_KEYS.activeInspector, patch.activeInspector || '');
  if (patch.ribbonCollapsed !== undefined) writeLs(MM_STORAGE_KEYS.ribbonCollapsed, patch.ribbonCollapsed ? 'true' : 'false');
  if (patch.showRulers !== undefined) writeLs(MM_STORAGE_KEYS.showRulers, patch.showRulers ? 'true' : 'false');
  if (patch.filenamePattern !== undefined) writeLs(MM_STORAGE_KEYS.filenamePattern, patch.filenamePattern);
}

export function resetMailMergeUiPrefs() {
  saveMailMergeUiPrefs({
    leftWidth: 320,
    leftCollapsed: false,
    inspectorWidth: 312,
    activeInspector: '',
    ribbonCollapsed: false,
    showRulers: true
  });
  return getMailMergeUiPrefs();
}

export function normalizeFieldKey(str = '') {
  return String(str || '')
    .toLowerCase()
    .replace(/[{}\[\]]/g, '')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

export function isSystemToken(token = '') {
  const up = String(token || '').trim().toUpperCase().replace(/\s+/g, '_');
  return SYSTEM_TOKEN_SET.has(up) || up === 'TABEL_MAIL_MERGE';
}

/**
 * Mengekstrak seluruh placeholder {{...}} dari template (canvas HTML maupun structured preset).
 */
export function extractTemplatePlaceholders(template = {}) {
  const found = [];
  const seen = new Set();
  const pushToken = (raw) => {
    const clean = String(raw || '').trim();
    if (!clean) return;
    const key = clean.toUpperCase();
    if (seen.has(key)) return;
    seen.add(key);
    found.push(clean);
  };

  const sources = [];
  if (template?.masterMode === 'canvas_html' && Array.isArray(template?.masterPages) && template.masterPages.length > 0) {
    template.masterPages.forEach((p) => {
      const h = p?.html || p?.bodyHtml || '';
      if (h) sources.push(String(h));
    });
  } else {
    sources.push(
      String(template?.letterTitle || template?.title || ''),
      String(template?.halTemplate || template?.perihal || ''),
      String(template?.tujuanTemplate || ''),
      String(template?.openingText || ''),
      String(template?.closingText || '')
    );
  }

  const rx = /\{\{\s*([^{}]+?)\s*\}\}/g;
  sources.forEach((src) => {
    let m;
    while ((m = rx.exec(src)) !== null) {
      pushToken(m[1]);
    }
  });
  return found;
}

const FIELD_SYNONYMS = [
  ['nama', 'nama siswa', 'nama lengkap', 'nama peserta', 'nama penerima', 'siswa', 'peserta didik'],
  ['nis', 'nisn', 'nomor induk', 'no induk'],
  ['kelas', 'rombel', 'tingkat', 'kelas rombel', 'kelas jurusan'],
  ['jurusan', 'program keahlian', 'kompetensi keahlian', 'prodi', 'konsentrasi'],
  ['unit', 'jenjang', 'unit sekolah', 'sekolah'],
  ['wali', 'orang tua', 'nama orang tua', 'nama ortu', 'nama wali', 'ayah', 'ibu'],
  ['alamat', 'alamat siswa', 'domisili'],
  ['hp', 'no hp', 'no hp ortu', 'telepon', 'telp', 'whatsapp', 'wa'],
  ['tagihan', 'jenis tagihan', 'uraian', 'keterangan', 'item', 'komponen'],
  ['jumlah', 'total', 'nominal', 'total tagihan', 'tunggakan', 'spp', 'biaya'],
  ['tanggal', 'tgl', 'jatuh tempo', 'tanggal surat', 'tanggal lahir', 'ttl']
];

/**
 * Mencari kolom Excel terbaik yang cocok dengan nama placeholder.
 */
export function findBestColumnMatch(placeholder, headers = []) {
  const list = Array.isArray(headers) ? headers.filter(Boolean) : [];
  if (!placeholder || list.length === 0) return '';

  const pTrim = String(placeholder).trim();
  const pLower = pTrim.toLowerCase();
  const pNorm = normalizeFieldKey(pTrim);

  // 1. Exact match (case-insensitive)
  const exact = list.find(h => String(h).trim().toLowerCase() === pLower);
  if (exact) return exact;

  // 2. Normalized exact match
  const normExact = list.find(h => normalizeFieldKey(h) === pNorm);
  if (normExact) return normExact;

  // 3. Contains / substring match
  const sub = list.find((h) => {
    const hn = normalizeFieldKey(h);
    return hn && pNorm && (hn.includes(pNorm) || pNorm.includes(hn));
  });
  if (sub) return sub;

  // 4. Synonym group match (prioritaskan urutan sinonim yang paling dekat!)
  const synGroup = FIELD_SYNONYMS.find(grp => grp.some(w => pNorm === w || pNorm.includes(w) || w.includes(pNorm)));
  if (synGroup) {
    for (const w of synGroup) {
      const exactSyn = list.find(h => normalizeFieldKey(h) === w);
      if (exactSyn) return exactSyn;
    }
    for (const w of synGroup) {
      const subSyn = list.find(h => normalizeFieldKey(h).includes(w));
      if (subSyn) return subSyn;
    }
  }

  return '';
}

/**
 * Membangun atau menyinkronkan daftar pemetaan field antara template aktif & kolom Excel.
 */
export function syncFieldMappings(existingMappings = [], template = {}, headers = []) {
  const headerList = Array.isArray(headers) ? headers.filter(Boolean) : [];
  const headerSet = new Set(headerList);
  const templateTokens = extractTemplatePlaceholders(template).filter(t => !isSystemToken(t));

  const mapByUpper = new Map();
  (Array.isArray(existingMappings) ? existingMappings : []).forEach((item) => {
    const ph = String(item?.placeholder || '').trim();
    if (!ph || isSystemToken(ph)) return;
    const col = String(item?.column || '').trim();
    mapByUpper.set(ph.toUpperCase(), {
      placeholder: ph,
      column: headerSet.has(col) ? col : '',
      custom: Boolean(item?.custom)
    });
  });

  // Pastikan setiap placeholder yang dipakai di template muncul di daftar pemetaan
  templateTokens.forEach((tok) => {
    const up = tok.toUpperCase();
    const existing = mapByUpper.get(up);
    if (!existing) {
      mapByUpper.set(up, {
        placeholder: tok,
        column: findBestColumnMatch(tok, headerList),
        custom: false
      });
    } else if (!existing.column) {
      existing.column = findBestColumnMatch(tok, headerList);
    }
  });

  // Lengkapi dengan kolom utama Excel agar panel Pemetaan langsung informatif
  headerList.slice(0, 10).forEach((hdr) => {
    const alreadyTarget = [...mapByUpper.values()].some(m => m.column === hdr);
    const up = String(hdr).trim().toUpperCase();
    if (!alreadyTarget && !mapByUpper.has(up)) {
      mapByUpper.set(up, {
        placeholder: hdr,
        column: hdr,
        custom: false
      });
    }
  });

  const tplUpperSet = new Set(templateTokens.map(t => t.toUpperCase()));
  return [...mapByUpper.values()].sort((a, b) => {
    const aIn = tplUpperSet.has(a.placeholder.toUpperCase()) ? 0 : 1;
    const bIn = tplUpperSet.has(b.placeholder.toUpperCase()) ? 0 : 1;
    if (aIn !== bIn) return aIn - bIn;
    return a.placeholder.localeCompare(b.placeholder);
  });
}

export function autoMapAllFields(mappings = [], headers = []) {
  return (Array.isArray(mappings) ? mappings : []).map((m) => {
    const matched = findBestColumnMatch(m.placeholder, headers);
    return {
      ...m,
      column: matched || m.column || ''
    };
  });
}

/**
 * Validasi status pemetaan placeholder terhadap template aktif & kolom Excel.
 */
export function validateFieldMappings(template = {}, mappings = [], headers = []) {
  const headerSet = new Set(Array.isArray(headers) ? headers : []);
  const headerNormSet = new Set((Array.isArray(headers) ? headers : []).map(h => normalizeFieldKey(h)));
  const mapLookup = new Map();
  (Array.isArray(mappings) ? mappings : []).forEach((m) => {
    if (m?.placeholder) {
      mapLookup.set(String(m.placeholder).trim().toUpperCase(), String(m.column || '').trim());
    }
  });

  const templateTokens = extractTemplatePlaceholders(template).filter(t => !isSystemToken(t));
  const unmappedPlaceholders = [];
  const mappedPlaceholders = [];

  templateTokens.forEach((tok) => {
    const up = tok.toUpperCase();
    const mappedCol = mapLookup.get(up) || '';
    const directMatch = headerSet.has(tok)
      || [...headerSet].some(h => h.toLowerCase() === tok.toLowerCase())
      || headerNormSet.has(normalizeFieldKey(tok));
    if ((mappedCol && headerSet.has(mappedCol)) || directMatch) {
      mappedPlaceholders.push(tok);
    } else {
      unmappedPlaceholders.push(tok);
    }
  });

  const activeMappingsCount = (Array.isArray(mappings) ? mappings : []).filter(m => m.column && headerSet.has(m.column)).length;

  return {
    totalTemplateTokens: templateTokens.length,
    mappedTemplateCount: mappedPlaceholders.length,
    unmappedPlaceholders,
    unmappedSet: new Set(unmappedPlaceholders.map(t => t.toUpperCase())),
    activeMappingsCount,
    isComplete: unmappedPlaceholders.length === 0
  };
}

/**
 * Membungkus daftar record flat { _rowId, _rowNum, _included, ...cols } sehingga
 * setiap record otomatis mengekspos alias placeholder hasil pemetaan
 * (mis. {{NAMA}} -> kolom "Nama_Siswa") tanpa mengubah record asli di sheet.
 */
export function buildAliasedRecordsForRender(records = [], mappings = []) {
  const list = Array.isArray(records) ? records : [];
  const activeMaps = (Array.isArray(mappings) ? mappings : []).filter(m => m?.placeholder && m?.column && m.placeholder !== m.column);
  if (activeMaps.length === 0) return list;

  return list.map((rec) => {
    if (!rec || typeof rec !== 'object') return rec;
    const next = { ...rec };
    activeMaps.forEach((m) => {
      if (next[m.column] !== undefined) {
        next[m.placeholder] = next[m.column];
      }
    });
    return next;
  });
}

/**
 * Mengelompokkan field ke dalam kategori standar enterprise untuk dropdown Field Picker.
 */
export function categorizeMergeFields(headers = [], mappings = []) {
  const groups = {
    Identitas: [],
    Sekolah: [],
    Keuangan: [],
    Surat: [],
    Tanggal: [],
    Custom: []
  };

  const seen = new Set();
  const addItem = (cat, token, desc = '', isCurrency = false, isSys = false) => {
    const up = String(token || '').trim().toUpperCase();
    if (!up || seen.has(up)) return;
    seen.add(up);
    groups[cat].push({ token: String(token).trim(), desc, isCurrency, isSys });
  };

  const classifyName = (name) => {
    const n = normalizeFieldKey(name);
    if (/(spp|dsp|tagihan|jumlah|total|nominal|tunggakan|biaya|iuran|cicilan|bayar|uang|denda|rupiah|rp|seragam|pkl|ujian)/.test(n)) {
      return { cat: 'Keuangan', isCurrency: true };
    }
    if (/(tanggal|tgl|jatuh tempo|bulan|tahun|hari|waktu|pukul|jam|ttl)/.test(n)) {
      return { cat: 'Tanggal', isCurrency: false };
    }
    if (/(nomor surat|no surat|perihal|lampiran|no urut|kode surat)/.test(n)) {
      return { cat: 'Surat', isCurrency: false };
    }
    if (/(kelas|rombel|jurusan|program|kompetensi|unit|jenjang|sekolah|kepsek|wali kelas|tapel|semester)/.test(n)) {
      return { cat: 'Sekolah', isCurrency: false };
    }
    if (/(nama|nis|nisn|nik|siswa|peserta|wali|orang tua|ortu|ayah|ibu|alamat|hp|telp|wa|jk|kelamin)/.test(n)) {
      return { cat: 'Identitas', isCurrency: false };
    }
    return { cat: 'Custom', isCurrency: false };
  };

  (Array.isArray(mappings) ? mappings : []).forEach((m) => {
    if (!m?.placeholder) return;
    const { cat, isCurrency } = classifyName(m.placeholder);
    addItem(cat, m.placeholder, m.column ? `Kolom: ${m.column}` : 'Belum dipetakan', isCurrency, false);
  });

  (Array.isArray(headers) ? headers : []).forEach((h) => {
    if (!h) return;
    const { cat, isCurrency } = classifyName(h);
    addItem(cat, h, 'Kolom Excel', isCurrency, false);
  });

  MM_SYSTEM_TOKENS.forEach((st) => {
    addItem(st.category, st.token, st.label, st.token.toLowerCase().includes('tagihan'), true);
  });

  return groups;
}

/**
 * Memilih 3–4 kolom paling relevan untuk pratinjau ringkas Daftar Penerima di sidebar kiri.
 */
export function pickSidebarPreviewColumns(headers = [], template = {}) {
  const list = Array.isArray(headers) ? headers.filter(Boolean) : [];
  if (list.length === 0) return [];

  const chosen = [];
  const pushUnique = (col) => {
    if (col && list.includes(col) && !chosen.includes(col)) chosen.push(col);
  };

  pushUnique(template?.recipientField || list.find(h => /nama/i.test(h) && !/ortu|wali/i.test(h)) || list[0]);
  pushUnique(list.find(h => /kelas|rombel|unit|jenjang/i.test(h) && !chosen.includes(h)));
  pushUnique(list.find(h => /jenis|tagihan|uraian|jurusan|nis$/i.test(h) && !chosen.includes(h)));
  pushUnique(list.find(h => /jumlah|total|nominal|spp|tunggakan|biaya/i.test(h) && !chosen.includes(h)));

  for (const h of list) {
    if (chosen.length >= 4) break;
    if (/^no$/i.test(h)) continue;
    pushUnique(h);
  }
  return chosen.slice(0, 4);
}

/**
 * Diagnostik kualitas data lokal pada flat records (0 network call — privasi 100% aman).
 */
export function analyzeMailMergeQuality(sheet, template = {}, mappings = []) {
  const warnings = [];
  const headers = Array.isArray(sheet?.headers) ? sheet.headers : [];
  const records = Array.isArray(sheet?.records) ? sheet.records : [];
  const activeRecords = records.filter(r => r && r._included !== false);

  if (records.length === 0) {
    warnings.push({
      id: 'empty-dataset',
      severity: 'warn',
      title: 'Belum ada data penerima',
      detail: 'Unggah file Excel/CSV, tempel data, atau tarik data siswa dari SIMDIK.'
    });
    return { ok: false, issueCount: warnings.length, warnings, emptyColumns: [], duplicateCount: 0, inconsistentCols: [] };
  }

  // 1. Validasi placeholder tak terpetakan
  const validation = validateFieldMappings(template, mappings, headers);
  if (validation.unmappedPlaceholders.length > 0) {
    warnings.push({
      id: 'unmapped-placeholders',
      severity: 'warn',
      title: `${validation.unmappedPlaceholders.length} placeholder belum terhubung ke kolom data`,
      detail: validation.unmappedPlaceholders.slice(0, 6).map(p => `{{${p}}}`).join(', '),
      action: 'open-field-inspector'
    });
  }

  // 2. Kolom kosong total
  const emptyColumns = headers.filter((h) => {
    return records.every(r => !String(r?.[h] ?? '').trim());
  });
  if (emptyColumns.length > 0) {
    warnings.push({
      id: 'empty-columns',
      severity: 'warn',
      title: `${emptyColumns.length} kolom sepenuhnya kosong`,
      detail: emptyColumns.slice(0, 5).join(', ')
    });
  }

  // 3. Deteksi duplikasi penerima (berdasarkan kolom nama/NIS)
  const nameCol = template?.recipientField && headers.includes(template.recipientField)
    ? template.recipientField
    : (headers.find(h => /nama/i.test(h) && !/ortu|wali/i.test(h)) || headers[0]);
  const nisCol = headers.find(h => /^nisn?$/i.test(String(h).trim()));
  let duplicateCount = 0;
  const dupSamples = [];
  if (nameCol) {
    const seenKeys = new Set();
    records.forEach((r) => {
      const nVal = String(r?.[nameCol] ?? '').trim().toLowerCase();
      const idVal = nisCol ? String(r?.[nisCol] ?? '').trim().toLowerCase() : '';
      const key = idVal ? `${nVal}|${idVal}` : nVal;
      if (!nVal) return;
      if (seenKeys.has(key)) {
        duplicateCount++;
        if (dupSamples.length < 3) dupSamples.push(String(r?.[nameCol] ?? '').trim());
      } else {
        seenKeys.add(key);
      }
    });
  }
  if (duplicateCount > 0) {
    warnings.push({
      id: 'duplicate-rows',
      severity: 'info',
      title: `${duplicateCount} baris memiliki nama/NIS yang sama`,
      detail: `Contoh: ${dupSamples.join(', ')} (akan digabung bila kolom Grouping aktif).`
    });
  }

  // 4. Deteksi ketidakkonsistenan format angka/nominal pada kolom keuangan
  const inconsistentCols = [];
  headers.forEach((h) => {
    if (!/(spp|dsp|tagihan|jumlah|total|nominal|tunggakan|biaya|iuran|bayar|seragam|pkl)/i.test(h)) return;
    let numericLike = 0;
    let textWeird = 0;
    records.forEach((r) => {
      const raw = String(r?.[h] ?? '').trim();
      if (!raw || raw === '-' || raw === '0') return;
      const cleaned = raw.replace(/rp\.?/gi, '').replace(/[\s.,]/g, '');
      if (/^\d+$/.test(cleaned)) numericLike++;
      else textWeird++;
    });
    if (numericLike > 0 && textWeird > 0) {
      inconsistentCols.push(h);
    }
  });
  if (inconsistentCols.length > 0) {
    warnings.push({
      id: 'inconsistent-currency',
      severity: 'warn',
      title: `Format nominal tidak konsisten pada ${inconsistentCols.length} kolom`,
      detail: `${inconsistentCols.slice(0, 4).join(', ')} mengandung campuran angka dan teks.`
    });
  }

  // 5. Tidak ada penerima terpilih
  if (activeRecords.length === 0) {
    warnings.push({
      id: 'none-selected',
      severity: 'warn',
      title: 'Belum ada penerima yang dicentang',
      detail: 'Pilih minimal 1 baris pada Daftar Penerima sebelum menjalankan Mail Merge.'
    });
  }

  return {
    ok: warnings.filter(w => w.severity === 'warn').length === 0,
    issueCount: warnings.filter(w => w.severity === 'warn').length,
    warnings,
    emptyColumns,
    duplicateCount,
    inconsistentCols
  };
}

/**
 * Mengubah teks mentah {{PLACEHOLDER}} dan [[TABEL_MAIL_MERGE]] di dalam HTML editor
 * menjadi pill visual biru lembut (editor-only), tanpa menyentuh atribut tag HTML.
 */
export function decoratePlaceholdersForEditorHtml(rawHtml = '', unmappedSet = new Set()) {
  const cleanFirst = stripEditorPlaceholderSpans(rawHtml);
  if (!cleanFirst || typeof document === 'undefined') return cleanFirst;

  const temp = document.createElement('div');
  temp.innerHTML = cleanFirst;

  const walker = document.createTreeWalker(temp, NodeFilter.SHOW_TEXT, null);
  const textNodes = [];
  let node;
  while ((node = walker.nextNode())) {
    if (node.nodeValue && (/\{\{[^{}]+\}\}/.test(node.nodeValue) || /\[\[TABEL_MAIL_MERGE\]\]/i.test(node.nodeValue))) {
      const parent = node.parentElement;
      if (parent && !parent.closest('.mm-ph-token') && parent.tagName !== 'STYLE' && parent.tagName !== 'SCRIPT') {
        textNodes.push(node);
      }
    }
  }

  const tokenRx = /(\{\{\s*[^{}]+?\s*\}\}|\[\[TABEL_MAIL_MERGE\]\])/gi;
  textNodes.forEach((tNode) => {
    const text = tNode.nodeValue || '';
    const parts = text.split(tokenRx);
    if (parts.length <= 1) return;
    const frag = document.createDocumentFragment();
    parts.forEach((part) => {
      if (!part) return;
      if (/^\{\{\s*[^{}]+?\s*\}\}$/.test(part)) {
        const innerName = part.replace(/^\{\{\s*|\s*\}\}$/g, '').trim();
        const isUnmapped = !isSystemToken(innerName) && unmappedSet && unmappedSet.has(innerName.toUpperCase());
        const span = document.createElement('span');
        span.className = `mm-ph-token${isUnmapped ? ' is-unmapped' : ''}`;
        span.setAttribute('data-mm-token', '1');
        span.setAttribute('title', isUnmapped ? `Belum dipetakan: ${part}` : `Field Merge: ${part}`);
        span.textContent = part;
        frag.appendChild(span);
      } else if (/^\[\[TABEL_MAIL_MERGE\]\]$/i.test(part)) {
        const span = document.createElement('span');
        span.className = 'mm-ph-token is-table-marker';
        span.setAttribute('data-mm-token', '1');
        span.setAttribute('title', 'Posisi penyisipan Tabel Dinamis Mail Merge');
        span.textContent = '[[TABEL_MAIL_MERGE]]';
        frag.appendChild(span);
      } else {
        frag.appendChild(document.createTextNode(part));
      }
    });
    tNode.parentNode?.replaceChild(frag, tNode);
  });

  return temp.innerHTML;
}

/**
 * Menghapus seluruh pembungkus <span class="mm-ph-token"> kembali ke teks murni {{...}}
 * agar output cetak, PDF, dan DOCX 100% bersih tanpa styling editor.
 */
export function stripEditorPlaceholderSpans(html = '') {
  const str = String(html || '');
  if (!str.includes('mm-ph-token') && !str.includes('data-mm-token')) return str;
  if (typeof document === 'undefined') {
    return str.replace(/<span[^>]*class="[^"]*mm-ph-token[^"]*"[^>]*>(.*?)<\/span>/gi, '$1');
  }
  const temp = document.createElement('div');
  temp.innerHTML = str;
  temp.querySelectorAll('span.mm-ph-token, span[data-mm-token="1"]').forEach((sp) => {
    const txt = document.createTextNode(sp.textContent || '');
    sp.parentNode?.replaceChild(txt, sp);
  });
  return temp.innerHTML;
}

/**
 * Membangun nama file dinamis berdasarkan pola (mis. Surat_Tagihan_{{Nama_Siswa}}_{{Kelas}})
 * dengan data penerima aktif.
 */
export function formatDynamicOutputFilename(pattern, { row = {}, fallbackRecipient = '', index = 0, ext = 'docx' } = {}) {
  const tpl = String(pattern || '').trim() || 'Surat_{{Nama_Siswa}}_{{Kelas}}';
  const lookup = {};
  Object.entries(row || {}).forEach(([k, v]) => {
    if (k.startsWith('_')) return;
    const rawKey = String(k).trim().toLowerCase();
    const val = String(v ?? '').trim();
    lookup[rawKey] = val;
    lookup[rawKey.replace(/\s+/g, '_')] = val;
    lookup[rawKey.replace(/[^a-z0-9]+/g, '')] = val;
  });
  if (fallbackRecipient) {
    lookup['nama'] = lookup['nama'] || fallbackRecipient;
    lookup['nama_siswa'] = lookup['nama_siswa'] || fallbackRecipient;
    lookup['namasiswa'] = lookup['namasiswa'] || fallbackRecipient;
  }
  lookup['no_urut'] = String(index + 1).padStart(3, '0');
  lookup['nourut'] = lookup['no_urut'];

  const resolved = tpl.replace(/\{\{\s*([^{}]+?)\s*\}\}/g, (_, key) => {
    const kLow = String(key).trim().toLowerCase();
    const kUnder = kLow.replace(/\s+/g, '_');
    const kFlat = kLow.replace(/[^a-z0-9]+/g, '');
    return lookup[kLow] || lookup[kUnder] || lookup[kFlat] || '';
  });

  const cleanBase = sanitizeFilenamePart(
    resolved.replace(/_{2,}/g, '_').replace(/^_+|_+$/g, ''),
    `Surat_${String(index + 1).padStart(3, '0')}`
  );
  const cleanExt = String(ext || '').replace(/^\./, '');
  return cleanExt ? `${cleanBase}.${cleanExt}` : cleanBase;
}
