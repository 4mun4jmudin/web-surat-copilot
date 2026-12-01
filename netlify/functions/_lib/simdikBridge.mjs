/**
 * netlify/functions/_lib/simdikBridge.mjs
 * Jembatan Backend Aman ke API Core SIMDIK Al-Hawari (https://app.al-hawari.sch.id)
 * Menangani pengambilan Data Siswa, Guru/Staf, Rombel, serta verifikasi Login SSO
 * dari sisi server (header x-api-key tidak pernah diekspos ke browser klien).
 */

import { getDefaultSchoolProfileForUnit } from '../../../js/letters/schoolProfile.js';

export const DEFAULT_SIMDIK_BASE_URL = 'https://app.al-hawari.sch.id';
export const SIMDIK_CONFIG_BLOB_KEY = 'simdik_config';
export const SIMDIK_CACHE_BLOB_KEY = 'simdik_cache_v1';

const MONTHS_ID = [
  'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
  'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
];

function readEnv(env, key, fallback = '') {
  if (env && typeof env === 'object' && env[key]) return String(env[key]).trim();
  if (typeof globalThis.Netlify !== 'undefined' && globalThis.Netlify?.env?.get) {
    const v = globalThis.Netlify.env.get(key);
    if (v) return String(v).trim();
  }
  if (typeof process !== 'undefined' && process.env && process.env[key]) {
    return String(process.env[key]).trim();
  }
  return fallback;
}

export function normalizeMajorName(rawMajor = '', majorCode = '') {
  const cleaned = String(rawMajor || '')
    .replace(/\bDesian\b/gi, 'Desain')
    .trim();
  if (cleaned) return cleaned;
  const code = String(majorCode || '').trim().toUpperCase();
  if (code === 'DKV') return 'Desain Komunikasi Visual';
  if (code === 'MM') return 'Multimedia';
  if (code === 'ATPH') return 'Agribisnis Tanaman Pangan dan Hortikultura';
  if (code === 'DPIB') return 'Desain Pemodelan dan Informasi Bangunan';
  return '';
}

export function formatDateIdFromIso(rawDob) {
  if (!rawDob) return '';
  const str = String(rawDob).trim();
  if (!str) return '';
  const d = new Date(str);
  if (Number.isNaN(d.getTime())) return str;
  const day = d.getUTCDate();
  const month = MONTHS_ID[d.getUTCMonth()] || '';
  const year = d.getUTCFullYear();
  return `${day} ${month} ${year}`.trim();
}

export function formatGenderLabel(rawGender) {
  const g = String(rawGender || '').trim().toUpperCase();
  if (g === 'L' || g === 'LAKI-LAKI' || g === 'MALE' || g === 'M') return 'Laki-laki';
  if (g === 'P' || g === 'PEREMPUAN' || g === 'FEMALE' || g === 'F') return 'Perempuan';
  return String(rawGender || '').trim();
}

export async function getSimdikConfigSafe(wsStore, env) {
  const stored = (await wsStore.get(SIMDIK_CONFIG_BLOB_KEY, { type: 'json' })) || {};
  const envBase = readEnv(env, 'CORE_API_BASE_URL', '');
  const envKey = readEnv(env, 'CORE_API_KEY', '') || readEnv(env, 'EXTERNAL_API_KEY', '');

  const baseUrl = String(stored.baseUrl || envBase || DEFAULT_SIMDIK_BASE_URL)
    .trim()
    .replace(/\/+$/, '');
  const apiKey = String(stored.apiKey || envKey || '').trim();
  const ssoEnabled = stored.ssoEnabled !== false;
  const configured = Boolean(baseUrl && apiKey);

  return {
    internal: {
      baseUrl,
      apiKey,
      ssoEnabled,
      configured
    },
    publicStatus: {
      configured,
      baseUrl,
      hasEnvKey: Boolean(envKey),
      hasCustomKey: Boolean(stored.apiKey),
      ssoEnabled,
      lastSyncAt: stored.lastSyncAt || '',
      lastError: stored.lastError || '',
      counts: stored.counts || null
    }
  };
}

export async function saveSimdikStatusUpdate(wsStore, patch = {}) {
  const cur = (await wsStore.get(SIMDIK_CONFIG_BLOB_KEY, { type: 'json' })) || {};
  const next = {
    ...cur,
    ...patch,
    updatedAt: new Date().toISOString()
  };
  await wsStore.setJSON(SIMDIK_CONFIG_BLOB_KEY, next);
  return next;
}

async function requestSimdikEndpoint(wsStore, env, path, {
  method = 'GET',
  body = null,
  timeoutMs = 14000,
  fetchImpl = globalThis.fetch,
  overrideBaseUrl = '',
  overrideApiKey = ''
} = {}) {
  const { internal } = await getSimdikConfigSafe(wsStore, env);
  const baseUrl = String(overrideBaseUrl || internal.baseUrl || DEFAULT_SIMDIK_BASE_URL).replace(/\/+$/, '');
  const apiKey = String(overrideApiKey || internal.apiKey || '').trim();

  if (!apiKey) {
    return {
      ok: false,
      status: 503,
      unconfigured: true,
      error: 'API Key Core SIMDIK belum dikonfigurasi pada server.'
    };
  }
  if (typeof fetchImpl !== 'function') {
    return { ok: false, status: 500, error: 'Fetch client tidak tersedia di runtime server.' };
  }

  const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
  const timer = controller ? setTimeout(() => controller.abort(), timeoutMs) : null;

  try {
    const res = await fetchImpl(`${baseUrl}${path}`, {
      method,
      headers: {
        'x-api-key': apiKey,
        'Accept': 'application/json',
        'User-Agent': 'AlHawari-DocBuilder-Server/1.0',
        ...(body ? { 'Content-Type': 'application/json' } : {})
      },
      body: body ? JSON.stringify(body) : undefined,
      signal: controller?.signal
    });
    const text = await res.text();
    let json = null;
    try { json = text ? JSON.parse(text) : null; } catch { json = null; }

    if (!res.ok || json?.ok === false) {
      const server = res.headers?.get?.('server') || '';
      const cfRay = res.headers?.get?.('cf-ray') || '';
      const cfMitigated = res.headers?.get?.('cf-mitigated') || '';
      const contentType = res.headers?.get?.('content-type') || '';
      const titleMatch = !json ? String(text || '').match(/<title[^>]*>([\s\S]{1,120}?)<\/title>/i) : null;
      const htmlTitle = titleMatch ? titleMatch[1].replace(/\s+/g, ' ').trim() : '';
      const codeMatch = !json ? String(text || '').match(/\bError\s+(\d{3,4})\b/i) : null;
      const cfErrorCode = codeMatch ? codeMatch[1] : '';
      const diagnostics = {
        ...(server ? { server } : {}),
        ...(cfRay ? { cfRay } : {}),
        ...(cfMitigated ? { cfMitigated } : {}),
        ...(contentType ? { contentType } : {}),
        ...(htmlTitle ? { htmlTitle } : {}),
        ...(cfErrorCode ? { cfErrorCode } : {})
      };
      const diagParts = [
        server ? `Server: ${server}` : '',
        cfMitigated ? `cf-mitigated: ${cfMitigated}` : '',
        cfErrorCode ? `Kode: ${cfErrorCode}` : '',
        htmlTitle ? `Halaman: ${htmlTitle}` : '',
        cfRay ? `Ray: ${cfRay}` : ''
      ].filter(Boolean);
      const errMsg = json?.error || json?.message
        || `SIMDIK Core API merespons HTTP ${res.status}${diagParts.length ? ` (${diagParts.join(' | ')})` : '.'}`;
      return { ok: false, status: res.status, error: errMsg, data: json, diagnostics };
    }

    return { ok: true, status: res.status, data: json || {} };
  } catch (err) {
    const isAbort = err?.name === 'AbortError';
    return {
      ok: false,
      status: 504,
      error: isAbort
        ? 'Koneksi ke server SIMDIK melebihi batas waktu (timeout).'
        : `Gagal menghubungi server SIMDIK: ${err?.message || 'network error'}`
    };
  } finally {
    if (timer) clearTimeout(timer);
  }
}

export function normalizeSimdikStudent(raw = {}) {
  const rombel = raw.rombel && typeof raw.rombel === 'object' ? raw.rombel : {};
  const schoolLevel = String(rombel.schoolLevel || raw.schoolLevel || '').trim().toUpperCase();
  const unitId = schoolLevel === 'SMP' ? 'smp' : 'smk';
  const className = String(rombel.className || rombel.name || '').trim();
  const majorCode = String(rombel.majorCode || '').trim().toUpperCase();
  const majorName = normalizeMajorName(rombel.majorName, majorCode);
  const pob = String(raw.pob || '').trim();
  const dobFormatted = formatDateIdFromIso(raw.dob);
  const ttl = pob && dobFormatted
    ? `${pob}, ${dobFormatted}`
    : (pob || dobFormatted || '');
  const fatherName = String(raw.fatherName || '').trim();
  const motherName = String(raw.motherName || '').trim();
  const guardianName = String(raw.guardianName || '').trim();
  const parentName = fatherName || motherName || guardianName || '';
  const homeroomRaw = typeof rombel.homeroomTeacher === 'string'
    ? rombel.homeroomTeacher
    : (rombel.homeroomTeacher?.name || '');
  const homeroomTeacher = /^admin$/i.test(String(homeroomRaw || '').trim()) ? '' : String(homeroomRaw || '').trim();

  return {
    id: String(raw.id || ''),
    userId: String(raw.userId || ''),
    username: String(raw.username || ''),
    isActive: Boolean(raw.isActive),
    nis: String(raw.nis || '').trim(),
    nisn: String(raw.nisn || '').trim(),
    name: String(raw.name || '').trim(),
    gender: formatGenderLabel(raw.gender),
    pob,
    dob: raw.dob || null,
    dobFormatted,
    ttl,
    religion: String(raw.religion || '').trim(),
    address: String(raw.address || raw.parentAddress || '').trim(),
    phone: String(raw.phone || '').trim(),
    email: String(raw.email || '').trim(),
    fatherName,
    motherName,
    guardianName,
    parentName,
    parentPhone: String(raw.parentPhone || '').trim(),
    photo: String(raw.photo || '').trim(),
    academicYear: String(raw.academicYear || '').trim(),
    unitId,
    schoolLevel: schoolLevel || (unitId === 'smp' ? 'SMP' : 'SMK'),
    rombelId: String(rombel.id || ''),
    rombelName: String(rombel.name || className || '').trim(),
    className,
    majorCode,
    majorName,
    kelasJurusan: [className, majorName && !className.toUpperCase().includes(majorName.toUpperCase()) ? majorName : '']
      .filter(Boolean)
      .join(' — ') || className,
    homeroomTeacher
  };
}

export function normalizeSimdikRombel(raw = {}) {
  const schoolLevel = String(raw.schoolLevel || '').trim().toUpperCase();
  const majorCode = String(raw.majorCode || '').trim().toUpperCase();
  const majorName = normalizeMajorName(raw.majorName, majorCode);
  const rawHomeroom = raw.homeroomTeacher && typeof raw.homeroomTeacher === 'object'
    ? raw.homeroomTeacher
    : (typeof raw.homeroomTeacher === 'string' ? { name: raw.homeroomTeacher } : null);
  const cleanHomeroomName = rawHomeroom?.name && !/^admin$/i.test(String(rawHomeroom.name).trim())
    ? String(rawHomeroom.name).trim()
    : '';

  return {
    id: String(raw.id || ''),
    name: String(raw.name || '').trim(),
    className: String(raw.className || raw.name || '').trim(),
    schoolLevel: schoolLevel || 'SMK',
    unitId: schoolLevel === 'SMP' ? 'smp' : 'smk',
    majorCode,
    majorName,
    semester: String(raw.semester || '').trim(),
    isActiveSemester: Boolean(raw.isActiveSemester),
    studentCount: Number(raw.studentCount) || 0,
    homeroomTeacher: cleanHomeroomName
      ? { id: String(rawHomeroom?.id || ''), name: cleanHomeroomName, nip: String(rawHomeroom?.nip || '').trim() }
      : null
  };
}

function inferTeacherUnitHint(raw = {}) {
  const lowerName = String(raw.name || '').toLowerCase();
  if (lowerName.includes('yangyang budiman') || lowerName.includes('yoga yudistira')) return 'smp';
  if (lowerName.includes('dian nurhamdani')) return 'smk';

  const homerooms = Array.isArray(raw.homeroomRombels) ? raw.homeroomRombels : [];
  let hasSmp = false;
  let hasSmk = false;
  for (const hr of homerooms) {
    const hName = String(hr?.name || '').toUpperCase();
    if (/^(VII|VIII|IX)\b/.test(hName)) hasSmp = true;
    if (/^(X|XI|XII)\b/.test(hName)) hasSmk = true;
  }
  if (hasSmp && !hasSmk) return 'smp';
  if (hasSmk && !hasSmp) return 'smk';
  return 'yayasan';
}

export function normalizeSimdikTeacher(raw = {}) {
  const unitHint = inferTeacherUnitHint(raw);
  const activeHomerooms = (Array.isArray(raw.homeroomRombels) ? raw.homeroomRombels : [])
    .map(h => String(h?.name || '').trim())
    .filter(Boolean);
  const latestHomeroom = activeHomerooms.find(n => /2026\/2027/i.test(n)) || activeHomerooms[activeHomerooms.length - 1] || '';
  const cleanHomeroomClass = latestHomeroom.replace(/\s+(Ganjil|Genap)\s+\d{4}\/\d{4}$/i, '').trim();

  const rawRole = String(raw.role || 'GURU').toUpperCase();
  let displayRole = String(raw.jabatan || '').trim();
  if (rawRole === 'KEPSEK') {
    displayRole = unitHint === 'smp' ? 'Kepala Sekolah SMP' : (unitHint === 'smk' ? 'Kepala Sekolah SMK' : 'Kepala Sekolah');
  } else if (!displayRole || /^guru mata pelajaran$/i.test(displayRole)) {
    displayRole = cleanHomeroomClass ? `Guru / Wali Kelas ${cleanHomeroomClass}` : 'Guru';
  }

  return {
    id: String(raw.id || ''),
    userId: String(raw.userId || ''),
    username: String(raw.username || '').trim(),
    simdikRole: rawRole,
    isActive: raw.isActive !== false,
    name: String(raw.name || '').trim(),
    nip: String(raw.nip || '').trim(),
    jabatan: displayRole,
    rawJabatan: String(raw.jabatan || '').trim(),
    unitHint,
    email: String(raw.email || '').trim(),
    phone: String(raw.phone || '').trim(),
    address: String(raw.address || '').trim(),
    photo: String(raw.photo || '').trim(),
    homeroomRombels: activeHomerooms,
    homeroomClass: cleanHomeroomClass,
    isTechnicalAccount: (rawRole === 'ADMIN' || rawRole === 'SUPER_ADMIN') && /^(admin|superadmin)$/i.test(String(raw.name || '').trim())
  };
}

export function mapSimdikTeachersToStaffDirectory(teachers = []) {
  return teachers
    .map(t => (t && t.simdikRole ? t : normalizeSimdikTeacher(t)))
    .filter(t => t.name && t.isActive !== false && !t.isTechnicalAccount)
    .map((t, index) => {
      const baseNoTitle = t.name.split(',')[0].replace(/^(Drs?\.|Ir\.|H\.|Hj\.|M\.)\s+/i, '').trim();
      const firstToken = baseNoTitle.split(/\s+/)[0] || '';
      const aliases = Array.from(new Set([
        t.name.split(',')[0].trim(),
        baseNoTitle,
        firstToken.length >= 3 ? firstToken : ''
      ].filter(Boolean)));
      return {
        id: `simdik-${t.id || index + 1}`,
        name: t.name,
        nip: t.nip || '',
        role: t.jabatan || 'Guru',
        unitHint: t.unitHint || 'yayasan',
        aliases
      };
    });
}

export async function fetchSimdikStudents(wsStore, env, query = {}, fetchImpl = globalThis.fetch) {
  const q = String(query.q || '').trim();
  const nis = String(query.nis || '').trim();
  const nisn = String(query.nisn || '').trim();
  const rombelId = String(query.rombelId || '').trim();
  const schoolLevel = String(query.schoolLevel || '').trim().toUpperCase();
  const activeOnly = String(query.activeOnly ?? 'true').toLowerCase() !== 'false';
  const explicitAllPages = String(query.allPages ?? '').toLowerCase() === 'true';
  const hasNarrowFilter = Boolean(q || nis || nisn || rombelId);
  const allPages = explicitAllPages
    || (!hasNarrowFilter && (activeOnly || schoolLevel === 'SMP' || schoolLevel === 'SMK' || Number(query.limit) > 500));

  const buildPath = (page, limit) => {
    const sp = new URLSearchParams();
    if (q) sp.set('q', q);
    if (nis) sp.set('nis', nis);
    if (nisn) sp.set('nisn', nisn);
    if (rombelId) sp.set('rombelId', rombelId);
    sp.set('page', String(page));
    sp.set('limit', String(Math.min(500, Math.max(1, limit))));
    return `/api/external/students?${sp.toString()}`;
  };

  let rawStudents = [];
  let meta = { total: 0, page: 1, limit: 100, totalPages: 1 };

  if (allPages) {
    const first = await requestSimdikEndpoint(wsStore, env, buildPath(1, 500), { fetchImpl });
    if (!first.ok) return first;
    rawStudents = Array.isArray(first.data?.students) ? [...first.data.students] : [];
    meta = first.data?.meta || meta;
    const totalPages = Math.min(5, Number(meta.totalPages) || 1);
    for (let p = 2; p <= totalPages; p += 1) {
      const next = await requestSimdikEndpoint(wsStore, env, buildPath(p, 500), { fetchImpl });
      if (next.ok && Array.isArray(next.data?.students)) {
        rawStudents.push(...next.data.students);
      }
    }
  } else {
    const page = Math.max(1, Number(query.page) || 1);
    const limit = Math.min(500, Math.max(1, Number(query.limit) || 100));
    const res = await requestSimdikEndpoint(wsStore, env, buildPath(page, limit), { fetchImpl });
    if (!res.ok) return res;
    rawStudents = Array.isArray(res.data?.students) ? res.data.students : [];
    meta = res.data?.meta || { total: rawStudents.length, page, limit, totalPages: 1 };
  }

  let normalized = rawStudents.map(normalizeSimdikStudent);
  if (activeOnly) {
    normalized = normalized.filter(s => s.isActive);
  }
  if (schoolLevel === 'SMP' || schoolLevel === 'SMK') {
    normalized = normalized.filter(s => s.schoolLevel === schoolLevel);
  }
  const requestedLimit = Number(query.limit) || 0;
  if (!explicitAllPages && requestedLimit > 0 && normalized.length > requestedLimit) {
    normalized = normalized.slice(0, requestedLimit);
  }

  return {
    ok: true,
    meta: {
      ...meta,
      returned: normalized.length,
      activeOnly,
      schoolLevel: schoolLevel || 'ALL'
    },
    students: normalized
  };
}

export async function fetchSimdikTeachers(wsStore, env, query = {}, fetchImpl = globalThis.fetch) {
  const sp = new URLSearchParams();
  if (query.q) sp.set('q', String(query.q).trim());
  sp.set('page', String(Math.max(1, Number(query.page) || 1)));
  sp.set('limit', String(Math.min(200, Math.max(1, Number(query.limit) || 200))));

  const res = await requestSimdikEndpoint(wsStore, env, `/api/external/teachers?${sp.toString()}`, { fetchImpl });
  if (!res.ok) return res;
  const rawList = Array.isArray(res.data?.teachers) ? res.data.teachers : [];
  const teachers = rawList.map(normalizeSimdikTeacher);
  return {
    ok: true,
    meta: res.data?.meta || { total: teachers.length, page: 1, limit: 200, totalPages: 1 },
    teachers,
    staffDirectory: mapSimdikTeachersToStaffDirectory(teachers)
  };
}

export async function fetchSimdikRombels(wsStore, env, query = {}, fetchImpl = globalThis.fetch) {
  const res = await requestSimdikEndpoint(wsStore, env, '/api/external/rombels', { fetchImpl });
  if (!res.ok) return res;
  const rawList = Array.isArray(res.data?.rombels) ? res.data.rombels : [];
  let rombels = rawList.map(normalizeSimdikRombel);
  const activeOnly = String(query.activeOnly ?? 'false').toLowerCase() === 'true';
  const schoolLevel = String(query.schoolLevel || '').trim().toUpperCase();
  if (activeOnly) {
    rombels = rombels.filter(r => r.isActiveSemester);
  }
  if (schoolLevel === 'SMP' || schoolLevel === 'SMK') {
    rombels = rombels.filter(r => r.schoolLevel === schoolLevel);
  }
  return {
    ok: true,
    total: rombels.length,
    rombels
  };
}

export async function testAndSummarySimdikConnection(wsStore, env, {
  overrideBaseUrl = '',
  overrideApiKey = '',
  fetchImpl = globalThis.fetch
} = {}) {
  const [stuRes, teaRes, romRes] = await Promise.all([
    requestSimdikEndpoint(wsStore, env, '/api/external/students?limit=500&page=1', { fetchImpl, overrideBaseUrl, overrideApiKey }),
    requestSimdikEndpoint(wsStore, env, '/api/external/teachers?limit=200', { fetchImpl, overrideBaseUrl, overrideApiKey }),
    requestSimdikEndpoint(wsStore, env, '/api/external/rombels', { fetchImpl, overrideBaseUrl, overrideApiKey })
  ]);

  const firstFailed = [stuRes, teaRes, romRes].find(r => !r.ok);
  if (firstFailed) {
    return {
      ok: false,
      status: firstFailed.status || 502,
      error: firstFailed.error || 'Gagal menguji koneksi SIMDIK Core API.'
    };
  }

  let allStudents = Array.isArray(stuRes.data?.students) ? [...stuRes.data.students] : [];
  const totalStudents = Number(stuRes.data?.meta?.total) || allStudents.length;
  const totalPages = Math.min(4, Number(stuRes.data?.meta?.totalPages) || 1);
  for (let p = 2; p <= totalPages; p += 1) {
    const next = await requestSimdikEndpoint(wsStore, env, `/api/external/students?limit=500&page=${p}`, { fetchImpl, overrideBaseUrl, overrideApiKey });
    if (next.ok && Array.isArray(next.data?.students)) {
      allStudents.push(...next.data.students);
    }
  }

  const activeStudents = allStudents.filter(s => s?.isActive).length;
  const activeSmpStudents = allStudents.filter(s => s?.isActive && String(s?.rombel?.schoolLevel || '').toUpperCase() === 'SMP').length;
  const activeSmkStudents = allStudents.filter(s => s?.isActive && String(s?.rombel?.schoolLevel || '').toUpperCase() === 'SMK').length;
  const teachers = Array.isArray(teaRes.data?.teachers) ? teaRes.data.teachers : [];
  const rombels = Array.isArray(romRes.data?.rombels) ? romRes.data.rombels : [];
  const activeRombels = rombels.filter(r => r?.isActiveSemester).length;

  return {
    ok: true,
    counts: {
      students: totalStudents,
      activeStudents,
      activeSmpStudents,
      activeSmkStudents,
      teachers: Number(teaRes.data?.meta?.total) || teachers.length,
      rombels: Number(romRes.data?.total) || rombels.length,
      activeRombels
    },
    teachers: teachers.map(normalizeSimdikTeacher),
    rombels: rombels.map(normalizeSimdikRombel)
  };
}

/**
 * Verifikasi Login SSO SIMDIK untuk Guru, Staf TU, dan Kepala Sekolah.
 * - Akun Siswa (STUDENT / SISWA) ditolak (403) agar tidak mengakses persuratan dinas.
 * - Akun baru dari SSO dipetakan secara aman (KEPSEK -> 'kepsek', selainnya -> 'tu')
 *   sehingga kendali Super Admin tetap eksklusif milik akun bawaan 'admin' kecuali dipromosikan oleh Super Admin.
 */
export async function authenticateViaSimdikSso(wsStore, env, { identifier = '', password = '' } = {}, fetchImpl = globalThis.fetch) {
  const cleanId = String(identifier || '').trim();
  if (!cleanId || !password) {
    return { ok: false, status: 400, error: 'Username/NIP/Email dan password wajib diisi.' };
  }

  const loginRes = await requestSimdikEndpoint(wsStore, env, '/api/external/auth/login', {
    method: 'POST',
    body: { identifier: cleanId, password },
    fetchImpl
  });

  if (!loginRes.ok) {
    return {
      ok: false,
      status: loginRes.status || 401,
      error: loginRes.error || 'Username atau password salah.'
    };
  }

  const payload = loginRes.data || {};
  const rawUser = payload.user || payload.teacher || payload.account || payload.data?.user || payload.data || payload;
  const rawRole = String(rawUser?.role || payload?.role || '').trim().toUpperCase();

  if (
    rawRole === 'STUDENT'
    || rawRole === 'SISWA'
    || rawRole === 'MURID'
    || rawRole === 'ORTU'
    || rawRole === 'PARENT'
    || (!rawRole && (rawUser?.nis || rawUser?.rombel) && !rawUser?.nip && !rawUser?.jabatan)
  ) {
    return {
      ok: false,
      status: 403,
      isStudentBlocked: true,
      error: 'Akun Siswa SIMDIK tidak diizinkan mengakses sistem persuratan dinas sekolah.'
    };
  }

  // Perkaya profil dari daftar guru SIMDIK jika tersedia (untuk mendapatkan gelar resmi, NIP, & unit tugas)
  let matchedTeacher = null;
  const teachersRes = await fetchSimdikTeachers(wsStore, env, { limit: 200 }, fetchImpl);
  if (teachersRes.ok && Array.isArray(teachersRes.teachers)) {
    const idLower = cleanId.toLowerCase();
    matchedTeacher = teachersRes.teachers.find(t =>
      (rawUser?.id && (t.userId === rawUser.id || t.id === rawUser.id))
      || (rawUser?.username && t.username.toLowerCase() === String(rawUser.username).toLowerCase())
      || (t.username && t.username.toLowerCase() === idLower)
      || (t.nip && t.nip === cleanId)
      || (t.email && t.email.toLowerCase() === idLower)
    ) || null;
  }

  const effectiveSimdikRole = matchedTeacher?.simdikRole || rawRole || 'GURU';
  const displayName = matchedTeacher?.name || String(rawUser?.name || rawUser?.displayName || cleanId).trim();
  const resolvedUsername = String(matchedTeacher?.username || rawUser?.username || rawUser?.email || cleanId)
    .trim()
    .toLowerCase();
  const unitHint = matchedTeacher?.unitHint || inferTeacherUnitHint({ name: displayName });

  // Pemetaan peran aman: KEPSEK -> 'kepsek', staf/guru/lainnya -> 'tu' (Super Admin tetap memegang kendali penuh promosi ke 'admin')
  const mappedRole = effectiveSimdikRole === 'KEPSEK' ? 'kepsek' : 'tu';
  const mappedUnitId = unitHint === 'smp' ? 'smp' : 'smk';

  const unitDefault = getDefaultSchoolProfileForUnit(mappedUnitId);
  const formattedDisplay = mappedRole === 'kepsek'
    ? `${displayName} (${unitDefault.principalTitle || 'Kepala Sekolah'})`
    : (matchedTeacher?.jabatan ? `${displayName} (${matchedTeacher.jabatan})` : displayName);

  return {
    ok: true,
    ssoProfile: {
      simdikUserId: String(matchedTeacher?.userId || rawUser?.id || ''),
      simdikTeacherId: String(matchedTeacher?.id || ''),
      username: resolvedUsername,
      simdikIdentifier: cleanId,
      displayName: formattedDisplay,
      rawName: displayName,
      nip: matchedTeacher?.nip || String(rawUser?.nip || '').trim(),
      email: matchedTeacher?.email || String(rawUser?.email || '').trim(),
      simdikRole: effectiveSimdikRole,
      mappedRole,
      mappedUnitId
    }
  };
}

/**
 * Probe diagnostik ringan non-PII untuk memastikan apakah endpoint GET dan POST
 * SIMDIK Core dapat ditembus langsung dari server runtime Netlify (atau terhalang WAF/Cloudflare).
 */
export async function probeSimdikRaw(wsStore, env, fetchImpl = globalThis.fetch) {
  const { publicStatus } = await getSimdikConfigSafe(wsStore, env);
  if (!publicStatus.configured) {
    return { configured: false, baseUrl: publicStatus.baseUrl };
  }
  const [romRes, authProbe] = await Promise.all([
    requestSimdikEndpoint(wsStore, env, '/api/external/rombels', { fetchImpl, timeoutMs: 10000 }),
    requestSimdikEndpoint(wsStore, env, '/api/external/auth/login', {
      method: 'POST',
      body: { identifier: '', password: '' },
      fetchImpl,
      timeoutMs: 10000
    })
  ]);
  const authReachedBackend = Boolean(
    authProbe.status === 400
    && authProbe.data
    && authProbe.data.ok === false
    && typeof authProbe.data.error === 'string'
  );
  return {
    configured: true,
    baseUrl: publicStatus.baseUrl,
    rombels: {
      ok: Boolean(romRes.ok),
      status: romRes.status,
      total: romRes.data?.total ?? null,
      error: romRes.ok ? '' : romRes.error,
      diagnostics: romRes.diagnostics || null
    },
    authLogin: {
      ok: authReachedBackend,
      status: authProbe.status,
      reachedBackend: authReachedBackend,
      error: authReachedBackend ? '' : authProbe.error,
      diagnostics: authProbe.diagnostics || null
    }
  };
}
