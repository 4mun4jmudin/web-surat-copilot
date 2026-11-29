/**
 * staffDirectory.js - Direktori Resmi Data Guru & Kepala Sekolah Yayasan Al-Hawari
 * Memuat daftar lengkap pendidik & pimpinan (SMP IT & SMK IT Al-Hawari),
 * normalisasi/persistensi direktori, serta pencocokan cerdas (partial name, panggilan, & typo)
 * agar AI Asisten dan seluruh modul persuratan otomatis mengenali guru yang dimaksud.
 */

export const DEFAULT_TEACHERS = Object.freeze([
  Object.freeze({
    id: 'guru-01',
    name: 'Dian Nurhamdani, S.Pd.',
    role: 'Kepala Sekolah SMK',
    unitHint: 'smk',
    aliases: ['Dian Nurhamdani', 'Pak Dian', 'Dian']
  }),
  Object.freeze({
    id: 'guru-02',
    name: 'Cecep Herlan, S.Pd',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Cecep Herlan', 'Pak Cecep', 'Cecep', 'Herlan']
  }),
  Object.freeze({
    id: 'guru-03',
    name: 'Tresna Anisya Amelia, SE',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Tresna Anisya Amelia', 'Tresna', 'Anisya', 'Amelia']
  }),
  Object.freeze({
    id: 'guru-04',
    name: 'M. Arkan Assidik, S.T',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Arkan Assidik', 'M Arkan', 'Arkan', 'Assidik']
  }),
  Object.freeze({
    id: 'guru-05',
    name: 'Neng Desy Lestary, S.Pd',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Neng Desy', 'Desy Lestary', 'Desy', 'Desi', 'Lestary']
  }),
  Object.freeze({
    id: 'guru-06',
    name: 'Tanti Nurkomalasari, S.Pd.',
    role: 'Guru',
    unitHint: 'smk',
    aliases: ['Tanti Nurkomalasari', 'Tanti', 'Nurkomalasari']
  }),
  Object.freeze({
    id: 'guru-07',
    name: 'Dini Puspita, S.Pd',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Dini Puspita', 'Bu Dini', 'Dini', 'Puspita']
  }),
  Object.freeze({
    id: 'guru-08',
    name: 'Yoga Yudistira, S.Pd',
    role: 'Guru',
    unitHint: 'smp',
    aliases: ['Yoga Yudistira', 'Yoga', 'Yudistira']
  }),
  Object.freeze({
    id: 'guru-09',
    name: 'Deri Sundara, S.Pd',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Deri Sundara', 'Deri', 'Sundara']
  }),
  Object.freeze({
    id: 'guru-10',
    name: 'Yayu Sriwahyuni, S.P.',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Yayu Sriwahyuni', 'Yayu', 'Sriwahyuni', 'Sri Wahyuni']
  }),
  Object.freeze({
    id: 'guru-11',
    name: 'Neng Ajeng Tiardini, S.Pd.',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Neng Ajeng', 'Ajeng Tiardini', 'Ajeng', 'Tiardini']
  }),
  Object.freeze({
    id: 'guru-12',
    name: 'Siti Laras Maemunah, S.Pd.',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Siti Laras Maemunah', 'Siti Laras', 'Laras', 'Maemunah']
  }),
  Object.freeze({
    id: 'guru-13',
    name: 'Dede Jaenudin, S.Pd.I',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Dede Jaenudin', 'Dede', 'Jaenudin', 'Zaenudin']
  }),
  Object.freeze({
    id: 'guru-14',
    name: 'Fahmi Al-Kalam',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Fahmi Al-Kalam', 'Fahmi', 'Alkalam', 'Al-Kalam']
  }),
  Object.freeze({
    id: 'guru-15',
    name: 'Ranran Rahayu, Amd',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Ranran Rahayu', 'Ranran', 'Rahayu']
  }),
  Object.freeze({
    id: 'guru-16',
    name: 'Risna Dwi Anggraeni, S.Pd.',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Risna Dwi Anggraeni', 'Risna', 'Anggraeni', 'Dwi Anggraeni']
  }),
  Object.freeze({
    id: 'guru-17',
    name: 'Mega Aprilianti, ST.',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Mega Aprilianti', 'Mega', 'Aprilianti']
  }),
  Object.freeze({
    id: 'guru-18',
    name: 'Ine Puput Purwanti',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Ine Puput Purwanti', 'Ine Puput', 'Ine', 'Puput', 'Purwanti']
  }),
  Object.freeze({
    id: 'guru-19',
    name: 'Taufik Dwi Setyo Ramadhan, S.Pd.',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Taufik Dwi Setyo Ramadhan', 'Taufik Ramadhan', 'Taufik', 'Setyo', 'Ramadhan']
  }),
  Object.freeze({
    id: 'guru-20',
    name: 'Yola Yuliyanti, S.Pd.',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Yola Yuliyanti', 'Yola', 'Yuliyanti', 'Yulianti']
  }),
  Object.freeze({
    id: 'guru-21',
    name: 'Asep Saepudin, S.Pd',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Asep Saepudin', 'Asep', 'Saepudin']
  }),
  Object.freeze({
    id: 'guru-22',
    name: 'Yangyang Budiman, S.Pd.',
    role: 'Kepala Sekolah SMP',
    unitHint: 'smp',
    aliases: ['Yangyang Budiman', 'Yangyang', 'Budiman']
  }),
  Object.freeze({
    id: 'guru-23',
    name: 'Amu Nazmudin, S.Kom',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Amu Nazmudin', 'Pak Amu', 'Amu', 'Nazmudin', 'Najmudin']
  }),
  Object.freeze({
    id: 'guru-24',
    name: 'Hendra Firmansyah, S.Pd.',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Hendra Firmansyah', 'Hendra', 'Firmansyah']
  }),
  Object.freeze({
    id: 'guru-25',
    name: 'Nadhif M Yusuf',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Nadhif M Yusuf', 'Nadhif', 'Nadif', 'Yusuf']
  }),
  Object.freeze({
    id: 'guru-26',
    name: 'Ratnasari, S.Sos',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Ratnasari', 'Ratna']
  }),
  Object.freeze({
    id: 'guru-27',
    name: 'Taofik Hidayat',
    role: 'Guru',
    unitHint: 'yayasan',
    aliases: ['Taofik Hidayat', 'Taofik', 'Hidayat']
  })
]);

const HONORIFIC_PREFIXES = new Set([
  'pak', 'bapak', 'bpk', 'pa', 'bu', 'ibu', 'ust', 'ustad', 'ustadz', 'ustaz', 'ustadzah',
  'kang', 'teh', 'teteh', 'mas', 'mbak', 'sdr', 'sdri', 'saudara', 'saudari',
  'guru', 'pegawai', 'kepsek', 'kepala', 'tu'
]);

const PERSON_CUE_WORDS = new Set([
  'pak', 'bapak', 'bpk', 'pa', 'bu', 'ibu', 'ust', 'ustad', 'ustadz', 'ustaz', 'ustadzah',
  'kang', 'teh', 'teteh', 'mas', 'mbak', 'sdr', 'sdri', 'untuk', 'kepada',
  'buat', 'buatkan', 'bikinkan', 'menugaskan', 'menunjuk', 'memerintahkan',
  'atas', 'nama', 'guru', 'pegawai', 'peserta', 'pendamping', 'wali', 'pembina',
  'ketua', 'koordinator', 'dengan', 'oleh', 'ditandatangani', 'ttd', 'yth'
]);

const NON_NAME_STOPWORDS = new Set([
  'yang', 'dan', 'atau', 'dengan', 'untuk', 'kepada', 'dari', 'pada', 'dalam',
  'oleh', 'atas', 'nama', 'surat', 'tugas', 'sppd', 'keterangan', 'undangan',
  'panggilan', 'pemberitahuan', 'permohonan', 'keputusan', 'dispensasi', 'berita',
  'acara', 'rekomendasi', 'pkl', 'prakerin', 'rapat', 'lomba', 'kegiatan', 'dinas',
  'sekolah', 'smk', 'smks', 'smp', 'smps', 'al', 'hawari', 'cibiuk', 'garut',
  'jawa', 'barat', 'buat', 'buatkan', 'bikin', 'bikinkan', 'tolong', 'mohon',
  'coba', 'apakah', 'ada', 'guru', 'bernama', 'kamu', 'kami', 'kalian', 'mereka',
  'kita', 'anda', 'saya', 'aku', 'dia', 'ini', 'itu', 'hari', 'besok', 'lusa',
  'kemarin', 'sekarang', 'tanggal', 'bulan', 'tahun', 'nomor', 'perihal', 'hal',
  'sifat', 'penting', 'biasa', 'tempat', 'lokasi', 'tujuan', 'maksud', 'siswa',
  'kelas', 'walas', 'jabatan', 'nip', 'nuptk', 'kepala', 'kepsek', 'yayasan',
  'usia', 'anak', 'pagi', 'siang', 'sore', 'malam', 'file', 'dokumen', 'pdf',
  'word', 'pro', 'lembar', 'kerja', 'kanvas', 'cek', 'daftar', 'data', 'ubah',
  'ganti', 'edit', 'perbaiki', 'tambah', 'tambahkan', 'hapus', 'revisi', 'bukan',
  'ya', 'di', 'ke', 'se', 'dr', 'st', 'ket', 'und', 'pgl', 'kep', 'tu', 'it',
  'aktif', 'baik', 'resmi', 'baru', 'lama', 'satu', 'dua', 'tiga', 'empat', 'lima'
]);

const DEGREE_SUFFIX_RE = /,?\s*(?:S\.?\s*Pd\.?\s*I?|S\.?\s*Kom\.?|S\.?\s*T\.?|S\.?\s*E\.?|S\.?\s*P\.?|S\.?\s*Sos\.?|S\.?\s*Ag\.?|S\.?\s*Si\.?|A\.?\s*Md\.?|M\.?\s*Pd\.?|M\.?\s*T\.?|M\.?\s*Si\.?)\.?$/gi;

export function stripAcademicTitles(fullName = '') {
  let s = String(fullName || '').replace(/\s+/g, ' ').trim();
  if (!s) return '';
  // Lepas bagian setelah koma jika berupa gelar akademik
  const commaIdx = s.indexOf(',');
  if (commaIdx > 0) {
    s = s.slice(0, commaIdx).trim();
  }
  s = s.replace(DEGREE_SUFFIX_RE, '').trim();
  return s.replace(/,+$/, '').trim();
}

function cleanToken(tok = '') {
  return String(tok || '')
    .toLowerCase()
    .replace(/^[^a-z0-9]+|[^a-z0-9]+$/g, '')
    .trim();
}

function foldIndoSpelling(s = '') {
  return String(s || '')
    .toLowerCase()
    .replace(/oe/g, 'u')
    .replace(/dj/g, 'j')
    .replace(/tj/g, 'c')
    .replace(/ph/g, 'f')
    .replace(/dh/g, 'd')
    .replace(/th/g, 't')
    .replace(/kh/g, 'k')
    .replace(/sh/g, 's')
    .replace(/z/g, 'j')
    .replace(/([a-z])\1+/g, '$1')
    .replace(/y/g, 'i');
}

function damerauDistance(a = '', b = '') {
  const m = a.length;
  const n = b.length;
  if (m === 0) return n;
  if (n === 0) return m;
  const dp = Array.from({ length: m + 1 }, () => new Array(n + 1).fill(0));
  for (let i = 0; i <= m; i++) dp[i][0] = i;
  for (let j = 0; j <= n; j++) dp[0][j] = j;
  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      dp[i][j] = Math.min(dp[i - 1][j] + 1, dp[i][j - 1] + 1, dp[i - 1][j - 1] + cost);
      if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) {
        dp[i][j] = Math.min(dp[i][j], dp[i - 2][j - 2] + cost);
      }
    }
  }
  return dp[m][n];
}

export function normalizeTeacherRecord(entry = {}, idx = 0) {
  if (!entry || typeof entry !== 'object') return null;
  const name = String(entry.name || entry.nama || '').replace(/\s+/g, ' ').trim();
  if (!name) return null;
  const baseName = stripAcademicTitles(name);
  const role = String(entry.role || entry.jabatan || 'Guru').replace(/\s+/g, ' ').trim() || 'Guru';
  const unitHint = /^(smk|smp|yayasan)$/i.test(String(entry.unitHint || ''))
    ? String(entry.unitHint).toLowerCase()
    : 'yayasan';
  const nip = String(entry.nip || '').trim();

  const autoAliases = [baseName];
  const baseWords = baseName.split(/\s+/).filter(w => cleanToken(w).length >= 3);
  baseWords.forEach(w => {
    if (!autoAliases.includes(w)) autoAliases.push(w);
  });
  const rawAliases = Array.isArray(entry.aliases) ? entry.aliases : [];
  const aliases = Array.from(new Set([...rawAliases, ...autoAliases].map(a => String(a || '').trim()).filter(Boolean)));

  return {
    id: String(entry.id || `guru-${String(idx + 1).padStart(2, '0')}`),
    name,
    baseName,
    role,
    unitHint,
    ...(nip ? { nip } : {}),
    aliases
  };
}

export function normalizeStaffDirectory(list = []) {
  const arr = Array.isArray(list) ? list : [];
  const seenBase = new Set();
  const out = [];
  for (let i = 0; i < arr.length; i++) {
    const rec = normalizeTeacherRecord(arr[i], i);
    if (!rec) continue;
    const key = rec.baseName.toLowerCase();
    if (seenBase.has(key)) continue;
    seenBase.add(key);
    out.push(rec);
  }
  return out;
}

export function mergeStaffDirectoryWithDefaults(savedList = null, defaults = DEFAULT_TEACHERS) {
  const cleanDefaults = normalizeStaffDirectory(defaults);
  if (!Array.isArray(savedList) || savedList.length === 0) {
    return cleanDefaults;
  }
  const normalizedSaved = normalizeStaffDirectory(savedList);
  if (normalizedSaved.length === 0) return cleanDefaults;
  const byBase = new Map();
  cleanDefaults.forEach(t => byBase.set(t.baseName.toLowerCase(), t));
  normalizedSaved.forEach(t => byBase.set(t.baseName.toLowerCase(), t));
  return Array.from(byBase.values());
}

function buildTeacherSearchMeta(teacher) {
  const baseLower = teacher.baseName.toLowerCase();
  const nameTokens = baseLower
    .split(/[\s\-]+/)
    .map(cleanToken)
    .filter(w => w.length >= 2);
  const strongTokens = nameTokens.filter(w => w.length >= 3 && !['neng', 'siti', 'dwi'].includes(w));
  const aliasPhrases = [
    baseLower,
    ...(Array.isArray(teacher.aliases) ? teacher.aliases : []).map(a => String(a || '').toLowerCase().trim())
  ].filter(Boolean);
  return {
    teacher,
    baseLower,
    nameTokens,
    strongTokens,
    aliasPhrases: Array.from(new Set(aliasPhrases))
  };
}

function scoreSingleTokenAgainstTeacherToken(tokLower, tTokLower) {
  if (!tokLower || !tTokLower) return 0;
  if (tokLower === tTokLower) return 1.0;

  // Token <= 3 huruf hanya boleh exact match (mencegah "amu" salah cocok dgn "kamu"/"aku" atau "yang" dgn "yangyang")
  if (tokLower.length <= 3 || tTokLower.length <= 3) {
    return 0;
  }

  const fTok = foldIndoSpelling(tokLower);
  const fTarget = foldIndoSpelling(tTokLower);
  if (fTok === fTarget) {
    // Jika beda vokal inti seperti taufik (au) vs taofik (ao), fTok='taufik' !== 'taofik' sehingga tidak bentrok!
    return 0.93;
  }

  // Prefix match untuk nama panggilan terpotong (min 4 huruf, rasio >= 0.55) e.g. "hiday" -> "hidayat" atau "ratna" -> "ratnasari"
  if (tokLower.length >= 4 && tTokLower.startsWith(tokLower) && tokLower.length / tTokLower.length >= 0.5) {
    return 0.86;
  }

  // Fuzzy Damerau-Levenshtein untuk typo pengguna (mis. "taupik"~"taufik", "arsidik"~"assidik", "hendar"~"hendra")
  const maxLen = Math.max(tokLower.length, tTokLower.length);
  const minLen = Math.min(tokLower.length, tTokLower.length);
  if (minLen < 4 || maxLen - minLen > 2) return 0;

  const rawDist = damerauDistance(tokLower, tTokLower);
  const foldDist = damerauDistance(fTok, fTarget);
  const bestDist = Math.min(rawDist, foldDist);
  const maxAllowed = maxLen <= 5 ? 1 : maxLen <= 9 ? 2 : 3;
  if (bestDist <= maxAllowed) {
    // Penalti ringan kalau typo vokal depan berbeda jauh
    const penalty = rawDist > foldDist ? 0.04 : 0;
    return Math.max(0.66, 0.9 - bestDist * 0.1 - penalty);
  }
  return 0;
}

function tokenizeTextWithPositions(text = '') {
  const rawStr = String(text || '');
  const tokens = [];
  const re = /[A-Za-zÀ-ÖØ-öø-ÿ0-9]+(?:-[A-Za-zÀ-ÖØ-öø-ÿ0-9]+)*/g;
  let m;
  while ((m = re.exec(rawStr)) !== null) {
    const raw = m[0];
    const lower = raw.toLowerCase();
    tokens.push({
      raw,
      lower,
      start: m.index,
      end: m.index + raw.length,
      isCapitalized: /^[A-Z]/.test(raw)
    });
  }
  return tokens;
}

function isFalsePositiveSingleWordContext(tokens, idx) {
  const tok = tokens[idx];
  const prev = idx > 0 ? tokens[idx - 1].lower : '';
  const prev2 = idx > 1 ? tokens[idx - 2].lower : '';
  const next = idx + 1 < tokens.length ? tokens[idx + 1].lower : '';

  if (tok.lower === 'dini') {
    if (prev === 'usia' || prev === 'pagi' || prev === 'anak' || next === 'hari') return true;
  }
  if (tok.lower === 'mega') {
    if (['byte', 'bytes', 'pixel', 'proyek', 'industri', 'bintang'].includes(next)) return true;
  }
  if (tok.lower === 'ratna') {
    if (next === 'sari' || prev === 'bunga') {
      // "ratna sari" justru nama lengkap Ratnasari! Hanya tolak bila konteks bukan nama
      return false;
    }
  }
  if (tok.lower === 'budiman') {
    if (['anak', 'orang', 'siswa', 'insan', 'berbudi'].includes(prev) && !tok.isCapitalized) return true;
  }
  if (tok.lower === 'rahayu') {
    if (prev === 'selamat' || prev2 === 'raha') return true;
  }
  return false;
}

/**
 * Mencocokkan nama guru dari teks bebas pengguna (mendukung nama panggilan, nama tengah/belakang,
 * awalan Pak/Bu/Ust/Kang/Teh, tanpa gelar, serta typo ringan) terhadap seluruh data guru sekolah.
 */
export function matchTeachersInText(text = '', staffList = DEFAULT_TEACHERS, { includeAmbiguous = true } = {}) {
  const rawText = String(text || '').trim();
  if (!rawText) {
    return {
      matches: [],
      subjectMatches: [],
      signatoryMatches: [],
      ambiguousGroups: [],
      normalizedList: normalizeStaffDirectory(staffList)
    };
  }

  const normalizedList = normalizeStaffDirectory(staffList.length ? staffList : DEFAULT_TEACHERS);
  const metas = normalizedList.map(buildTeacherSearchMeta);
  const tokens = tokenizeTextWithPositions(rawText);

  // Map: teacher.id -> best hit info
  const bestHits = new Map();
  // Kumpulkan juga semua kandidat token tunggal/frasa untuk mendeteksi ambiguitas (mis. "bu neng" -> Neng Desy vs Neng Ajeng)
  const mentionClusters = [];

  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i];
    if (NON_NAME_STOPWORDS.has(tok.lower) || HONORIFIC_PREFIXES.has(tok.lower)) continue;
    if (isFalsePositiveSingleWordContext(tokens, i)) continue;

    // Cek konteks cue di 1-3 token sebelumnya (e.g., "untuk pak", "atas nama", "ditandatangani oleh")
    const prevSlice = tokens.slice(Math.max(0, i - 3), i).map(t => t.lower);
    const hasHonorificBefore = prevSlice.some(w => HONORIFIC_PREFIXES.has(w));
    const hasPersonCue = hasHonorificBefore || prevSlice.some(w => PERSON_CUE_WORDS.has(w));
    const isSignatoryCtx = prevSlice.some(w => /^(ditandatangani|penandatangan|ttd|kepsek|mengetahui)$/i.test(w))
      || tokens.slice(Math.max(0, i - 5), i).some(w => /^(ditandatangani|penandatangan)$/i.test(w));

    // Bentuk kandidat frasa 1..3 kata dimulai dari indeks i
    const candidatesScored = [];

    for (const meta of metas) {
      let bestTeacherScore = 0;
      let matchedLen = 1;
      let matchedText = tok.raw;

      // Uji multi-token (3 kata, lalu 2 kata)
      for (const spanLen of [3, 2]) {
        if (i + spanLen > tokens.length) continue;
        const spanTokens = tokens.slice(i, i + spanLen).filter(t => !HONORIFIC_PREFIXES.has(t.lower));
        if (spanTokens.length < 2) continue;

        let tokenHitCount = 0;
        let spanScoreSum = 0;
        const usedTargetIdx = new Set();
        for (const st of spanTokens) {
          let localBest = 0;
          let localIdx = -1;
          meta.nameTokens.forEach((tt, idxT) => {
            if (usedTargetIdx.has(idxT)) return;
            const sc = scoreSingleTokenAgainstTeacherToken(st.lower, tt);
            if (sc > localBest) {
              localBest = sc;
              localIdx = idxT;
            }
          });
          // Cek juga nama gabungan tanpa spasi mis. "ratna sari" vs "ratnasari"
          if (localBest < 0.8 && spanTokens.length === 2) {
            const joinedTwo = spanTokens.map(x => x.lower).join('');
            const joinedTarget = meta.nameTokens.join('');
            if (joinedTarget.includes(joinedTwo) && joinedTwo.length >= 6) {
              localBest = 0.94;
            }
          }
          if (localBest >= 0.72) {
            tokenHitCount++;
            spanScoreSum += localBest;
            if (localIdx >= 0) usedTargetIdx.add(localIdx);
          }
        }

        if (tokenHitCount >= 2) {
          const avg = spanScoreSum / spanTokens.length;
          const totalScore = Math.min(1.0, avg * 0.95 + (tokenHitCount >= 3 ? 0.05 : 0.03));
          if (totalScore > bestTeacherScore) {
            bestTeacherScore = totalScore;
            matchedLen = spanLen;
            matchedText = rawText.slice(tokens[i].start, tokens[i + spanLen - 1].end);
          }
        }
      }

      // Uji single-token jika belum ketemu multi-token kuat
      if (bestTeacherScore < 0.9) {
        let singleBest = 0;
        for (const tt of meta.nameTokens) {
          const sc = scoreSingleTokenAgainstTeacherToken(tok.lower, tt);
          if (sc > singleBest) singleBest = sc;
        }
        // Cegah false-positive saat satu kata fuzzily cocok padahal tepat di sebelahnya ada nama belakang orang lain (mis. "Rina Marlina" bukan "Risna Dwi Anggraeni")
        if (singleBest >= 0.72 && singleBest < 1.0) {
          const prevTok = i > 0 ? tokens[i - 1] : null;
          const nextTok = i + 1 < tokens.length ? tokens[i + 1] : null;
          const adjacentOtherSurname = [prevTok, nextTok].some(adj =>
            adj
            && adj.isCapitalized
            && !NON_NAME_STOPWORDS.has(adj.lower)
            && !HONORIFIC_PREFIXES.has(adj.lower)
            && !['sppd', 'lks', 'mgmp', 'mkks', 'osis', 'mpls', 'ldks', 'bandung', 'jakarta', 'tangerang'].includes(adj.lower)
            && !meta.nameTokens.some(tt => scoreSingleTokenAgainstTeacherToken(adj.lower, tt) >= 0.65)
          );
          if (adjacentOtherSurname) {
            singleBest = 0;
          }
        }
        if (singleBest >= 0.72) {
          // Penalti untuk token non-unik seperti "neng", "dwi" bila disebut sendirian tanpa kata kedua
          const isSharedToken = ['neng', 'dwi', 's'].includes(tok.lower);
          const adjusted = isSharedToken
            ? Math.min(0.68, singleBest - 0.25)
            : singleBest - (hasPersonCue ? 0 : 0.04);
          if (adjusted > bestTeacherScore) {
            bestTeacherScore = Math.max(0.55, adjusted);
            matchedLen = 1;
            matchedText = tok.raw;
          }
        }
      }

      if (bestTeacherScore >= 0.64) {
        candidatesScored.push({
          teacher: meta.teacher,
          score: Number(bestTeacherScore.toFixed(3)),
          matchedLen,
          matchedText,
          startToken: i,
          endToken: i + matchedLen - 1,
          hasHonorificBefore,
          hasPersonCue,
          isSignatoryCtx
        });
      }
    }

    if (candidatesScored.length > 0) {
      candidatesScored.sort((a, b) => b.score - a.score || b.matchedLen - a.matchedLen);
      const top = candidatesScored[0];
      const runnerUp = candidatesScored[1];
      const isAmbiguousCluster = Boolean(
        runnerUp &&
        (top.score - runnerUp.score) <= 0.06 &&
        top.matchedLen === 1 &&
        runnerUp.matchedLen === 1
      );

      if (isAmbiguousCluster) {
        if (includeAmbiguous) {
          mentionClusters.push({
            mention: tok.raw,
            candidates: candidatesScored.filter(c => top.score - c.score <= 0.08).map(c => c.teacher)
          });
        }
      } else if (top.score >= 0.72 || (top.score >= 0.66 && hasPersonCue)) {
        // Hindari mencocokkan token tengah/belakang dari frasa yang barusan sudah diambil oleh multi-token span
        const prevHit = bestHits.get(top.teacher.id);
        const rawMentionWithPrefix = hasHonorificBefore && i > 0
          ? rawText.slice(tokens[i - 1].start, tokens[i + top.matchedLen - 1].end)
          : top.matchedText;
        const hitPayload = {
          teacher: top.teacher,
          score: top.score,
          matchedText: rawMentionWithPrefix,
          coreMatchedText: top.matchedText,
          matchedLen: top.matchedLen,
          startPos: tokens[top.startToken].start,
          endPos: tokens[top.endToken].end,
          isSignatory: isSignatoryCtx,
          firstAppearance: prevHit ? Math.min(prevHit.firstAppearance, tokens[top.startToken].start) : tokens[top.startToken].start
        };
        if (!prevHit || top.score > prevHit.score || top.matchedLen > prevHit.matchedLen) {
          bestHits.set(top.teacher.id, hitPayload);
        }
        if (top.matchedLen > 1) {
          i += top.matchedLen - 1;
        }
      }
    }
  }

  const matches = Array.from(bestHits.values()).sort((a, b) => a.firstAppearance - b.firstAppearance);
  const subjectMatches = matches.filter(m => !m.isSignatory);
  const signatoryMatches = matches.filter(m => m.isSignatory);

  // Bersihkan ambiguousGroups yang kandidatnya sudah resolved secara eksplisit di kalimat yang sama
  const resolvedIds = new Set(matches.map(m => m.teacher.id));
  const ambiguousGroups = [];
  const seenAmbigMention = new Set();
  for (const grp of mentionClusters) {
    if (grp.candidates.some(c => resolvedIds.has(c.id))) continue;
    const mKey = grp.mention.toLowerCase();
    if (seenAmbigMention.has(mKey)) continue;
    seenAmbigMention.add(mKey);
    ambiguousGroups.push(grp);
  }

  return {
    matches,
    subjectMatches,
    signatoryMatches,
    ambiguousGroups,
    normalizedList
  };
}

export function resolveSingleTeacherMention(mention = '', staffList = DEFAULT_TEACHERS) {
  const res = matchTeachersInText(mention, staffList, { includeAmbiguous: false });
  return res.matches[0]?.teacher || null;
}

/**
 * Mengganti penyebutan singkat/panggilan guru di dalam teks hasil AI (mis. "Pak Cecep" atau "Cecep")
 * dengan nama lengkap beserta gelar resmi tanpa menggandakan marga/gelar jika sudah lengkap.
 */
function upgradeShortTeacherMentionInText(text = '', matchInfo = null, { allowBareShort = false } = {}) {
  const raw = String(text ?? '');
  if (!raw || !matchInfo?.teacher?.name) return raw;
  const teacher = matchInfo.teacher;
  const fullName = teacher.name;
  const baseName = teacher.baseName || stripAcademicTitles(fullName);

  // Lindungi nama lengkap+gelar resmi yang sudah benar dengan token sementara agar idempoten saat guardrail dipanggil ulang
  const escapedFull = fullName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const escapedBase = baseName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const prefixAlt = '(?:Bapak|Pak|Bpk\\.?|Pa|Ibu|Bu|Ustadz|Ustaz|Ust\\.?|Kang|Teh|Teteh|Mas|Mbak|Sdr\\.?|Sdri\\.?)';
  const SENTINEL = '\uE000TEACHER_OK\uE001';
  const existingFullRe = new RegExp(`(?:${prefixAlt}\\s+)?${escapedFull}`, 'gi');
  let out = raw.replace(existingFullRe, SENTINEL);

  // Jika nama dasar lengkap muncul tanpa gelar, sempurnakan gelarnya sekaligus lindungi
  const fullBaseNoDegreeRe = new RegExp(
    `(?:${prefixAlt}\\s+)?\\b${escapedBase}\\b(?![,\\s]*(?:S\\.|M\\.|A\\.Md|ST|SE|SP|Amd))`,
    'gi'
  );
  out = out.replace(fullBaseNoDegreeRe, SENTINEL);

  const candidateFrags = Array.from(new Set([
    matchInfo.coreMatchedText,
    ...(teacher.aliases || [])
  ]))
    .map(s => String(s || '').trim())
    .filter(s => s.length >= 3 && s.toLowerCase() !== baseName.toLowerCase() && !HONORIFIC_PREFIXES.has(s.toLowerCase()))
    .sort((a, b) => b.length - a.length);

  if (candidateFrags.length > 0) {
    // Susun SATU pola gabungan (longest-first) agar replace berjalan 1 kali left-to-right tanpa menggandakan hasil replacement
    const partPatterns = candidateFrags.map(frag => {
      const wordsInFrag = frag.split(/\s+/).filter(Boolean);
      const escFrag = frag.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const requirePrefix = !allowBareShort && wordsInFrag.length === 1 && frag.length <= 4;
      return requirePrefix
        ? `${prefixAlt}\\s+\\b${escFrag}\\b`
        : `(?:${prefixAlt}\\s+)?\\b${escFrag}\\b`;
    });
    const combinedRe = new RegExp(`(?:${partPatterns.join('|')})`, 'gi');
    out = out.replace(combinedRe, fullName);
  }

  return out.split(SENTINEL).join(fullName);
}

function walkAndUpgradeDraftValue(val, matches, { skipKey = '', currentKey = '', inStructured = false } = {}) {
  if (!matches || matches.length === 0) return val;
  if (typeof val === 'string') {
    let updated = val;
    const allowBare = inStructured || ['nama', 'name', 'value', 'tujuan', 'cells'].includes(currentKey);
    for (const m of matches) {
      updated = upgradeShortTeacherMentionInText(updated, m, { allowBareShort: allowBare });
    }
    return updated;
  }
  if (Array.isArray(val)) {
    return val.map(item => walkAndUpgradeDraftValue(item, matches, { skipKey, currentKey, inStructured }));
  }
  if (val && typeof val === 'object') {
    const nextStructured = inStructured || val.type === 'table' || val.type === 'identityTable';
    const out = {};
    for (const [k, v] of Object.entries(val)) {
      if (skipKey && k === skipKey) {
        out[k] = v;
      } else {
        out[k] = walkAndUpgradeDraftValue(v, matches, {
          skipKey,
          currentKey: k,
          inStructured: nextStructured || k === 'assignees' || k === 'rows' || k === 'cells' || k === 'formData'
        });
      }
    }
    return out;
  }
  return val;
}

/**
 * Guardrail pasca-generasi AI: memastikan nama guru yang disebut user secara parsial/panggilan/typo
 * benar-benar masuk ke isi surat/tabel/editPlan dalam bentuk nama lengkap resmi + gelar,
 * serta tercatat di checklist konfirmasi AI.
 */
export function applyStaffMatchesToAiResult(aiResult = {}, {
  userMessage = '',
  staffDirectory = DEFAULT_TEACHERS
} = {}) {
  if (!aiResult || typeof aiResult !== 'object') return aiResult;
  const detection = matchTeachersInText(userMessage, staffDirectory);
  const subjectOrAll = detection.subjectMatches.length > 0 ? detection.subjectMatches : detection.matches;

  const detectedTeachers = subjectOrAll.map(m => ({
    id: m.teacher.id,
    name: m.teacher.name,
    role: m.teacher.role,
    matchedFrom: m.matchedText,
    score: m.score
  }));

  if (subjectOrAll.length === 0) {
    return {
      ...aiResult,
      matchedTeachers: []
    };
  }

  let nextDraft = aiResult.letterDraft;
  if (nextDraft && typeof nextDraft === 'object') {
    nextDraft = walkAndUpgradeDraftValue(nextDraft, subjectOrAll, { skipKey: 'signer' });
  }

  let nextEditPlan = aiResult.editPlan;
  if (nextEditPlan && typeof nextEditPlan === 'object' && Array.isArray(nextEditPlan.patches)) {
    nextEditPlan = {
      ...nextEditPlan,
      patches: walkAndUpgradeDraftValue(nextEditPlan.patches, subjectOrAll, { inStructured: true })
    };
  }

  // Upgrade penyebutan nama guru di checklist/reply jika perlu atau tambahkan item pengecekan data guru
  const baseChecklist = Array.isArray(aiResult.checklist) ? [...aiResult.checklist] : [];
  const namesSummary = detectedTeachers.map(t => `${t.name} (${t.role})`).join(', ');
  const alreadyMentionsVerified = baseChecklist.some(item =>
    detectedTeachers.every(t => String(item || '').toLowerCase().includes(t.name.split(',')[0].toLowerCase()))
  );
  if (!alreadyMentionsVerified && (aiResult.intent === 'create_letter' || aiResult.intent === 'edit_letter' || aiResult.intent === 'chat')) {
    baseChecklist.unshift(`Data guru terverifikasi otomatis: ${namesSummary}`);
  }

  return {
    ...aiResult,
    letterDraft: nextDraft,
    editPlan: nextEditPlan,
    checklist: baseChecklist.slice(0, 6),
    matchedTeachers: detectedTeachers
  };
}

/**
 * Membangun ringkasan direktori guru dan hasil deteksi cerdas dari pesan pengguna untuk diinjeksikan ke prompt AI.
 */
export function formatStaffDirectoryForPrompt({
  staffDirectory = DEFAULT_TEACHERS,
  userMessage = ''
} = {}) {
  const normalized = normalizeStaffDirectory(staffDirectory && staffDirectory.length ? staffDirectory : DEFAULT_TEACHERS);
  const detection = userMessage ? matchTeachersInText(userMessage, normalized) : {
    matches: [],
    subjectMatches: [],
    signatoryMatches: [],
    ambiguousGroups: []
  };

  const lines = normalized.map((t, idx) => `${idx + 1}. ${t.name}${t.nip ? ` (NIP: ${t.nip})` : ''} — ${t.role}`);
  const matchHints = [];
  if (detection.matches.length > 0) {
    detection.matches.forEach(m => {
      const roleTag = m.isSignatory ? 'Penanda tangan' : 'Guru subjek/penerima surat';
      matchHints.push(`- Sebutan "${m.matchedText}" pada pesan pengguna merujuk ke: "${m.teacher.name}" (${m.teacher.role}, peran: ${roleTag}).`);
    });
  }
  if (detection.ambiguousGroups.length > 0) {
    detection.ambiguousGroups.forEach(g => {
      matchHints.push(`- Sebutan "${g.mention}" memiliki beberapa kemungkinan di daftar guru: ${g.candidates.map(c => `"${c.name}"`).join(' atau ')}. Pastikan sebutkan pilihan lengkapnya bila perlu klarifikasi atau pilih yang sesuai konteks.`);
    });
  }

  return `
DAFTAR RESMI GURU & PENDIDIK SEKOLAH (Total ${normalized.length} orang — Yayasan Al-Hawari):
${lines.join('\n')}
${matchHints.length > 0 ? `\nDETEKSI OTOMATIS NAMA GURU DARI PESAN PENGGUNA:\n${matchHints.join('\n')}` : ''}

ATURAN CERDAS PENGECEKAN & PENULISAN DATA GURU:
- Jika pengguna menyebut nama panggilan, satu kata nama depan/tengah/belakang, tanpa gelar, atau terdapat salah ketik ringan (mis. "pak cecep", "pa arkan", "bu yola", "kang taofik", "taufik", "nadip", "bu desy"), WAJIB cocokkan terhadap DAFTAR RESMI GURU di atas dan gunakan NAMA LENGKAP BESERTA GELARNYA (mis. "Cecep Herlan, S.Pd", "M. Arkan Assidik, S.T", "Taofik Hidayat").
- Saat pengguna meminta pengecekan atau pembuatan surat atas nama guru tertentu, sebutkan secara eksplisit nama guru resmi yang berhasil terdeteksi/terverifikasi di dalam "reply" atau "checklist", lalu masukkan nama lengkap + gelar tersebut ke dalam tabel / identitas / isi surat (JANGAN mengganti Kepala Sekolah penanda tangan kecuali guru yang dimaksud memang menjabat Kepala Sekolah penanda tangan).
`.trim();
}
