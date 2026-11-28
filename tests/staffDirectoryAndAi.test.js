import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  DEFAULT_TEACHERS,
  matchTeachersInText,
  resolveSingleTeacherMention,
  applyStaffMatchesToAiResult,
  formatStaffDirectoryForPrompt
} from '../js/letters/staffDirectory.js';
import { store } from '../js/state.js';
import { buildChatCopilotUserPrompt, normalizeAiChatResponse } from '../js/ai/chatEngine.js';
import { callAiChatTurn } from '../js/ai/client.js';
import { extractDocumentMetadata } from '../js/letters/smartNaming.js';
import { resolveSchoolProfileForUnit } from '../js/letters/schoolProfile.js';

test('Data Guru (nama_guru.md): Memuat seluruh 27 pendidik lengkap ke store & profil unit', () => {
  assert.equal(DEFAULT_TEACHERS.length, 27);
  const staff = store.getStaffDirectory();
  assert.equal(staff.length, 27);

  const expectedNames = [
    'Dian Nurhamdani, S.Pd.',
    'Cecep Herlan, S.Pd',
    'Tresna Anisya Amelia, SE',
    'M. Arkan Assidik, S.T',
    'Neng Desy Lestary, S.Pd',
    'Tanti Nurkomalasari, S.Pd.',
    'Dini Puspita, S.Pd',
    'Yoga Yudistira, S.Pd',
    'Deri Sundara, S.Pd',
    'Yayu Sriwahyuni, S.P.',
    'Neng Ajeng Tiardini, S.Pd.',
    'Siti Laras Maemunah, S.Pd.',
    'Dede Jaenudin, S.Pd.I',
    'Fahmi Al-Kalam',
    'Ranran Rahayu, Amd',
    'Risna Dwi Anggraeni, S.Pd.',
    'Mega Aprilianti, ST.',
    'Ine Puput Purwanti',
    'Taufik Dwi Setyo Ramadhan, S.Pd.',
    'Yola Yuliyanti, S.Pd.',
    'Asep Saepudin, S.Pd',
    'Yangyang Budiman, S.Pd.',
    'Amu Nazmudin, S.Kom',
    'Hendra Firmansyah, S.Pd.',
    'Nadhif M Yusuf',
    'Ratnasari, S.Sos',
    'Taofik Hidayat'
  ];

  const storedSet = new Set(staff.map(t => t.name));
  for (const nm of expectedNames) {
    assert.ok(storedSet.has(nm), `Guru "${nm}" wajib ada di data sekolah`);
  }
});

test('Smart Teacher Matcher: Mengenali panggilan, potongan nama, sapaan, typo ringan, dan bebas false-positive', () => {
  // 1. Sapaan + potongan nama depan/belakang
  assert.equal(resolveSingleTeacherMention('buatkan surat tugas untuk pak cecep ke bandung')?.name, 'Cecep Herlan, S.Pd');
  assert.equal(resolveSingleTeacherMention('surat keterangan mengajar atas nama bu yola')?.name, 'Yola Yuliyanti, S.Pd.');
  assert.equal(resolveSingleTeacherMention('tolong buat surat tugas pa arkan dan bu hendra')?.name, 'M. Arkan Assidik, S.T');
  assert.equal(resolveSingleTeacherMention('atas nama pak amu')?.name, 'Amu Nazmudin, S.Kom');
  assert.equal(resolveSingleTeacherMention('bu ine puput')?.name, 'Ine Puput Purwanti');
  assert.equal(resolveSingleTeacherMention('bu ratna')?.name, 'Ratnasari, S.Sos');
  assert.equal(resolveSingleTeacherMention('ust dede jaenudin')?.name, 'Dede Jaenudin, S.Pd.I');
  assert.equal(resolveSingleTeacherMention('kang fahmi')?.name, 'Fahmi Al-Kalam');

  // 2. Disambiguasi Taufik vs Taofik (nama mirip di daftar yang sama)
  assert.equal(resolveSingleTeacherMention('buatin surat tugas pak taufik')?.name, 'Taufik Dwi Setyo Ramadhan, S.Pd.');
  assert.equal(resolveSingleTeacherMention('buatin surat tugas taofik hidayat')?.name, 'Taofik Hidayat');
  assert.equal(resolveSingleTeacherMention('atas nama hidayat')?.name, 'Taofik Hidayat');
  assert.equal(resolveSingleTeacherMention('surat untuk ramadhan')?.name, 'Taufik Dwi Setyo Ramadhan, S.Pd.');

  // 3. Typo ringan
  assert.equal(resolveSingleTeacherMention('surat tugas untuk pa nadip ke garut')?.name, 'Nadhif M Yusuf');
  assert.equal(resolveSingleTeacherMention('surat untuk arkan asidik')?.name, 'M. Arkan Assidik, S.T');
  assert.equal(resolveSingleTeacherMention('buatin surat untuk pak hendar firmansyah')?.name, 'Hendra Firmansyah, S.Pd.');

  // 4. Multi-guru dalam satu kalimat sekaligus deteksi ambiguitas
  const multi = matchTeachersInText('buatkan SPPD untuk bu desy dan bu ajeng ditandatangani pak dian');
  assert.deepEqual(
    multi.subjectMatches.map(m => m.teacher.name),
    ['Neng Desy Lestary, S.Pd', 'Neng Ajeng Tiardini, S.Pd.']
  );
  assert.deepEqual(multi.signatoryMatches.map(m => m.teacher.name), ['Dian Nurhamdani, S.Pd.']);

  const ambig = matchTeachersInText('buatin surat tugas untuk bu neng');
  assert.equal(ambig.ambiguousGroups.length, 1);
  assert.equal(ambig.ambiguousGroups[0].candidates.length, 2);

  // 5. Tidak salah mendeteksi kata umum Bahasa Indonesia ("kamu", "usia dini") sebagai guru ("Amu", "Dini")
  const falseCheck = matchTeachersInText('apakah kamu bisa buat surat anak usia dini hari ini?');
  assert.equal(falseCheck.matches.length, 0);
});

test('AI Prompt & Post-Processing Guardrail: Menyisipkan daftar guru & melengkapi nama panggilan ke nama+gelar resmi', async () => {
  const prompt = buildChatCopilotUserPrompt({
    userMessage: 'Buatkan surat tugas untuk pak cecep dan bu yola mendampingi lomba LKS besok',
    schoolName: 'SMK IT AL-HAWARI',
    principalName: 'Dian Nurhamdani, S.Pd.',
    schoolCode: 'SMKITA',
    unitId: 'smk',
    staffDirectory: DEFAULT_TEACHERS,
    executionMode: 'direct_apply'
  });

  assert.ok(prompt.includes('Cecep Herlan, S.Pd'));
  assert.ok(prompt.includes('Yola Yuliyanti, S.Pd.'));
  assert.ok(prompt.includes('DETEKSI OTOMATIS NAMA GURU'));
  assert.ok(prompt.includes('Taofik Hidayat'));

  // Simulasi LLM menulis nama panggilan singkat tanpa gelar -> guardrail otomatis melengkapi nama + gelar
  const normalized = normalizeAiChatResponse({
    intent: 'create_letter',
    reply: 'Surat tugas untuk Bapak Cecep dan Ibu Yola telah disiapkan.',
    checklist: ['Menyiapkan surat tugas LKS'],
    letterDraft: {
      targetUnit: 'smk',
      letterTitle: 'SURAT TUGAS',
      kodeJenisSurat: 'ST',
      nomorSurat: '421.3/010/ST.SMKITA/XI/2026',
      blocks: [
        { type: 'paragraph', text: 'Kepala Sekolah menugaskan Pak Cecep dan Bu Yola untuk mendampingi lomba.' },
        {
          type: 'table',
          borderStyle: 'grid',
          rows: [
            ['No', 'Nama', 'Jabatan'],
            ['1', 'Pak Cecep', 'Guru'],
            ['2', 'Yola', 'Guru']
          ]
        }
      ],
      signer: { title: 'Kepala Sekolah', name: 'Dian Nurhamdani, S.Pd.' }
    }
  }, {
    userMessage: 'Buatkan surat tugas untuk pak cecep dan bu yola',
    targetUnitId: 'smk',
    targetSchoolProfile: resolveSchoolProfileForUnit('smk')
  });

  assert.equal(normalized.matchedTeachers.length, 2);
  assert.equal(normalized.letterDraft.blocks[1].rows[1][1], 'Cecep Herlan, S.Pd');
  assert.equal(normalized.letterDraft.blocks[1].rows[2][1], 'Yola Yuliyanti, S.Pd.');
  assert.ok(normalized.letterDraft.blocks[0].text.includes('Cecep Herlan, S.Pd'));
  assert.equal(normalized.letterDraft.signer.name, 'Dian Nurhamdani, S.Pd.');
  assert.ok(normalized.checklist.some(c => c.includes('Cecep Herlan, S.Pd') && c.includes('Yola Yuliyanti, S.Pd.')));

  // Cek integrasi callAiChatTurn (mock API) untuk pertanyaan pengecekan guru (chat intent) & pembuatan surat (pa nadip)
  const prevFetch = globalThis.fetch;
  let sentBody = '';
  globalThis.fetch = async (_url, init = {}) => {
    sentBody = String(init.body || '');
    return new Response(JSON.stringify({
      candidates: [{
        content: {
          parts: [{
            text: JSON.stringify({
              intent: 'create_letter',
              reply: 'Nama guru terdeteksi sebagai Nadhif M Yusuf (Guru). Surat keterangan mengajar sudah disiapkan.',
              checklist: ['Verifikasi nama resmi guru: Nadhif M Yusuf'],
              letterDraft: {
                targetUnit: 'smk',
                letterTitle: 'SURAT KETERANGAN MENGAJAR',
                kodeJenisSurat: 'KET',
                blocks: [
                  {
                    type: 'identityTable',
                    rows: [
                      { label: 'Nama', value: ': pa nadip' },
                      { label: 'Jabatan', value: ': Guru' }
                    ]
                  }
                ],
                signer: { title: 'Kepala Sekolah', name: 'Dian Nurhamdani, S.Pd.' }
              }
            })
          }]
        }
      }]
    }), { status: 200, headers: { 'Content-Type': 'application/json' } });
  };

  try {
    const res = await callAiChatTurn({
      userMessage: 'Buatkan surat keterangan aktif mengajar atas nama guru pa nadip',
      preferredApiId: 'gemini-auto',
      executionMode: 'direct_apply'
    });
    assert.ok(sentBody.includes('Nadhif M Yusuf'));
    assert.equal(res.matchedTeachers[0].name, 'Nadhif M Yusuf');
    assert.equal(res.letterDraft.blocks[0].rows[0].value, ': Nadhif M Yusuf');
  } finally {
    globalThis.fetch = prevFetch;
  }
});

test('StateStore CRUD Data Guru & SmartNaming Otomatis Resolusi Nama Guru Parsial', () => {
  const prevState = JSON.parse(JSON.stringify(store.state));
  try {
    const added = store.addStaffMember({ name: 'Ahmad Fauzi, M.Pd.', role: 'Guru Mapel', unitHint: 'smk' });
    assert.ok(added?.id);
    assert.equal(store.getStaffDirectory().length, 28);
    assert.equal(resolveSingleTeacherMention('atas nama pak ahmad fauzi', store.getStaffDirectory())?.name, 'Ahmad Fauzi, M.Pd.');

    store.updateStaffMember(added.id, { role: 'Waka Kurikulum' });
    assert.equal(store.getStaffDirectory().find(t => t.id === added.id)?.role, 'Waka Kurikulum');

    store.removeStaffMember(added.id);
    assert.equal(store.getStaffDirectory().length, 27);

    store.resetStaffDirectory();
    assert.equal(store.getStaffDirectory().length, 27);

    // SmartNaming mengenali nama guru parsial di dalam isi dokumen surat tugas
    const meta = extractDocumentMetadata({
      docModel: {
        targetUnitId: 'smk',
        blocks: [
          { type: 'letterTitle', title: 'SURAT TUGAS', nomor: 'Nomor: 421.3/001/ST.SMKITA/XI/2026' },
          { type: 'paragraph', text: 'Kepala sekolah menugaskan Pak Cecep untuk menghadiri MGMP di Garut.' },
          { type: 'letterSignature', title: 'Kepala Sekolah', name: 'Dian Nurhamdani, S.Pd.' }
        ]
      },
      schoolProfile: resolveSchoolProfileForUnit('smk')
    });
    assert.equal(meta.recipientName, 'Cecep Herlan, S.Pd');

    const promptSec = formatStaffDirectoryForPrompt({ staffDirectory: DEFAULT_TEACHERS, userMessage: 'untuk taofik' });
    assert.ok(promptSec.includes('Taofik Hidayat'));
  } finally {
    store.setState(prevState, false);
  }
});
