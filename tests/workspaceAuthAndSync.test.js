import test from 'node:test';
import assert from 'node:assert/strict';
import zlib from 'node:zlib';

import { handleWorkspaceRequest } from '../netlify/functions/workspace.mjs';
import { handleVerifyRequest } from '../netlify/functions/verify-letter.mjs';
import {
  canApproveOrRejectAcc,
  canDeleteOutgoingItem,
  canManageApiVault,
  canRevokeOutgoingItem,
  getPendingAccLetters,
  getSelectableSignerRoles,
  isCanvasLockedForUser,
  resolveDefaultAllowedSignerRole
} from '../js/auth/permissions.js';

function createMockBlobStore() {
  const data = new Map();
  return {
    async get(key, opts = {}) {
      if (!data.has(key)) return null;
      const val = data.get(key);
      if (opts.type === 'json') {
        return JSON.parse(JSON.stringify(val));
      }
      return typeof val === 'string' ? val : JSON.stringify(val);
    },
    async setJSON(key, value, opts = {}) {
      if (opts.onlyIfNew && data.has(key)) {
        return { modified: false };
      }
      data.set(key, JSON.parse(JSON.stringify(value)));
      return { modified: true, etag: String(Date.now()) };
    },
    async delete(key) {
      data.delete(key);
    }
  };
}

const TEST_ENV = {
  AUTH_SESSION_SECRET: 'test-session-secret-64chars-abcdefghijklmnopqrstuvwxyz123456',
  INITIAL_ADMIN_PASSWORD: 'TestAdmin#Pass1',
  INITIAL_KEPSEK_PASSWORD: 'TestKepsek#Pass2',
  INITIAL_TU_PASSWORD: 'TestTu#Pass3',
  GAS_WEBHOOK_URL: 'https://script.google.com/macros/s/MOCK_GAS_EXEC/exec',
  GAS_WEBHOOK_SECRET: 'mock-gas-secret-token',
  DRIVE_ROOT_FOLDER_ID: '19nFdoJ4VOEgFmUe_heAFxoFEt-9U9Crw'
};

async function callWorkspace({ wsStore, verifyStore, method = 'GET', action = '', query = null, token = '', body = null, fetchImpl }) {
  const headers = {};
  if (token) headers['Authorization'] = `Bearer ${token}`;
  if (body) headers['Content-Type'] = 'application/json';
  const params = new URLSearchParams({ action });
  if (query && typeof query === 'object') {
    for (const [k, v] of Object.entries(query)) {
      if (v !== undefined && v !== null) params.set(k, String(v));
    }
  }
  const req = new Request(`https://copilot-dokumen-alhawari.netlify.app/api/workspace?${params.toString()}`, {
    method,
    headers,
    body: body ? JSON.stringify(body) : undefined
  });
  return handleWorkspaceRequest(req, {
    workspaceStoreFactory: () => wsStore,
    verificationStoreFactory: () => verifyStore,
    env: TEST_ENV,
    fetchImpl
  });
}

async function loginAs(wsStore, verifyStore, username, password) {
  const res = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'login',
    body: { username, password }
  });
  const json = await res.json();
  return { status: res.status, json };
}

test('RBAC & Delegasi Pengesahan: TU terkunci sampai diizinkan Kepala Sekolah atau Admin', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();
  const driveCalls = [];

  const mockFetch = async (url, init) => {
    const parsed = JSON.parse(init.body);
    driveCalls.push({ url, parsed });
    return new Response(JSON.stringify({
      ok: true,
      driveDocxFileId: `drv_docx_${driveCalls.length}`,
      driveDocxUrl: `https://drive.google.com/file/d/drv_docx_${driveCalls.length}/view`,
      driveJsonFileId: `drv_json_${driveCalls.length}`,
      driveJsonUrl: `https://drive.google.com/file/d/drv_json_${driveCalls.length}/view`,
      rootFolderUrl: 'https://drive.google.com/drive/folders/19nFdoJ4VOEgFmUe_heAFxoFEt-9U9Crw',
      sheetUrl: 'https://docs.google.com/spreadsheets/d/mock_sheet/edit',
      syncedAt: new Date().toISOString()
    }), { status: 200 });
  };

  // 1. Wrong password rejected
  const badLogin = await loginAs(wsStore, verifyStore, 'tu', 'salah');
  assert.equal(badLogin.status, 401);

  // 2. Valid logins for Admin, Kepsek, TU
  const adminLogin = await loginAs(wsStore, verifyStore, 'admin', TEST_ENV.INITIAL_ADMIN_PASSWORD);
  assert.equal(adminLogin.status, 200);
  assert.equal(adminLogin.json.user.role, 'admin');

  const kepsekLogin = await loginAs(wsStore, verifyStore, 'kepsek', TEST_ENV.INITIAL_KEPSEK_PASSWORD);
  assert.equal(kepsekLogin.status, 200);
  assert.equal(kepsekLogin.json.user.role, 'kepsek');

  const tuLogin = await loginAs(wsStore, verifyStore, 'tu', TEST_ENV.INITIAL_TU_PASSWORD);
  assert.equal(tuLogin.status, 200);
  assert.equal(tuLogin.json.user.role, 'tu');
  assert.equal(tuLogin.json.permissions.allowTuSignPrincipal, false);

  // 3. TU mencoba sahkan atas nama Kepala Sekolah saat izin FALSE -> 403 Forbidden
  const deniedTuRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_outgoing',
    token: tuLogin.json.token,
    fetchImpl: mockFetch,
    body: {
      authorizeSah: true,
      signerRole: 'kepala_sekolah',
      entry: {
        year: 2026,
        typeCode: 'KET',
        nomorSurat: '421.3/001/KET.SMKITA/XI/2026',
        title: 'SURAT KETERANGAN',
        recipientName: 'Siswa Uji'
      },
      verificationPayload: {
        verificationId: 'SMKIT-2026-KET-TEST1111',
        manageToken: 'tok_secret_123456789012',
        signerRole: 'kepala_sekolah',
        signerName: 'Dian Nurhadian, S.Pd.'
      }
    }
  });
  assert.equal(deniedTuRes.status, 403);

  // 4. TU sahkan atas nama Tata Usaha -> 201 Created + nomor #001 + tersimpan ke Drive
  const allowedTuRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_outgoing',
    token: tuLogin.json.token,
    fetchImpl: mockFetch,
    body: {
      authorizeSah: true,
      signerRole: 'tata_usaha',
      docxBase64: Buffer.from('mock-docx-bytes-1').toString('base64'),
      entry: {
        year: 2026,
        typeCode: 'TU',
        nomorSurat: '421.3/001/TU.SMKITA/XI/2026',
        title: 'SURAT TATA USAHA',
        recipientName: 'Wali Kelas XII'
      },
      verificationPayload: {
        verificationId: 'SMKIT-2026-TU-TEST2222',
        manageToken: 'tok_secret_abcdef123456',
        signerRole: 'tata_usaha',
        signerName: 'Staf Tata Usaha (TU)'
      }
    }
  });
  assert.equal(allowedTuRes.status, 201);
  const allowedTuJson = await allowedTuRes.json();
  assert.equal(allowedTuJson.item.sequenceNumber, 1);
  assert.equal(allowedTuJson.item.driveSynced, true);
  assert.match(allowedTuJson.item.driveDocxUrl, /drive\.google\.com/);
  assert.equal(driveCalls.length, 1);
  assert.equal(driveCalls[0].parsed.action, 'archive_outgoing');

  // 5. Kepala Sekolah aktifkan izin delegasi pengesahan Kepala Sekolah untuk TU
  const permRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'update_permissions',
    token: kepsekLogin.json.token,
    body: {
      permissions: {
        allowTuSignPrincipal: true,
        allowTuSignKepsekDanTu: true,
        note: 'Kepsek sedang dinas luar, TU diizinkan mengesahkan QR a.n. Kepsek'
      }
    }
  });
  assert.equal(permRes.status, 200);
  const permJson = await permRes.json();
  assert.equal(permJson.permissions.allowTuSignPrincipal, true);
  assert.equal(permJson.permissions.updatedBy, 'kepsek');

  // 6. Sekarang TU boleh mengesahkan a.n. Kepala Sekolah, otomatis dapat nomor urut #002
  const delegatedTuRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_outgoing',
    token: tuLogin.json.token,
    fetchImpl: mockFetch,
    body: {
      authorizeSah: true,
      signerRole: 'kepala_sekolah',
      docxBase64: Buffer.from('mock-docx-bytes-2').toString('base64'),
      entry: {
        year: 2026,
        typeCode: 'KET',
        nomorSurat: '421.3/001/KET.SMKITA/XI/2026', // Sengaja kirim 001 untuk uji atomik klaim -> harus jadi 002!
        title: 'SURAT KETERANGAN AKTIF',
        recipientName: 'Ahmad Fauzi'
      },
      verificationPayload: {
        verificationId: 'SMKIT-2026-KET-DELEG333',
        manageToken: 'tok_secret_deleg123456',
        signerRole: 'kepala_sekolah',
        signerName: 'Dian Nurhadian, S.Pd.'
      }
    }
  });
  assert.equal(delegatedTuRes.status, 201);
  const delJson = await delegatedTuRes.json();
  assert.equal(delJson.item.sequenceNumber, 2);
  assert.equal(delJson.item.nomorSurat, '421.3/002/KET.SMKITA/XI/2026');
  assert.equal(delJson.item.delegatedByKepsek, true);

  // 7. Pastikan QR yang dibuat dari workspace langsung terbaca di endpoint publik /verify-letter
  const publicVerify = await handleVerifyRequest(
    new Request('https://copilot-dokumen-alhawari.netlify.app/verify-letter?v=SMKIT-2026-KET-DELEG333'),
    {},
    () => verifyStore
  );
  assert.equal(publicVerify.status, 200);
  const pubJson = await publicVerify.json();
  assert.equal(pubJson.verification.nomorSurat, '421.3/002/KET.SMKITA/XI/2026');
  assert.equal(pubJson.verification.delegatedByKepsek, true);
});

test('Kontrol Akun Admin & Sinkronisasi Gudang API Multi-Provider Tanpa Batas', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();

  const adminLogin = await loginAs(wsStore, verifyStore, 'admin', TEST_ENV.INITIAL_ADMIN_PASSWORD);
  const kepsekLogin = await loginAs(wsStore, verifyStore, 'kepsek', TEST_ENV.INITIAL_KEPSEK_PASSWORD);
  const tuLogin = await loginAs(wsStore, verifyStore, 'tu', TEST_ENV.INITIAL_TU_PASSWORD);

  // Kepsek & TU dilarang mengelola akun pengguna (khusus Admin)
  const kepsekCreateTry = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'manage_users',
    token: kepsekLogin.json.token,
    body: { op: 'create', username: 'operator_x', role: 'tu', password: 'Password123' }
  });
  assert.equal(kepsekCreateTry.status, 403);

  // Admin membuat akun TU tambahan ('tu_operator2')
  const createUserRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'manage_users',
    token: adminLogin.json.token,
    body: {
      op: 'create',
      username: 'tu_operator2',
      displayName: 'Staf TU Operator 2',
      role: 'tu',
      password: 'Tu2@Password'
    }
  });
  assert.equal(createUserRes.status, 201);

  const tu2Login = await loginAs(wsStore, verifyStore, 'tu_operator2', 'Tu2@Password');
  assert.equal(tu2Login.status, 200);
  assert.equal(tu2Login.json.user.role, 'tu');

  // Admin menonaktifkan tu_operator2 -> token langsung ditolak
  const disableRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'manage_users',
    token: adminLogin.json.token,
    body: {
      op: 'update',
      targetUserId: tu2Login.json.user.id,
      active: false
    }
  });
  assert.equal(disableRes.status, 200);

  const rejectedSession = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'session',
    token: tu2Login.json.token
  });
  assert.equal(rejectedSession.status, 401);

  // Admin menyimpan 6 API AI ke server -> TU tetap bisa membaca dan menambah API ke-7, ke-8 dst tanpa kehilangan API sebelumnya
  const sixApis = Array.from({ length: 6 }, (_, i) => ({
    id: `custom-api-${i + 1}`,
    label: `API Key Sekolah #${i + 1}`,
    provider: i % 2 === 0 ? 'gemini' : 'groq',
    model: i % 2 === 0 ? 'gemini-3.5-flash-lite' : 'openai/gpt-oss-120b',
    apiKey: `KEY_SECRET_VAL_${i + 1}`,
    baseUrl: 'https://example.api',
    isActive: i === 2,
    updatedAt: Date.now()
  }));

  const saveApiAdmin = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'save_state',
    token: adminLogin.json.token,
    body: { apiVault: sixApis, activeApiId: 'custom-api-3' }
  });
  assert.equal(saveApiAdmin.status, 200);

  // TU menambah 2 API tambahan lagi (merge non-destruktif!)
  const twoMoreApis = [
    {
      id: 'custom-api-7',
      label: 'API Cadangan TU #7',
      provider: 'deepseek',
      model: 'deepseek-chat',
      apiKey: 'KEY_TU_7',
      baseUrl: 'https://api.deepseek.com/v1',
      isActive: true,
      updatedAt: Date.now() + 100
    },
    {
      id: 'custom-api-8',
      label: 'API Cadangan TU #8',
      provider: 'openai',
      model: 'gpt-4o-mini',
      apiKey: 'KEY_TU_8',
      baseUrl: 'https://api.openai.com/v1',
      isActive: false,
      updatedAt: Date.now() + 100
    }
  ];

  const saveApiTu = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'save_state',
    token: tuLogin.json.token,
    body: { apiVault: twoMoreApis, activeApiId: 'custom-api-7' }
  });
  assert.equal(saveApiTu.status, 200);

  // Bootstrap di perangkat baru mengembalikan ke-8 API lengkap
  const bootRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'bootstrap',
    token: kepsekLogin.json.token
  });
  assert.equal(bootRes.status, 200);
  const bootJson = await bootRes.json();
  assert.equal(bootJson.workspace.apiVault.items.length, 8);
  assert.equal(bootJson.workspace.apiVault.activeApiId, 'custom-api-7');
});

test('Helper RBAC Frontend: Mengunci opsi Kepsek untuk TU kecuali delegasi disetujui', () => {
  const tuUser = { id: 'u-tu', username: 'tu', role: 'tu', active: true };
  const kepsekUser = { id: 'u-kepsek', username: 'kepsek', role: 'kepsek', active: true };
  const adminUser = { id: 'u-admin', username: 'admin', role: 'admin', active: true };

  // Delegasi OFF
  const lockedOpts = getSelectableSignerRoles(tuUser, { allowTuSignPrincipal: false, allowTuSignKepsekDanTu: false });
  assert.equal(lockedOpts.find(o => o.id === 'kepala_sekolah').allowed, false);
  assert.equal(lockedOpts.find(o => o.id === 'kepsek_dan_tu').allowed, false);
  assert.equal(lockedOpts.find(o => o.id === 'tata_usaha').allowed, true);
  assert.equal(resolveDefaultAllowedSignerRole(tuUser, { allowTuSignPrincipal: false }, 'kepala_sekolah'), 'tata_usaha');
  assert.equal(canDeleteOutgoingItem(tuUser, { allowTuDeleteOutgoing: false }), false);
  assert.equal(canRevokeOutgoingItem(tuUser, { allowTuRevokePrincipalQr: false }, { signerRole: 'kepala_sekolah' }), false);
  assert.equal(canRevokeOutgoingItem(tuUser, { allowTuRevokePrincipalQr: false }, { signerRole: 'tata_usaha' }), true);

  // Delegasi ON oleh Kepsek/Admin
  const unlockedOpts = getSelectableSignerRoles(tuUser, { allowTuSignPrincipal: true, allowTuSignKepsekDanTu: true });
  assert.equal(unlockedOpts.find(o => o.id === 'kepala_sekolah').allowed, true);
  assert.equal(unlockedOpts.find(o => o.id === 'kepala_sekolah').delegated, true);
  assert.equal(resolveDefaultAllowedSignerRole(tuUser, { allowTuSignPrincipal: true }, 'kepala_sekolah'), 'kepala_sekolah');

  // Admin & Kepsek selalu bebas
  assert.equal(canDeleteOutgoingItem(adminUser, { allowTuDeleteOutgoing: false }), true);
  assert.equal(canDeleteOutgoingItem(kepsekUser, { allowTuDeleteOutgoing: false }), true);
  assert.equal(canManageApiVault(adminUser, { allowTuManageApiVault: false }), true);
  assert.equal(canManageApiVault(tuUser, { allowTuManageApiVault: false }), false);
});

test('Alur Antrean ACC Kepala Sekolah, Live SPA Polling, & Penerbitan QR + DOCX Server', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();
  const gasCalls = [];
  const mockFetch = async (_url, init) => {
    const body = JSON.parse(init.body || '{}');
    gasCalls.push(body);
    return new Response(JSON.stringify({
      ok: true,
      driveDocxFileId: 'drv-docx-99',
      driveDocxUrl: 'https://drive.google.com/file/d/drv-docx-99/view'
    }), { status: 200, headers: { 'Content-Type': 'application/json' } });
  };

  const tuLogin = await loginAs(wsStore, verifyStore, 'tu', TEST_ENV.INITIAL_TU_PASSWORD);
  const kepsekLogin = await loginAs(wsStore, verifyStore, 'kepsek', TEST_ENV.INITIAL_KEPSEK_PASSWORD);

  // 1. Poll awal Kepsek mendapat rev = 1
  const bootKepsek = await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'bootstrap', token: kepsekLogin.json.token
  });
  const bootKepsekJson = await bootKepsek.json();
  const rev0 = bootKepsekJson.syncRev;
  assert.ok(rev0 >= 1);

  // 2. TU mengajukan permintaan ACC Kepala Sekolah saat delegasi masih OFF
  const reqAccRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_outgoing',
    token: tuLogin.json.token,
    fetchImpl: mockFetch,
    body: {
      authorizeSah: false,
      requestAcc: true,
      signerRole: 'kepala_sekolah',
      requestNote: 'Mohon ACC surat keterangan siswa aktif',
      entry: {
        typeCode: 'KET',
        year: '2026',
        nomorSurat: '421.3/001/KET.SMKITA/XI/2026',
        title: 'SURAT KETERANGAN SISWA AKTIF',
        recipientName: 'Siti Aminah',
        perihal: 'Keterangan Siswa Aktif',
        tanggalSurat: '16 November 2026',
        documentSnapshot: {
          meta: { title: 'SURAT KETERANGAN SISWA AKTIF' },
          blocks: [
            { type: 'letterTitle', title: 'SURAT KETERANGAN', nomor: 'Nomor: 421.3/001/KET.SMKITA/XI/2026' },
            { type: 'paragraph', style: 'letterBody', runs: [{ text: 'Menerangkan siswa aktif.' }] },
            { type: 'letterSignature', city: 'Garut', date: '16 November 2026', title: 'Kepala Sekolah', name: 'Dian Nurhadian, S.Pd.', nip: '-' }
          ]
        }
      }
    }
  });
  assert.equal(reqAccRes.status, 201);
  const reqAccJson = await reqAccRes.json();
  assert.equal(reqAccJson.item.verificationStatus, 'pending_acc');
  assert.equal(reqAccJson.item.accStatus, 'pending');
  assert.equal(reqAccJson.item.qrDataUrl || '', '');
  const itemId = reqAccJson.item.id;
  const rev1 = reqAccJson.syncRev;
  assert.ok(rev1 > rev0);

  // 3. Poll update Kepsek sejak rev0 langsung menangkap antrean pending_acc
  const pollKepsek = await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'poll_updates', query: { since: rev0 }, token: kepsekLogin.json.token
  });
  const pollKepsekJson = await pollKepsek.json();
  assert.equal(pollKepsekJson.changed, true);
  assert.equal(pollKepsekJson.pendingAccCount, 1);
  assert.equal(pollKepsekJson.workspace.outgoingLetters[0].verificationStatus, 'pending_acc');

  // 4. Poll ulang dengan rev1 (tidak ada perubahan) mengembalikan changed: false ringan
  const pollNoChange = await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'poll_updates', query: { since: rev1 }, token: kepsekLogin.json.token
  });
  assert.equal((await pollNoChange.json()).changed, false);

  // 5. TU tidak boleh meng-ACC dirinya sendiri (403)
  const tuTryApprove = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'approve_acc', token: tuLogin.json.token, body: { outgoingId: itemId }
  });
  assert.equal(tuTryApprove.status, 403);

  // 6. Kepala Sekolah meng-ACC -> QR PNG dibuat, /verify-letter tersimpan, DOCX QR di-upload ke GAS Drive
  const approveRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'approve_acc',
    token: kepsekLogin.json.token,
    fetchImpl: mockFetch,
    body: {
      outgoingId: itemId,
      signerRole: 'kepala_sekolah',
      verificationOrigin: 'https://copilot-dokumen-alhawari.netlify.app'
    }
  });
  assert.equal(approveRes.status, 200);
  const approveJson = await approveRes.json();
  assert.equal(approveJson.item.verificationStatus, 'sah');
  assert.equal(approveJson.item.accStatus, 'approved');
  assert.equal(approveJson.item.isVerifiedSah, true);
  assert.ok(approveJson.item.qrDataUrl.startsWith('data:image/png;base64,'));
  assert.equal(approveJson.item.driveDocxFileId, 'drv-docx-99');
  assert.ok(gasCalls.some(c => c.action === 'archive_outgoing' && typeof c.docxBase64 === 'string' && c.docxBase64.length > 50));

  // Verifikasi QR publik dapat langsung discan HP via /verify-letter
  const verifyRes = await handleVerifyRequest(
    new Request(`https://copilot-dokumen-alhawari.netlify.app/verify-letter?v=${encodeURIComponent(approveJson.item.verificationId)}`),
    {},
    () => verifyStore
  );
  assert.equal(verifyRes.status, 200);
  assert.equal((await verifyRes.json()).verification.status, 'sah');

  // 7. TU poll_updates dengan rev1 langsung menerima status SAH tanpa refresh
  const tuLivePoll = await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'poll_updates', query: { since: rev1 }, token: tuLogin.json.token
  });
  const tuLiveJson = await tuLivePoll.json();
  assert.equal(tuLiveJson.changed, true);
  assert.equal(tuLiveJson.pendingAccCount, 0);
  assert.equal(tuLiveJson.workspace.outgoingLetters[0].verificationStatus, 'sah');
  assert.ok(tuLiveJson.workspace.outgoingLetters[0].qrDataUrl.startsWith('data:image/png;base64,'));

  // 8. Uji Tolak ACC & Ajukan Ulang + Batalkan ACC pada surat kedua
  const secondRec = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'record_outgoing', token: tuLogin.json.token, fetchImpl: mockFetch,
    body: {
      authorizeSah: false,
      requestAcc: false,
      entry: { typeCode: 'KET', year: '2026', nomorSurat: '421.3/002/KET.SMKITA/XI/2026', title: 'SURAT KEDUA', recipientName: 'Budi', tanggalSurat: '16 November 2026' }
    }
  });
  const secondId = (await secondRec.json()).item.id;

  const reqSecondAcc = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'request_acc', token: tuLogin.json.token, fetchImpl: mockFetch,
    body: { outgoingId: secondId, signerRole: 'kepala_sekolah', requestNote: 'Cek ulang lampiran' }
  });
  assert.equal(reqSecondAcc.status, 200);
  assert.equal((await reqSecondAcc.json()).item.verificationStatus, 'pending_acc');

  const rejectRes = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'reject_acc', token: kepsekLogin.json.token, fetchImpl: mockFetch,
    body: { outgoingId: secondId, reason: 'Perbaiki ejaan nama penerima' }
  });
  assert.equal(rejectRes.status, 200);
  const rejectJson = await rejectRes.json();
  assert.equal(rejectJson.item.verificationStatus, 'rejected');
  assert.equal(rejectJson.item.rejectedReason, 'Perbaiki ejaan nama penerima');

  // Ajukan ulang lalu batalkan
  await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'request_acc', token: tuLogin.json.token, fetchImpl: mockFetch,
    body: { outgoingId: secondId, signerRole: 'kepala_sekolah' }
  });
  const cancelRes = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'cancel_acc', token: tuLogin.json.token,
    body: { outgoingId: secondId }
  });
  assert.equal(cancelRes.status, 200);
  assert.equal((await cancelRes.json()).item.verificationStatus, 'unverified');
});

test('Helper Kunci Kanvas HP Kepala Sekolah & Filter Antrean ACC', () => {
  const kepsekUser = { id: 'u-k', username: 'kepsek', role: 'kepsek', active: true };
  const adminUser = { id: 'u-a', username: 'admin', role: 'admin', active: true };
  const tuUser = { id: 'u-t', username: 'tu', role: 'tu', active: true };

  // Kepsek di HP (viewport <= 860 atau mobile phone UA) wajib terkunci kanvasnya
  assert.equal(isCanvasLockedForUser(kepsekUser, { innerWidth: 390, userAgent: 'Mozilla/5.0 (iPhone; CPU iPhone OS 17_0 like Mac OS X) Mobile' }), true);
  assert.equal(isCanvasLockedForUser(kepsekUser, { innerWidth: 412, userAgent: 'Mozilla/5.0 (Linux; Android 14) Mobile Safari/537.36' }), true);
  // Kepsek di Desktop / Laptop / PC bebas mengedit kanvas
  assert.equal(isCanvasLockedForUser(kepsekUser, { innerWidth: 1366, userAgent: 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)' }), false);
  // Admin & TU tidak pernah terkunci di ukuran layar mana pun
  assert.equal(isCanvasLockedForUser(adminUser, { innerWidth: 390, userAgent: 'Mozilla/5.0 Mobile' }), false);
  assert.equal(isCanvasLockedForUser(tuUser, { innerWidth: 390, userAgent: 'Mozilla/5.0 Mobile' }), false);

  assert.equal(canApproveOrRejectAcc(kepsekUser), true);
  assert.equal(canApproveOrRejectAcc(adminUser), true);
  assert.equal(canApproveOrRejectAcc(tuUser), false);

  const pending = getPendingAccLetters([
    { id: '1', verificationStatus: 'pending_acc' },
    { id: '2', verificationStatus: 'sah' },
    { id: '3', verificationStatus: 'unverified', accStatus: 'pending' },
    { id: '4', verificationStatus: 'rejected' }
  ]);
  assert.deepEqual(pending.map(p => p.id), ['1', '3']);
});

test('Multi-Unit Yayasan (SMP & SMK) & Privasi Ruang Kerja + Chat AI per Akun', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();
  const mockFetch = async () => new Response(JSON.stringify({ ok: true }), { status: 200 });

  // 1. Login Admin Yayasan, Kepsek SMP, TU SMP, dan TU SMK
  const adminLogin = await loginAs(wsStore, verifyStore, 'admin', TEST_ENV.INITIAL_ADMIN_PASSWORD);
  const tuSmkLogin = await loginAs(wsStore, verifyStore, 'tu', TEST_ENV.INITIAL_TU_PASSWORD);
  const tuSmpLogin = await loginAs(wsStore, verifyStore, 'tu_smp', 'TuSmpAlHawari#2026');
  const kepsekSmpLogin = await loginAs(wsStore, verifyStore, 'kepsek_smp', 'KepsekSmpAlHawari#2026');

  assert.equal(adminLogin.json.user.unitId, 'all');
  assert.equal(tuSmkLogin.json.user.unitId, 'smk');
  assert.equal(tuSmpLogin.status, 200);
  assert.equal(tuSmpLogin.json.user.unitId, 'smp');
  assert.equal(kepsekSmpLogin.status, 200);
  assert.equal(kepsekSmpLogin.json.user.unitId, 'smp');

  // 2. Bootstrap SMP mengembalikan profil resmi SMP IT Al-Hawari - Cibiuk (NPSN 20279898 & Yangyang Budiman, S.Pd.)
  const bootSmp = await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'bootstrap', token: tuSmpLogin.json.token
  });
  const bootSmpJson = await bootSmp.json();
  assert.equal(bootSmpJson.unitId, 'smp');
  assert.equal(bootSmpJson.workspace.schoolProfile.npsn, '20279898');
  assert.equal(bootSmpJson.workspace.schoolProfile.principalName, 'Yangyang Budiman, S.Pd.');
  assert.ok(bootSmpJson.workspace.schoolProfile.numberingPattern.includes('SMPITA'));

  // 3. Staf SMP dilarang mengakses unit SMK (403 Forbidden) dan sebaliknya
  const crossUnitTry = await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'bootstrap', query: { unit: 'smk' }, token: tuSmpLogin.json.token
  });
  assert.equal(crossUnitTry.status, 403);
  const crossUnitTry2 = await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'bootstrap', query: { unit: 'smp' }, token: tuSmkLogin.json.token
  });
  assert.equal(crossUnitTry2.status, 403);

  // 4. Penomoran & Antrean ACC SMP terpisah total dari SMK (keduanya mulai urut #001)
  const smkOutRes = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'record_outgoing', token: tuSmkLogin.json.token, fetchImpl: mockFetch,
    body: {
      authorizeSah: false, requestAcc: true,
      entry: { year: '2026', typeCode: 'KET', nomorSurat: '421.3/001/KET.SMKITA/XI/2026', title: 'SURAT SMK 1', recipientName: 'Siswa SMK' }
    }
  });
  assert.equal((await smkOutRes.json()).item.sequenceNumber, 1);

  const smpOutRes = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'record_outgoing', token: tuSmpLogin.json.token, fetchImpl: mockFetch,
    body: {
      authorizeSah: false, requestAcc: true,
      entry: { year: '2026', typeCode: 'KET', nomorSurat: '421.2/001/KET.SMPITA/XI/2026', title: 'SURAT SMP 1', recipientName: 'Siswa SMP' }
    }
  });
  const smpOutJson = await smpOutRes.json();
  assert.equal(smpOutRes.status, 201);
  assert.equal(smpOutJson.item.sequenceNumber, 1);
  assert.equal(smpOutJson.item.unitId, 'smp');

  // Kepsek SMP menyetujui ACC -> verifikasi QR tercatat atas nama SMP IT AL-HAWARI - CIBIUK
  const approveSmpRes = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'approve_acc', token: kepsekSmpLogin.json.token, fetchImpl: mockFetch,
    body: { outgoingId: smpOutJson.item.id, signerRole: 'kepala_sekolah' }
  });
  const approveSmpJson = await approveSmpRes.json();
  assert.equal(approveSmpRes.status, 200);
  assert.equal(approveSmpJson.item.verificationStatus, 'sah');
  assert.equal(approveSmpJson.verification.schoolName, 'SMP IT AL-HAWARI - CIBIUK');

  // Admin Yayasan dapat beralih unit SMK vs SMP dengan data terpisah
  const adminBootSmp = await (await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'bootstrap', query: { unit: 'smp' }, token: adminLogin.json.token
  })).json();
  assert.equal(adminBootSmp.unitId, 'smp');
  assert.equal(adminBootSmp.workspace.outgoingLetters.length, 1);
  assert.equal(adminBootSmp.workspace.outgoingLetters[0].title, 'SURAT SMP 1');

  // 5. Ruang Kerja & Chat AI bersifat PRIVAT per akun (TU SMP vs Kepsek SMP vs Admin tidak bisa saling intip)
  const tuPrivSave = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'save_private_workspace', token: tuSmpLogin.json.token,
    body: {
      document: { meta: { title: 'Draf Privat Yoga TU SMP' }, blocks: [{ type: 'paragraph', runs: [{ text: 'Rahasia draf TU SMP' }] }] },
      chatSessions: [{ id: 'chat_smp_tu_1', title: 'Percakapan Privat TU SMP', messages: [{ role: 'user', text: 'Susun surat rahasia SMP' }] }],
      activeChatId: 'chat_smp_tu_1'
    }
  });
  assert.equal(tuPrivSave.status, 200);

  // Akun Kepsek SMP & Admin memeriksa private workspace & bootstrap -> tidak ada chat/draf milik tu_smp
  const kepsekPrivGet = await (await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'get_private_workspace', token: kepsekSmpLogin.json.token
  })).json();
  assert.equal(kepsekPrivGet.privateWorkspace, null);

  const adminBootCheckSmp = await (await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'bootstrap', query: { unit: 'smp' }, token: adminLogin.json.token
  })).json();
  assert.equal(adminBootCheckSmp.privateWorkspace, null);

  // Poll lite=1 mengembalikan HANYA data ACC ringan (tanpa workspace private atau blob berat)
  const litePoll = await (await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'poll_updates', query: { unit: 'smp', since: 0, lite: '1' }, token: kepsekSmpLogin.json.token
  })).json();
  assert.equal(litePoll.lite, true);
  assert.equal(litePoll.workspace.schoolProfile, undefined);
  assert.equal(litePoll.privateWorkspace, undefined);
  assert.equal(litePoll.workspace.outgoingLetters.length, 1);

  // TU SMP sendiri memanggil bootstrap -> ruang kerja & chat AI miliknya pulih utuh
  const tuOwnBoot = await (await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'bootstrap', token: tuSmpLogin.json.token
  })).json();
  assert.equal(tuOwnBoot.privateWorkspace.activeChatId, 'chat_smp_tu_1');
  assert.equal(tuOwnBoot.privateWorkspace.chatSessions[0].title, 'Percakapan Privat TU SMP');
});

test('Combined Mail Merge Surat Keluar SMP: sinkron publik verifikasi, live poll Admin lintas unit, & cabut QR anak', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();
  const mockFetch = async () => new Response(JSON.stringify({ ok: true }), { status: 200 });

  const adminLogin = await loginAs(wsStore, verifyStore, 'admin', TEST_ENV.INITIAL_ADMIN_PASSWORD);
  const tuSmpLogin = await loginAs(wsStore, verifyStore, 'tu_smp', 'TuSmpAlHawari#2026');

  // Admin mengambil rev awal workspace gabungan ('smk')
  const bootAdmin = await (await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'bootstrap', token: adminLogin.json.token
  })).json();
  const revAdminBefore = bootAdmin.syncMeta?.rev || 1;

  // Simulasikan 2 QR siswa sudah terdaftar di verifyStore (seperti registerBatchVerificationsInCloud)
  const childId1 = 'ALH-MM-2026-S1';
  const childId2 = 'ALH-MM-2026-S2';
  await verifyStore.setJSON(childId1, { verificationId: childId1, status: 'sah', recipientName: 'Siswa Satu' });
  await verifyStore.setJSON(childId2, { verificationId: childId2, status: 'sah', recipientName: 'Siswa Dua' });

  const batchVerId = 'ALH-PBR-2026-BATCH19';
  const recordRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_outgoing',
    token: adminLogin.json.token,
    fetchImpl: mockFetch,
    body: {
      unit: 'smp',
      authorizeSah: false,
      signerRole: 'kepala_sekolah',
      verificationPayload: {
        verificationId: batchVerId,
        typeCode: 'PBR',
        sequenceNumber: 19,
        year: 2026,
        nomorSurat: '421/019/PBR.SMPITA/XI/2026 s.d. #020 (2 Surat)',
        title: 'SURAT PEMBERITAHUAN (Gabungan 2 Surat)',
        perihal: 'Pemberitahuan Rincian Keuangan (2 Penerima)',
        recipientName: 'Gabungan 2 Penerima',
        tanggalSurat: '29 November 2026',
        schoolName: 'SMP IT AL-HAWARI - CIBIUK'
      },
      entry: {
        id: 'out-mm-smp-19',
        unitId: 'smp',
        sequenceNumber: 19,
        year: 2026,
        typeCode: 'PBR',
        nomorSurat: '421/019/PBR.SMPITA/XI/2026 s.d. #020 (2 Surat)',
        title: 'SURAT PEMBERITAHUAN (Gabungan 2 Surat)',
        perihal: 'Pemberitahuan Rincian Keuangan (2 Penerima)',
        recipientName: 'Gabungan 2 Penerima',
        isCombinedMailMerge: true,
        isVerifiedSah: true,
        verificationStatus: 'sah',
        verificationMode: 'qr',
        verificationId: batchVerId,
        verificationUrl: `https://copilot-dokumen-alhawari.netlify.app/?v=${batchVerId}`,
        cloudSynced: true,
        mergeCount: 2,
        mailMergeVerifications: [
          { index: 1, verificationId: childId1, nomorSurat: '421/019/PBR.SMPITA/XI/2026', recipientName: 'Siswa Satu', unitId: 'smp', registered: true },
          { index: 2, verificationId: childId2, nomorSurat: '421/020/PBR.SMPITA/XI/2026', recipientName: 'Siswa Dua', unitId: 'smp', registered: true }
        ]
      }
    }
  });
  assert.equal(recordRes.status, 201);
  const recordJson = await recordRes.json();
  assert.equal(recordJson.item.verificationStatus, 'sah');
  assert.equal(recordJson.item.cloudSynced, true);
  assert.equal(recordJson.item.mailMergeVerifications.length, 2);

  // Batch card otomatis tertulis di verifyStore publik
  const batchPub = await verifyStore.get(batchVerId, { type: 'json' });
  assert.equal(batchPub.status, 'sah');
  assert.equal(batchPub.unitId, 'smp');

  // Admin (workspace default smk / lintas unit) poll_updates langsung mendeteksi perubahan SMP & menggabungkan outgoingLetters SMP
  const adminPoll = await (await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'poll_updates',
    query: { unit: 'smk', since: revAdminBefore, lite: '1' },
    token: adminLogin.json.token
  })).json();
  assert.equal(adminPoll.changed, true, 'syncMeta smk harus ikut naik saat SMP menyimpan surat keluar');
  assert.ok(adminPoll.workspace.outgoingLetters.some(i => i.id === 'out-mm-smp-19' && i.unitId === 'smp'));

  // TU SMP juga melihat arsip Mail Merge yang sama di unit SMP
  const tuSmpPoll = await (await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'poll_updates',
    query: { unit: 'smp', since: 0, lite: '1' },
    token: tuSmpLogin.json.token
  })).json();
  assert.ok(tuSmpPoll.workspace.outgoingLetters.some(i => i.id === 'out-mm-smp-19'));

  // Mencabut pengesahan gabungan turut mencabut kartu batch & QR anak di verifyStore publik
  const revokeRes = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'revoke_outgoing',
    token: adminLogin.json.token, fetchImpl: mockFetch,
    body: { unit: 'smp', outgoingId: 'out-mm-smp-19', status: 'revoked', reason: 'Revisi tagihan' }
  });
  assert.equal(revokeRes.status, 200);
  const child1After = await verifyStore.get(childId1, { type: 'json' });
  const batchAfter = await verifyStore.get(batchVerId, { type: 'json' });
  assert.equal(child1After.status, 'revoked');
  assert.equal(batchAfter.status, 'revoked');
});

test('Compressed gzip Mail Merge >200 hal, ketahanan Drive timeout, bootstrap ?unit=smk Admin, & lazy get_outgoing_detail', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();
  // Simulasikan Google Apps Script Drive error / lambat — Surat Keluar HARUS tetap tersimpan permanen di Blobs!
  const failingGasFetch = async () => {
    throw new Error('GAS Drive timeout');
  };

  const adminLogin = await loginAs(wsStore, verifyStore, 'admin', TEST_ENV.INITIAL_ADMIN_PASSWORD);

  const bigSnap = {
    pages: Array.from({ length: 248 }, (_, i) => ({
      id: `mm-out-${i + 1}-1`,
      html: `<div><img src="__MM_MEDIA_0__"><p>Tagihan Siswa ${i + 1}</p></div>`,
      showKop: true,
      targetUnitId: 'smp'
    })),
    sharedMedia: { __MM_MEDIA_0__: 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==' }
  };
  const gzB64 = zlib.gzipSync(Buffer.from(JSON.stringify(bigSnap), 'utf8')).toString('base64');

  const saveSmpRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_outgoing',
    token: adminLogin.json.token,
    fetchImpl: failingGasFetch,
    body: {
      unit: 'smp',
      authorizeSah: false,
      entry: {
        id: 'out-big-smp-248',
        unitId: 'smp',
        sequenceNumber: 19,
        year: 2026,
        typeCode: 'PBR',
        nomorSurat: '421/019/PBR.SMPITA/XI/2026 s.d. #266 (248 Surat)',
        title: 'SURAT PEMBERITAHUAN TAGIHAN SMP (Gabungan 248 Surat)',
        isCombinedMailMerge: true,
        isVerifiedSah: true,
        verificationStatus: 'sah',
        compressedSnapshotGzipB64: gzB64,
        snapshotPageCount: 248,
        hasExternalSnapshot: true,
        mergeCount: 248
      }
    }
  });
  assert.equal(saveSmpRes.status, 201, 'Simpan ke Blobs wajib sukses meski GAS Drive error/timeout');
  const savedJson = await saveSmpRes.json();
  assert.equal(savedJson.item.hasExternalSnapshot, true);
  assert.equal(savedJson.item.smartPagesSnapshot, null, 'Daftar Surat Keluar ringkas tidak boleh membengkak oleh 248 HTML pages');
  assert.equal(savedJson.driveSync.ok, false);

  // Perangkat/browser lain atau refresh (bootstrap dengan explicit ?unit=smk seperti workspaceClient) WAJIB melihat arsip SMP & SMK!
  const bootOtherDevice = await (await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'bootstrap', query: { unit: 'smk' }, token: adminLogin.json.token
  })).json();
  assert.ok(
    bootOtherDevice.workspace.outgoingLetters.some(x => x.id === 'out-big-smp-248' && x.hasExternalSnapshot && x.snapshotPageCount === 248),
    'Bootstrap ?unit=smk oleh Admin lintas unit harus mengikutsertakan Mail Merge SMP'
  );

  // Buka / Cetak / PDF di perangkat lain memuat detail snapshot secara malas (lazy) melalui get_outgoing_detail
  const detailRes = await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'get_outgoing_detail',
    query: { unit: 'smk', id: 'out-big-smp-248' },
    token: adminLogin.json.token
  });
  assert.equal(detailRes.status, 200);
  const detailJson = await detailRes.json();
  assert.equal(detailJson.item.smartPagesSnapshot.pages.length, 248);

  // Hapus arsip SMP dari sesi Admin gabungan juga membersihkan blob list & snapshot eksternalnya
  const delRes = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'delete_outgoing',
    token: adminLogin.json.token,
    body: { unit: 'smk', outgoingId: 'out-big-smp-248' }
  });
  assert.equal(delRes.status, 200);
  const snapAfterDelete = await wsStore.get('u_smp__out_snap_out-big-smp-248', { type: 'json' });
  assert.equal(snapAfterDelete, null);
});

test('Gudang Surat Cloud Sync: handleSaveState dekode gzip meski GAS Drive gagal & handleBootstrap utamakan updatedAt terbaru atas arsip SMP', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();
  const adminLogin = await loginAs(wsStore, verifyStore, 'admin', 'TestAdmin#Pass1');
  assert.equal(adminLogin.status, 200);

  // Seed item lama di 'smp' yang sama ID-nya dengan item yang akan diedit Admin di 'smk'
  const oldIso = '2026-11-28T05:00:00.000Z';
  const newIso = '2026-11-29T09:00:00.000Z';
  await wsStore.setJSON('u_smp__data_letter_vault', [
    {
      id: 'letter-shared-tagihan',
      unitId: 'smp',
      title: 'Tagihan Lama',
      updatedAt: oldIso,
      document: { blocks: [{ type: 'paragraph', text: 'Pembayaran melalui bendahara sekolah' }] }
    },
    {
      id: 'letter-smp-to-delete',
      unitId: 'smp',
      title: 'Akan Dihapus Admin',
      updatedAt: oldIso
    }
  ]);

  const editedVault = [
    {
      id: 'letter-shared-tagihan',
      unitId: 'smk',
      title: 'Tagihan Revisi Langsung',
      updatedAt: newIso,
      pendingVaultSync: true,
      document: { blocks: [{ type: 'paragraph', text: 'Pembayaran secara langsung paling lambat 31 Desember 2026' }] }
    },
    {
      id: 'letter-save-as-copy',
      unitId: 'smk',
      title: 'Tagihan Revisi (Salinan Save As)',
      updatedAt: newIso,
      document: { blocks: [{ type: 'paragraph', text: 'Salinan mandiri hasil Save As' }] }
    }
  ];
  const gzipVaultB64 = zlib.gzipSync(Buffer.from(JSON.stringify(editedVault), 'utf8')).toString('base64');

  const failingGasFetch = async () => new Response('GAS Timeout', { status: 504 });
  const saveRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'save_state',
    token: adminLogin.json.token,
    fetchImpl: failingGasFetch,
    body: {
      unit: 'smk',
      replaceLetterVault: true,
      compressedLetterVaultGzipB64: gzipVaultB64,
      deletedIds: ['letter-smp-to-delete'],
      syncDriveItem: {
        type: 'vault',
        item: { id: 'letter-shared-tagihan', title: 'Tagihan Revisi Langsung' }
      }
    }
  });
  assert.equal(saveRes.status, 200, 'save_state wajib sukses saat GAS Drive error/timeout');
  const saveJson = await saveRes.json();
  assert.ok(saveJson.savedKeys.includes('letterVault'));

  // Pastikan pendingVaultSync dibersihkan di server dan perubahan + Save As tersimpan di Blobs
  const storedSmkVault = await wsStore.get('u_smk__data_letter_vault', { type: 'json' });
  const savedEdited = storedSmkVault.find(v => v.id === 'letter-shared-tagihan');
  const savedCopy = storedSmkVault.find(v => v.id === 'letter-save-as-copy');
  assert.equal(savedEdited.pendingVaultSync, undefined);
  assert.equal(savedEdited.document.blocks[0].text, 'Pembayaran secara langsung paling lambat 31 Desember 2026');
  assert.ok(savedCopy, 'Save As wajib tersimpan di server');

  // Seed kembali entri SMP lama seolah-olah unit SMP tertinggal di belakang, lalu pastikan bootstrap memenangkan updatedAt terbaru
  await wsStore.setJSON('u_smp__data_letter_vault', [
    {
      id: 'letter-shared-tagihan',
      unitId: 'smp',
      title: 'Tagihan Versi Lama Banget',
      updatedAt: '2026-11-27T01:00:00.000Z',
      document: { blocks: [{ type: 'paragraph', text: 'Versi usang SMP' }] }
    }
  ]);

  const bootJson = await (await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'bootstrap',
    query: { unit: 'smk' },
    token: adminLogin.json.token
  })).json();
  const resolved = bootJson.workspace.letterVault.find(v => v.id === 'letter-shared-tagihan');
  assert.equal(resolved.title, 'Tagihan Revisi Langsung', 'Bootstrap mergedVault tidak boleh menimpa edit terbaru dengan versi SMP yang lebih lama');
  assert.ok(!bootJson.workspace.letterVault.some(v => v.id === 'letter-smp-to-delete'), 'Item yang dihapus Admin tidak boleh muncul kembali');
});

test('Integrasi SIMDIK Core & Proteksi Akun Bawaan: Super Admin/Kepsek/TU bawaan tetap utuh, SSO Guru/Kepsek jalan, Siswa diblokir, & Data Siswa/Guru/Rombel sinkron', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();

  const mockSimdikFetch = async (urlStr, opts = {}) => {
    const u = new URL(urlStr);
    const apiKey = opts.headers?.['x-api-key'] || '';
    if (apiKey !== 'mock_simdik_key_2026') {
      return new Response(JSON.stringify({ ok: false, error: 'API key tidak valid.' }), { status: 401 });
    }
    if (u.pathname === '/api/external/students') {
      return new Response(JSON.stringify({
        ok: true,
        meta: { total: 2, page: 1, limit: 500, totalPages: 1 },
        students: [
          {
            id: 'stu-1',
            nis: '2526011078',
            nisn: '00812345',
            name: 'MANZALIA',
            isActive: true,
            gender: 'P',
            pob: 'Garut',
            dob: '2008-05-12T00:00:00.000Z',
            fatherName: 'Ahmad',
            address: 'Cibiuk, Garut',
            academicYear: '2026/2027',
            rombel: { id: 'rom-1', name: 'XII DKV Ganjil 2026/2027', className: 'XII DKV', schoolLevel: 'SMK', majorCode: 'DKV', majorName: 'Desian Komunikasi Visual', homeroomTeacher: 'Taufik Dwi Setyo Ramadhan' }
          },
          {
            id: 'stu-2',
            nis: '2526009001',
            name: 'Siswa Alumni',
            isActive: false,
            academicYear: '2025/2026',
            rombel: { id: 'rom-old', name: 'IX A', className: 'IX A', schoolLevel: 'SMP' }
          }
        ]
      }), { status: 200 });
    }
    if (u.pathname === '/api/external/teachers') {
      return new Response(JSON.stringify({
        ok: true,
        meta: { total: 3, page: 1, limit: 200, totalPages: 1 },
        teachers: [
          { id: 't-admin', username: 'admin', name: 'admin', role: 'ADMIN', isActive: true },
          { id: 't-amu', userId: 'u-amu', username: 'amu@gmail.com', name: 'Amu Nazmudin, S.Kom', role: 'STAFF', jabatan: 'Tata Usaha', nip: '198706175299', isActive: true, homeroomRombels: [] },
          { id: 't-yang', userId: 'u-yang', username: 'yangyangbudiman', name: 'Yangyang Budiman, S.Pd', role: 'KEPSEK', jabatan: 'Kepala Sekolah', nip: '198108258488', isActive: true, homeroomRombels: [] }
        ]
      }), { status: 200 });
    }
    if (u.pathname === '/api/external/rombels') {
      return new Response(JSON.stringify({
        ok: true,
        total: 1,
        rombels: [
          { id: 'rom-1', name: 'XII DKV Ganjil 2026/2027', className: 'XII DKV', schoolLevel: 'SMK', majorCode: 'DKV', majorName: 'Desian Komunikasi Visual', semester: 'Ganjil 2026/2027', isActiveSemester: true, studentCount: 34, homeroomTeacher: { id: 't-1', name: 'admin' } }
        ]
      }), { status: 200 });
    }
    if (u.pathname === '/api/external/auth/login' && opts.method === 'POST') {
      const body = JSON.parse(opts.body || '{}');
      if (body.identifier === 'admin' && body.password === 'SimdikAdminPass!') {
        return new Response(JSON.stringify({ ok: true, user: { id: 'u-adm', username: 'admin', name: 'admin', role: 'ADMIN' } }), { status: 200 });
      }
      if (body.identifier === 'amu@gmail.com' && body.password === 'SimdikStaff#1') {
        return new Response(JSON.stringify({ ok: true, user: { id: 'u-amu', username: 'amu@gmail.com', name: 'Amu Nazmudin, S.Kom', role: 'STAFF' } }), { status: 200 });
      }
      if (body.identifier === 'yangyangbudiman' && body.password === 'SimdikKepsek#1') {
        return new Response(JSON.stringify({ ok: true, user: { id: 'u-yang', username: 'yangyangbudiman', name: 'Yangyang Budiman, S.Pd', role: 'KEPSEK' } }), { status: 200 });
      }
      if (body.identifier === '2526011078' && body.password === 'PassSiswa') {
        return new Response(JSON.stringify({ ok: true, user: { id: 'stu-1', username: '2526011078', nis: '2526011078', name: 'MANZALIA', role: 'STUDENT' } }), { status: 200 });
      }
      return new Response(JSON.stringify({ ok: false, error: 'Kredensial salah.' }), { status: 401 });
    }
    return new Response('Not found', { status: 404 });
  };

  // 1. Login Super Admin bawaan sistem & aktifkan API Core SIMDIK
  const superLogin = await loginAs(wsStore, verifyStore, 'admin', 'TestAdmin#Pass1');
  assert.equal(superLogin.status, 200);
  assert.equal(superLogin.json.user.isSuperAdmin, true);
  assert.equal(superLogin.json.user.isBuiltInAccount, true);

  const cfgRes = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'configure_simdik',
    token: superLogin.json.token,
    fetchImpl: mockSimdikFetch,
    body: { baseUrl: 'https://app.al-hawari.sch.id', apiKey: 'mock_simdik_key_2026', ssoEnabled: true }
  });
  assert.equal(cfgRes.status, 200);
  const cfgJson = await cfgRes.json();
  assert.equal(cfgJson.simdikStatus.configured, true);
  assert.equal(cfgJson.counts.activeStudents, 1);

  // 2. Akun bawaan kepsek & tu tetap bisa login normal dengan password sistem lokal
  const kepsekBuiltin = await loginAs(wsStore, verifyStore, 'kepsek', 'TestKepsek#Pass2');
  assert.equal(kepsekBuiltin.status, 200);
  const tuBuiltin = await loginAs(wsStore, verifyStore, 'tu', 'TestTu#Pass3');
  assert.equal(tuBuiltin.status, 200);

  // 3. Password eksternal SIMDIK 'admin' TIDAK BOLEH menembus / mengambil alih akun Super Admin lokal!
  const hijackAttempt = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'login',
    fetchImpl: mockSimdikFetch,
    body: { username: 'admin', password: 'SimdikAdminPass!' }
  });
  assert.equal(hijackAttempt.status, 401, 'Super Admin lokal tidak boleh ditembus oleh password admin eksternal SIMDIK');

  // 4. Super Admin & akun bawaan tidak dapat dihapus; Super Admin tidak dapat dinonaktifkan
  const delSuper = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'manage_users',
    token: superLogin.json.token,
    body: { op: 'delete', targetUserId: 'usr_admin_1' }
  });
  assert.equal(delSuper.status, 403);
  const delKepsek = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'manage_users',
    token: superLogin.json.token,
    body: { op: 'delete', targetUserId: 'usr_kepsek_1' }
  });
  assert.equal(delKepsek.status, 403);
  const disableSuper = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'manage_users',
    token: superLogin.json.token,
    body: { op: 'update', targetUserId: 'usr_admin_1', active: false }
  });
  assert.equal(disableSuper.status, 403);

  // 5. Login SSO SIMDIK untuk Staf TU & Kepala Sekolah SMP berhasil, sedangkan Siswa diblokir (403)
  const studentBlocked = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'login',
    fetchImpl: mockSimdikFetch,
    body: { username: '2526011078', password: 'PassSiswa' }
  });
  assert.equal(studentBlocked.status, 403);

  const staffSsoRes = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'login',
    fetchImpl: mockSimdikFetch,
    body: { username: 'amu@gmail.com', password: 'SimdikStaff#1' }
  });
  assert.equal(staffSsoRes.status, 200);
  const staffSsoJson = await staffSsoRes.json();
  assert.equal(staffSsoJson.user.role, 'tu');
  assert.equal(staffSsoJson.user.authSource, 'simdik_sso');
  assert.equal(staffSsoJson.user.nip, '198706175299');

  const kepsekSsoRes = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'login',
    fetchImpl: mockSimdikFetch,
    body: { username: 'yangyangbudiman', password: 'SimdikKepsek#1' }
  });
  assert.equal(kepsekSsoRes.status, 200);
  const kepsekSsoJson = await kepsekSsoRes.json();
  assert.equal(kepsekSsoJson.user.role, 'kepsek');
  assert.equal(kepsekSsoJson.unitId, 'smp');

  // 6. Super Admin memegang kendali penuh atas akun SSO: bisa set PIN lokal & bisa menonaktifkan aksesnya!
  const setPinRes = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'manage_users',
    token: superLogin.json.token,
    body: { op: 'update', targetUserId: staffSsoJson.user.id, newPassword: 'PinSuperAdmin#99' }
  });
  assert.equal(setPinRes.status, 200);
  const loginWithLocalPin = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'login',
    fetchImpl: mockSimdikFetch,
    body: { username: 'amu@gmail.com', password: 'PinSuperAdmin#99' }
  });
  assert.equal(loginWithLocalPin.status, 200, 'PIN lokal dari Super Admin berlaku penuh');

  await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'manage_users',
    token: superLogin.json.token,
    body: { op: 'update', targetUserId: staffSsoJson.user.id, active: false }
  });
  const blockedBySuperAdmin = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'login',
    fetchImpl: mockSimdikFetch,
    body: { username: 'amu@gmail.com', password: 'SimdikStaff#1' }
  });
  assert.equal(blockedBySuperAdmin.status, 403, 'Akun SSO yang dinonaktifkan Super Admin wajib ditolak meski password SIMDIK benar');

  // 7. Endpoint GET siswa aktif, rombel, & sync direktori guru berjalan bersih
  const stuRes = await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'simdik_students',
    query: { activeOnly: 'true', schoolLevel: 'SMK' },
    token: superLogin.json.token,
    fetchImpl: mockSimdikFetch
  });
  assert.equal(stuRes.status, 200);
  const stuJson = await stuRes.json();
  assert.equal(stuJson.students.length, 1);
  assert.equal(stuJson.students[0].majorName, 'Desain Komunikasi Visual', 'Typo Desian otomatis diperbaiki');
  assert.equal(stuJson.students[0].ttl, 'Garut, 12 Mei 2008');

  const syncDirRes = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'sync_simdik_directory',
    token: superLogin.json.token,
    fetchImpl: mockSimdikFetch,
    body: { unit: 'smk' }
  });
  assert.equal(syncDirRes.status, 200);
  const syncDirJson = await syncDirRes.json();
  assert.ok(syncDirJson.staffDirectory.some(t => t.name.includes('Amu Nazmudin') && t.nip === '198706175299'));
  assert.ok(!syncDirJson.staffDirectory.some(t => t.name === 'admin'), 'Akun teknis murni admin tidak masuk daftar guru surat');
});

test('Prioritas 1 Cloud Sync: Save Private Workspace gzip/chunking anti-413 & Vault external detail lazy hydration', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();

  const bootAdmin = await loginAs(wsStore, verifyStore, 'admin', 'TestAdmin#Pass1');
  assert.equal(bootAdmin.status, 200);
  const adminToken = bootAdmin.json.token;

  // 1. Uji eksternalisasi letterVault berat ke blob terpisah + lazy hydration via get_vault_detail + delete cleanup
  const heavyBlocks = Array.from({ length: 140 }, (_, i) => ({
    type: 'paragraph',
    runs: [{ text: `Paragraf panjang isi dokumen gudang surat baris ke-${i + 1} `.repeat(4) }]
  }));
  const heavyDocModel = {
    meta: { title: 'Dokumen Berat Gudang' },
    blocks: heavyBlocks
  };
  const heavyHtml = `<p>${'Konten HTML surat panjang sekali untuk menguji external detail. '.repeat(450)}</p>`;

  const saveVaultRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'save_state',
    token: adminToken,
    body: {
      unit: 'smk',
      replaceLetterVault: true,
      letterVault: [
        {
          id: 'vault-heavy-1',
          unitId: 'smk',
          name: 'Surat Tugas Berat',
          category: 'Tugas',
          sourceCanvas: 'smart-word',
          document: heavyDocModel,
          smartPagesSnapshot: {
            pages: [{ id: 'sp-1', html: heavyHtml, isManualBreak: false }],
            schoolProfile: {
              unitId: 'smk',
              schoolName: 'SMK IT Al-Hawari',
              kopImage: 'data:image/png;base64,' + 'A'.repeat(12000)
            }
          },
          updatedAt: Date.now()
        }
      ]
    }
  });
  assert.equal(saveVaultRes.status, 200);

  // Bootstrap harus mengembalikan ringkasan ringan dengan hasExternalDetail=true (tanpa blok raksasa)
  const bootAfter = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'bootstrap',
    query: { unit: 'smk' },
    token: adminToken
  });
  assert.equal(bootAfter.status, 200);
  const bootAfterJson = await bootAfter.json();
  const vaultSummary = (bootAfterJson.workspace?.letterVault || []).find(v => v.id === 'vault-heavy-1');
  assert.ok(vaultSummary, 'Entri gudang harus muncul di bootstrap');
  assert.equal(vaultSummary.hasExternalDetail, true, 'Entri gudang berat harus ditandai hasExternalDetail=true');
  assert.ok(!vaultSummary.smartPagesSnapshot, 'Ringkasan bootstrap tidak boleh membebani payload dengan smartPagesSnapshot raksasa');

  // Lazy fetch detail via action=get_vault_detail mengembalikan isi penuh
  const detailRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'get_vault_detail',
    query: { unit: 'smk', id: 'vault-heavy-1' },
    token: adminToken
  });
  assert.equal(detailRes.status, 200);
  const detailJson = await detailRes.json();
  assert.equal(detailJson.item?.id, 'vault-heavy-1');
  assert.equal(detailJson.item?.document?.blocks?.length, 140);
  assert.ok(detailJson.item?.smartPagesSnapshot?.pages?.[0]?.html?.includes('Konten HTML surat panjang'));

  // Hapus via deletedIds wajib menghapus blob external juga
  const delRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'save_state',
    token: adminToken,
    body: {
      unit: 'smk',
      replaceLetterVault: true,
      letterVault: [],
      deletedIds: ['vault-heavy-1']
    }
  });
  assert.equal(delRes.status, 200);
  const detailAfterDel = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'get_vault_detail',
    query: { unit: 'smk', id: 'vault-heavy-1' },
    token: adminToken
  });
  assert.equal(detailAfterDel.status, 404);

  // 2. Uji save_private_workspace dengan gzip + upload chunked agar kebal HTTP 413 Payload Too Large
  const largeSnap = {
    unitId: 'smk',
    smartDocument: {
      meta: { title: 'Draf Pribadi Panjang' },
      pages: [{ id: 'p1', html: `<p>${'Draf pribadi yang panjang dan kaya konten. '.repeat(250)}</p>` }],
      schoolProfile: {
        unitId: 'smk',
        schoolName: 'SMK IT Al-Hawari',
        kopImage: 'data:image/png;base64,' + 'K'.repeat(50000)
      }
    },
    chatSessions: Array.from({ length: 55 }, (_, i) => ({
      id: `chat-${i}`,
      title: `Sesi ${i}`,
      updatedAt: Date.now() - i * 1000,
      messages: Array.from({ length: 35 }, (__, j) => ({ role: 'user', content: `Pesan ${j}` }))
    }))
  };
  const gzBuf = zlib.gzipSync(Buffer.from(JSON.stringify(largeSnap), 'utf8'));
  const gzB64 = gzBuf.toString('base64');
  const mid = Math.ceil(gzB64.length / 2);
  const uploadId = 'up_test_chunk_1';

  const ch1 = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'upload_incoming_chunk',
    token: adminToken,
    body: {
      unit: 'smk',
      uploadId,
      chunkIndex: 0,
      totalChunks: 2,
      chunkData: gzB64.slice(0, mid)
    }
  });
  assert.equal(ch1.status, 200);
  const ch1Json = await ch1.json();
  assert.equal(ch1Json.ok, true);

  const ch2 = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'upload_incoming_chunk',
    token: adminToken,
    body: {
      unit: 'smk',
      uploadId,
      chunkIndex: 1,
      totalChunks: 2,
      chunkData: gzB64.slice(mid)
    }
  });
  assert.equal(ch2.status, 200);
  const ch2Json = await ch2.json();
  assert.equal(ch2Json.ok, true);

  const savePrivRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'save_private_workspace',
    token: adminToken,
    body: {
      unit: 'smk',
      privateWorkspaceUploadId: uploadId,
      privateWorkspaceTotalChunks: 2,
      privateWorkspaceEncoding: 'gzip_b64'
    }
  });
  assert.equal(savePrivRes.status, 200);
  const savePrivJson = await savePrivRes.json();
  assert.equal(savePrivJson.ok, true);

  // Verifikasi kopImage raksasa ter-strip di penyimpanan pribadi & chatSessions diringkas ke max 40 sesi / 30 pesan
  const bootPrivate = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'bootstrap',
    query: { unit: 'smk' },
    token: adminToken
  });
  assert.equal(bootPrivate.status, 200);
  const bootPrivateJson = await bootPrivate.json();
  const loadedPriv = bootPrivateJson.privateWorkspace;
  assert.ok(loadedPriv?.smartDocument, 'Private workspace harus tersimpan & terbaca kembali');
  assert.ok(!loadedPriv.smartDocument.schoolProfile?.kopImage, 'Base64 kopImage duplikat wajib dibersihkan di penyimpanan cloud');
  assert.ok(loadedPriv.chatSessions.length <= 40, 'Chat sessions wajib dibatasi maksimal 40 sesi terbaru');
  assert.ok(loadedPriv.chatSessions[0].messages.length <= 30, 'Tiap sesi chat dibatasi maksimal 30 pesan terbaru');
});

test('Prioritas 3 Backup & Restore Cloud 1-Klik: RBAC Admin-only, integritas SHA-256, & migrasi penuh ke store kosong', async () => {
  const wsStore1 = createMockBlobStore();
  const verifyStore1 = createMockBlobStore();

  const adminLogin = await loginAs(wsStore1, verifyStore1, 'admin', 'TestAdmin#Pass1');
  const tuLogin = await loginAs(wsStore1, verifyStore1, 'tu', 'TestTu#Pass3');
  assert.equal(adminLogin.status, 200);
  assert.equal(tuLogin.status, 200);

  // Isi data di unit SMK & SMP
  const heavyDoc = {
    meta: { title: 'Surat Backup Heavy' },
    blocks: Array.from({ length: 120 }, (_, i) => ({ type: 'paragraph', runs: [{ text: `Konten penting backup #${i}` }] }))
  };
  await callWorkspace({
    wsStore: wsStore1,
    verifyStore: verifyStore1,
    method: 'POST',
    action: 'save_state',
    token: adminLogin.json.token,
    body: {
      unit: 'smk',
      replaceLetterVault: true,
      letterVault: [{
        id: 'vault-bak-1',
        unitId: 'smk',
        name: 'Template Backup SMK',
        document: heavyDoc,
        smartPagesSnapshot: { pages: [{ id: 'p1', html: `<p>${'Data cadangan penting '.repeat(400)}</p>` }] },
        updatedAt: Date.now()
      }]
    }
  });
  await callWorkspace({
    wsStore: wsStore1,
    verifyStore: verifyStore1,
    method: 'POST',
    action: 'save_state',
    token: adminLogin.json.token,
    body: {
      unit: 'smp',
      replaceLetterVault: true,
      letterVault: [{
        id: 'vault-bak-smp',
        unitId: 'smp',
        name: 'Template Backup SMP',
        document: { meta: { title: 'SMP Doc' }, blocks: [{ type: 'paragraph', runs: [{ text: 'Isi SMP' }] }] },
        updatedAt: Date.now()
      }]
    }
  });

  // TU wajib ditolak saat mencoba export_backup (403)
  const tuExportTry = await callWorkspace({
    wsStore: wsStore1,
    verifyStore: verifyStore1,
    method: 'GET',
    action: 'export_backup',
    token: tuLogin.json.token
  });
  assert.equal(tuExportTry.status, 403);

  // Admin mengunduh backup terkompresi
  const expRes = await callWorkspace({
    wsStore: wsStore1,
    verifyStore: verifyStore1,
    method: 'GET',
    action: 'export_backup',
    token: adminLogin.json.token
  });
  assert.equal(expRes.status, 200);
  const expJson = await expRes.json();
  assert.equal(expJson.ok, true);
  assert.equal(expJson.format, 'alhawari-cloud-backup-v1');
  assert.ok(expJson.compressedBackupGzipB64 && expJson.checksumSha256);

  // Pulihkan ke BlobStore yang benar-benar baru / kosong (simulasi migrasi server baru / VPS)
  const wsStore2 = createMockBlobStore();
  const verifyStore2 = createMockBlobStore();

  // Login admin di server tujuan baru untuk mendapat token sesi
  const adminLogin2 = await loginAs(wsStore2, verifyStore2, 'admin', 'TestAdmin#Pass1');
  assert.equal(adminLogin2.status, 200);

  // Uji penolakan checksum palsu/rusak
  const unzippedObj = JSON.parse(zlib.gunzipSync(Buffer.from(expJson.compressedBackupGzipB64, 'base64')).toString('utf8'));
  const tamperedRes = await callWorkspace({
    wsStore: wsStore2,
    verifyStore: verifyStore2,
    method: 'POST',
    action: 'restore_backup',
    token: adminLogin2.json.token,
    body: {
      backup: {
        ...unzippedObj,
        checksumSha256: 'deadbeef_corrupted_hash'
      }
    }
  });
  assert.equal(tamperedRes.status, 400);

  // Uji restore asli via payload gzip
  const restRes = await callWorkspace({
    wsStore: wsStore2,
    verifyStore: verifyStore2,
    method: 'POST',
    action: 'restore_backup',
    token: adminLogin2.json.token,
    body: {
      compressedBackupGzipB64: expJson.compressedBackupGzipB64
    }
  });
  assert.equal(restRes.status, 200);
  const restJson = await restRes.json();
  assert.equal(restJson.ok, true);
  assert.equal(restJson.stats.unitsRestored, 2);

  // Verifikasi detail gudang berat SMK + data SMP telah pulih 100% di store baru
  const restoredSmkDetail = await callWorkspace({
    wsStore: wsStore2,
    verifyStore: verifyStore2,
    method: 'GET',
    action: 'get_vault_detail',
    query: { unit: 'smk', id: 'vault-bak-1' },
    token: adminLogin2.json.token
  });
  assert.equal(restoredSmkDetail.status, 200);
  const restoredSmkJson = await restoredSmkDetail.json();
  assert.equal(restoredSmkJson.item?.document?.blocks?.length, 120);

  const restoredSmpBoot = await callWorkspace({
    wsStore: wsStore2,
    verifyStore: verifyStore2,
    method: 'GET',
    action: 'bootstrap',
    query: { unit: 'smp' },
    token: adminLogin2.json.token
  });
  assert.equal(restoredSmpBoot.status, 200);
  const restoredSmpJson = await restoredSmpBoot.json();
  assert.ok((restoredSmpJson.workspace?.letterVault || []).some(v => v.id === 'vault-bak-smp'));
});

test('Word Pro QR Sync: posisi/ukuran/hideCaption QR yang diedit sesudah Sahkan tersinkron ke Surat Keluar & Cloud', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();

  const adminLogin = await loginAs(wsStore, verifyStore, 'admin', 'TestAdmin#Pass1');
  assert.equal(adminLogin.status, 200);

  const recRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_outgoing',
    token: adminLogin.json.token,
    body: {
      unit: 'smk',
      authorizeSah: true,
      signerRole: 'kepala_sekolah',
      entry: {
        id: 'out-qr-sync-1',
        nomorSurat: '421.3/002/PGL.SMKITA/XII/2026',
        title: 'SURAT PERINGATAN PERTAMA (SP 1)',
        recipientName: 'Ujang',
        qrPlacement: {
          pageIndex: 0,
          xPct: 68,
          yPct: 64,
          sizePx: 86,
          showCaption: true,
          customPositioned: false
        },
        documentSnapshot: {
          meta: { title: 'SP 1' },
          blocks: [{ type: 'paragraph', runs: [{ text: 'Isi surat.' }] }]
        }
      },
      verificationPayload: {
        verificationId: 'SMKIT-2026-SP1-QRSYNC01',
        verificationUrl: 'https://example.netlify.app/?v=SMKIT-2026-SP1-QRSYNC01',
        signerRole: 'kepala_sekolah',
        signerTitle: 'Kepala Sekolah',
        signerName: 'Dian Nurhamdani, S.Pd.'
      }
    }
  });
  assert.equal(recRes.status, 201);
  const recJson = await recRes.json();

  const customPlacement = {
    pageIndex: 0,
    xPct: 58.4,
    yPct: 59.1,
    sizePx: 108,
    layer: 'front',
    showCaption: false,
    customPositioned: true
  };
  const updRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'update_outgoing_qr',
    token: adminLogin.json.token,
    body: {
      unit: 'smk',
      outgoingId: 'out-qr-sync-1',
      qrPlacement: customPlacement
    }
  });
  assert.equal(updRes.status, 200);
  const updJson = await updRes.json();
  assert.equal(updJson.ok, true);
  assert.equal(updJson.item.qrPlacement.xPct, 58.4);
  assert.equal(updJson.item.qrPlacement.sizePx, 108);
  assert.equal(updJson.item.qrPlacement.showCaption, false);
  assert.equal(updJson.item.documentSnapshot.qrPlacement.showCaption, false);
  assert.equal(updJson.item.nomorSurat, recJson.item.nomorSurat, 'Nomor surat tetap terkunci utuh');

  const bootRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'bootstrap',
    query: { unit: 'smk' },
    token: adminLogin.json.token
  });
  assert.equal(bootRes.status, 200);
  const bootJson = await bootRes.json();
  const bootedOut = (bootJson.workspace?.outgoingLetters || []).find(i => i.id === 'out-qr-sync-1');
  assert.equal(bootedOut?.qrPlacement?.xPct, 58.4);
  assert.equal(bootedOut?.qrPlacement?.sizePx, 108);
  assert.equal(bootedOut?.qrPlacement?.showCaption, false);
  assert.equal(bootedOut?.qrPlacement?.customPositioned, true);

  // Uji Refresh / Ganti Barcode QR Baru via klik kanan (replace_outgoing_qr):
  // QR lama otomatis dicabut di verifyStore, QR baru aktif dengan customPlacement & nomor surat tetap utuh
  const repRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'replace_outgoing_qr',
    token: adminLogin.json.token,
    body: {
      unit: 'smk',
      outgoingId: 'out-qr-sync-1',
      signerRole: 'kepala_sekolah',
      qrPlacement: customPlacement,
      qrDataUrl: 'data:image/png;base64,NEWQR==',
      verificationPayload: {
        verificationId: 'SMKIT-2026-SP1-QRNEW02',
        verificationUrl: 'https://example.netlify.app/?v=SMKIT-2026-SP1-QRNEW02',
        signerRole: 'kepala_sekolah',
        signerTitle: 'Kepala Sekolah',
        signerName: 'Dian Nurhamdani, S.Pd.'
      }
    }
  });
  assert.equal(repRes.status, 200);
  const repJson = await repRes.json();
  assert.equal(repJson.ok, true);
  assert.equal(repJson.item.verificationId, 'SMKIT-2026-SP1-QRNEW02');
  assert.equal(repJson.item.qrPlacement.xPct, 58.4);
  assert.equal(repJson.item.nomorSurat, recJson.item.nomorSurat);

  const oldVerRec = await verifyStore.get('SMKIT-2026-SP1-QRSYNC01', { type: 'json' });
  const newVerRec = await verifyStore.get('SMKIT-2026-SP1-QRNEW02', { type: 'json' });
  assert.equal(oldVerRec?.status, 'revoked', 'QR lama wajib dicabut setelah diganti QR baru');
  assert.equal(newVerRec?.status, 'sah', 'QR baru wajib berstatus SAH');

  // RBAC: TU tanpa izin tidak boleh menghapus barcode/pengesahan milik Kepsek
  const tuLogin = await loginAs(wsStore, verifyStore, 'tu', TEST_ENV.INITIAL_TU_PASSWORD);
  assert.equal(tuLogin.status, 200);
  const tuForbiddenDel = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'delete_outgoing',
    token: tuLogin.json.token,
    body: {
      unit: 'smk',
      outgoingId: 'out-qr-sync-1',
      verificationId: 'SMKIT-2026-SP1-QRNEW02',
      fromQrDelete: true
    }
  });
  assert.equal(tuForbiddenDel.status, 403, 'TU tanpa delegasi/izin cabut tidak boleh hapus pengesahan Kepsek');

  // Admin menghapus barcode & data pengesahan -> terhapus dari OUTGOING_LIST, verifyStore, & sequence dilepas
  const deletedSeqNum = Number(recJson.item.sequenceNumber);
  const delQrRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'delete_outgoing',
    token: adminLogin.json.token,
    body: {
      unit: 'smk',
      outgoingId: 'out-qr-sync-1',
      verificationId: 'SMKIT-2026-SP1-QRNEW02',
      fromQrDelete: true
    }
  });
  assert.equal(delQrRes.status, 200);
  const delQrJson = await delQrRes.json();
  assert.equal(delQrJson.ok, true);
  assert.equal(delQrJson.releasedSequenceNumber, deletedSeqNum, 'Nomor urut surat harus dilepas agar bisa disahkan ulang');

  // Portal verifikasi QR lama tidak lagi ditemukan (404 not_found)
  const verAfterDelRes = await handleVerifyRequest(
    new Request('https://copilot-dokumen-alhawari.netlify.app/verify-letter?v=SMKIT-2026-SP1-QRNEW02'),
    { env: TEST_ENV },
    () => verifyStore
  );
  assert.equal(verAfterDelRes.status, 404, 'Data pengesahan di verifyStore wajib terhapus bersih');

  // Bootstrap tidak lagi memuat arsip yang sudah dihapus
  const bootAfterDel = await (await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'bootstrap',
    query: { unit: 'smk' },
    token: adminLogin.json.token
  })).json();
  assert.equal(
    (bootAfterDel.workspace?.outgoingLetters || []).some(i => i.id === 'out-qr-sync-1'),
    false,
    'Surat Keluar wajib terhapus setelah Hapus Barcode & Data Pengesahan'
  );

  // Setelah dihapus, pengesahan & Barcode QR baru dapat dibuat kembali lagi untuk dokumen tersebut!
  const reAuthRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_outgoing',
    token: adminLogin.json.token,
    body: {
      unit: 'smk',
      authorizeSah: true,
      signerRole: 'kepala_sekolah',
      entry: {
        id: 'out-qr-sync-reauth-1',
        unitId: 'smk',
        year: 2026,
        typeCode: 'PGL',
        nomorSurat: '421.3/001/PGL.SMKITA/XII/2026',
        title: 'SURAT PERINGATAN PERTAMA (RE-SAHKAN)',
        recipientName: 'Ujang'
      },
      verificationPayload: {
        verificationId: 'SMKIT-2026-SP1-REAUTH03',
        verificationUrl: 'https://example.netlify.app/?v=SMKIT-2026-SP1-REAUTH03',
        signerRole: 'kepala_sekolah',
        signerTitle: 'Kepala Sekolah',
        signerName: 'Dian Nurhamdani, S.Pd.'
      }
    }
  });
  assert.equal(reAuthRes.status, 201, 'Setelah dihapus, dokumen harus bisa disahkan ulang');
  const reAuthJson = await reAuthRes.json();
  assert.equal(reAuthJson.item.sequenceNumber, deletedSeqNum, 'Nomor urut yang dilepas dipakai kembali secara berurutan');
  assert.equal(reAuthJson.item.verificationId, 'SMKIT-2026-SP1-REAUTH03');
  const reAuthVer = await verifyStore.get('SMKIT-2026-SP1-REAUTH03', { type: 'json' });
  assert.equal(reAuthVer?.status, 'sah', 'Barcode QR pengesahan baru aktif kembali di portal verifikasi');
});

test('Arsip Surat Keluar PDF Tetap 1:1 (Anti-Rusak): simpan eksternal blob, detail lazy PDF, Drive upload, & hapus bersih', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();
  const gasPayloads = [];
  const mockFetch = async (_url, init) => {
    const parsed = JSON.parse(init.body || '{}');
    gasPayloads.push(parsed);
    return new Response(JSON.stringify({
      ok: true,
      drivePdfFileId: 'drv-pdf-101',
      drivePdfUrl: 'https://drive.google.com/file/d/drv-pdf-101/view',
      driveJsonFileId: 'drv-json-101',
      driveJsonUrl: 'https://drive.google.com/file/d/drv-json-101/view'
    }), { status: 200, headers: { 'Content-Type': 'application/json' } });
  };

  const adminLogin = await loginAs(wsStore, verifyStore, 'admin', TEST_ENV.INITIAL_ADMIN_PASSWORD);
  assert.equal(adminLogin.status, 200);

  const samplePdfB64 = Buffer.from('%PDF-1.4\n%SampleFrozenPdf\n%%EOF', 'utf8').toString('base64');
  const recPdfRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_outgoing',
    token: adminLogin.json.token,
    fetchImpl: mockFetch,
    body: {
      unit: 'smk',
      authorizeSah: true,
      signerRole: 'kepala_sekolah',
      archiveFormat: 'pdf',
      pdfBase64: samplePdfB64,
      archivedPdfMeta: {
        fileName: '001_PGL_Ujang_PDF11.pdf',
        pageCount: 2,
        sizeBytes: 34560
      },
      entry: {
        id: 'out-pdf-archive-1',
        unitId: 'smk',
        year: 2026,
        typeCode: 'PGL',
        nomorSurat: '421.3/001/PGL.SMKITA/XII/2026',
        title: 'SURAT PERINGATAN (ARSIP PDF 1:1)',
        recipientName: 'Ujang'
      },
      verificationPayload: {
        verificationId: 'SMKIT-2026-PDF-ARC001',
        verificationUrl: 'https://example.netlify.app/?v=SMKIT-2026-PDF-ARC001',
        signerRole: 'kepala_sekolah',
        signerTitle: 'Kepala Sekolah',
        signerName: 'Dian Nurhamdani, S.Pd.'
      }
    }
  });
  assert.equal(recPdfRes.status, 201);
  const recPdfJson = await recPdfRes.json();
  assert.equal(recPdfJson.item.archiveFormat, 'pdf');
  assert.equal(recPdfJson.item.hasArchivedPdf, true);
  assert.equal(recPdfJson.item.archivedPdfFileName, '001_PGL_Ujang_PDF11.pdf');
  assert.equal(recPdfJson.item.drivePdfFileId, 'drv-pdf-101');
  assert.equal(recPdfJson.item.archivedPdfBase64, undefined, 'Base64 PDF tidak boleh membengkak di OUTGOING_LIST');
  assert.equal(gasPayloads[0]?.pdfBase64, samplePdfB64, 'GAS Bridge wajib menerima pdfBase64 untuk arsip Google Drive');

  const detailRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'get_outgoing_detail',
    query: { unit: 'smk', id: 'out-pdf-archive-1' },
    token: adminLogin.json.token
  });
  assert.equal(detailRes.status, 200);
  const detailJson = await detailRes.json();
  assert.equal(detailJson.item.archivedPdfBase64, samplePdfB64, 'get_outgoing_detail wajib mengembalikan PDF 1:1 beku');
  assert.equal(detailJson.item.archivedPdfPageCount, 2);

  // save_outgoing_pdf dapat meng-update PDF pada arsip yang disahkan (mis. setelah ACC Kepsek)
  const updatedPdfB64 = Buffer.from('%PDF-1.4\n%UpdatedAccPdf\n%%EOF', 'utf8').toString('base64');
  const updPdfRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'save_outgoing_pdf',
    token: adminLogin.json.token,
    fetchImpl: mockFetch,
    body: {
      unit: 'smk',
      outgoingId: 'out-pdf-archive-1',
      pdfBase64: updatedPdfB64,
      archivedPdfMeta: { fileName: '001_PGL_ACC.pdf', pageCount: 3, sizeBytes: 42000 }
    }
  });
  assert.equal(updPdfRes.status, 200);
  const updPdfJson = await updPdfRes.json();
  assert.equal(updPdfJson.item.archivedPdfPageCount, 3);

  // Hapus arsip Surat Keluar turut menghapus blob PDF eksternalnya
  const delRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'delete_outgoing',
    token: adminLogin.json.token,
    body: { unit: 'smk', outgoingId: 'out-pdf-archive-1', fromQrDelete: true }
  });
  assert.equal(delRes.status, 200);
  const leftoverPdfBlob = await wsStore.get('u_smk__out_pdf_out-pdf-archive-1', { type: 'json' });
  assert.equal(leftoverPdfBlob, null, 'Blob PDF eksternal wajib ikut terhapus saat Surat Keluar dihapus');
});
