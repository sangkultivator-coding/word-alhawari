import test from 'node:test';
import assert from 'node:assert/strict';

import {
  CASE_LETTER_PRESETS,
  buildCaseFollowUpDocModel,
  buildMonthlyCaseReportCsv,
  buildMonthlyCaseReportDocModel,
  buildPrintableMonthlyCaseHtml,
  computeStudentCaseStats,
  filterAndSortStudentCases,
  groupCasesByStudent
} from '../js/letters/studentCases.js';
import {
  canAccessStudentCases,
  canDeleteStudentCase,
  canIssueOfficialCaseLetter,
  getRoleLabel,
  isWalasUser
} from '../js/auth/permissions.js';
import { validateDocument } from '../js/model/schema.js';
import { handleWorkspaceRequest } from '../netlify/functions/workspace.mjs';

function createMockBlobStore() {
  const data = new Map();
  return {
    async get(key, opts = {}) {
      if (!data.has(key)) return null;
      const val = data.get(key);
      if (opts.type === 'json') return JSON.parse(JSON.stringify(val));
      return typeof val === 'string' ? val : JSON.stringify(val);
    },
    async setJSON(key, value, opts = {}) {
      if (opts.onlyIfNew && data.has(key)) return { modified: false };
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
  INITIAL_TU_PASSWORD: 'TestTu#Pass3'
};

async function callWorkspace({ wsStore, verifyStore, method = 'GET', action = '', query = null, token = '', body = null }) {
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
  const res = await handleWorkspaceRequest(req, {
    workspaceStoreFactory: () => wsStore,
    verificationStoreFactory: () => verifyStore,
    env: TEST_ENV,
    fetchImpl: async () => new Response(JSON.stringify({ ok: false }), { status: 404 })
  });
  return { status: res.status, json: await res.json() };
}

const SAMPLE_CASES = [
  {
    id: 'case-1',
    caseCode: 'KS-001/2026',
    unitId: 'smk',
    studentId: 'stu-1',
    studentName: 'Ahmad Fauzi',
    studentNis: '12345',
    studentClass: 'X DKV 1',
    homeroomTeacher: 'Ibu Rina',
    parentName: 'Bambang Sudarsono',
    parentPhone: '08123456789',
    incidentDate: '2026-12-05',
    category: 'Absensi / Terlambat / Bolos',
    severity: 'sedang',
    status: 'pembinaan',
    chronology: 'Terlambat hadir lebih dari 3 kali dalam dua pekan terakhir.',
    handlingPlan: 'Pembinaan wali kelas dan konfirmasi orang tua.',
    leadershipDirective: 'Wajib menghadap Waka Kesiswaan hari Senin pukul 08.00 WIB.',
    createdBy: 'walas_dkv1'
  },
  {
    id: 'case-2',
    caseCode: 'KS-002/2026',
    unitId: 'smp',
    studentId: 'stu-2',
    studentName: 'Nadia Putri',
    studentNis: '22011',
    studentClass: 'VIII A',
    incidentDate: '2026-12-10',
    category: 'Kedisiplinan / Tata Tertib',
    severity: 'berat',
    status: 'selesai',
    chronology: 'Terlibat perselisihan di lingkungan sekolah.',
    linkedLetters: [{ outgoingId: 'out-9', nomorSurat: '421.2/009/SP.SMPITA/XII/2026', title: 'SP-1' }],
    createdBy: 'tu'
  }
];

test('RBAC helper untuk peran walas berfungsi tepat', () => {
  const walas = { id: 'u1', username: 'walas_dkv1', role: 'walas', active: true, assignedClass: 'X DKV 1' };
  const tu = { id: 'u2', username: 'tu', role: 'tu', active: true };
  assert.equal(getRoleLabel('walas'), 'Wali Kelas');
  assert.equal(isWalasUser(walas), true);
  assert.equal(isWalasUser(tu), false);
  assert.equal(canAccessStudentCases(walas), true);
  assert.equal(canIssueOfficialCaseLetter(walas), false);
  assert.equal(canIssueOfficialCaseLetter(tu), true);
  assert.equal(canDeleteStudentCase(walas, { createdBy: 'walas_dkv1' }), true);
  assert.equal(canDeleteStudentCase(walas, { createdBy: 'tu' }), false);
});

test('filterAndSortStudentCases, groupCasesByStudent, & computeStudentCaseStats menghitung tanpa sistem poin', () => {
  const stats = computeStudentCaseStats(SAMPLE_CASES);
  assert.equal(stats.total, 2);
  assert.equal(stats.sedang, 1);
  assert.equal(stats.berat, 1);
  assert.equal(stats.active, 1);
  assert.equal(stats.selesai, 1);
  assert.equal(stats.withLetters, 1);

  const fuzzyHit = filterAndSortStudentCases(SAMPLE_CASES, { query: 'ahmad fauzi dkv' });
  assert.equal(fuzzyHit.length, 1);
  assert.equal(fuzzyHit[0].id, 'case-1');

  const groups = groupCasesByStudent(SAMPLE_CASES);
  assert.equal(groups.length, 2);
  assert.equal(groups[0].studentName, 'Nadia Putri'); // tingkat berat prioritas pertama
});

test('buildCaseFollowUpDocModel menghasilkan Document Model valid di semua preset ketentuan Kepsek/Kesiswaan', () => {
  const school = {
    unitId: 'smk',
    schoolName: 'SMK IT Al-Hawari',
    schoolCode: 'SMKITA',
    city: 'Garut',
    principalTitle: 'Kepala Sekolah',
    principalName: 'Dian Nurhamdani, S.Pd.'
  };
  for (const preset of CASE_LETTER_PRESETS) {
    const doc = buildCaseFollowUpDocModel(SAMPLE_CASES[0], {
      schoolProfile: school,
      presetId: preset.id,
      directiveSource: 'Kepala Sekolah & Bidang Kesiswaan',
      directiveText: 'Siswa dan orang tua hadir untuk pembinaan dan menandatangani surat komitmen.',
      meetingSchedule: 'Senin, 22 Desember 2026 pukul 09.00 WIB'
    });
    const res = validateDocument(doc);
    assert.equal(res.valid, true, `Preset ${preset.id} gagal validasi schema: ${res.errors.join('; ')}`);
  }
});

test('buildMonthlyCaseReportDocModel, CSV & HTML print laporan bulanan Wali Kelas valid & aman XSS', () => {
  const xssCases = [
    ...SAMPLE_CASES,
    {
      id: 'case-xss',
      caseCode: 'KS-003/2026',
      unitId: 'smk',
      studentName: '<script>alert(99)</script>',
      studentClass: 'X DKV 1',
      incidentDate: '2026-12-12',
      category: 'Akademik & Tugas',
      severity: 'ringan',
      status: 'baru',
      chronology: 'Tidak mengumpulkan tugas praktik.'
    }
  ];
  const school = { unitId: 'smk', schoolName: 'SMK IT Al-Hawari', city: 'Garut', principalName: 'Dian Nurhamdani, S.Pd.' };
  const doc = buildMonthlyCaseReportDocModel(xssCases, {
    schoolProfile: school,
    month: '12',
    year: '2026',
    classLabel: 'X DKV 1',
    reporterName: 'Ibu Rina',
    notes: 'Perlu pemantauan rutin kehadiran pagi.'
  });
  const val = validateDocument(doc);
  assert.equal(val.valid, true, `Laporan bulanan gagal validasi: ${val.errors.join('; ')}`);

  const csv = buildMonthlyCaseReportCsv(xssCases, { classLabel: 'X DKV 1' });
  assert.ok(csv.startsWith('\uFEFF'));
  assert.match(csv, /KS-001\/2026/);

  const html = buildPrintableMonthlyCaseHtml(xssCases, { schoolProfile: school, classLabel: 'X DKV 1' });
  assert.ok(!html.includes('<script>alert(99)</script>'));
  assert.ok(html.includes('&lt;script&gt;alert(99)&lt;/script&gt;'));
});

test('Backend RBAC & Cloud Sync: pembuatan akun walas, pencatatan kasus, & isolasi aksi TU terlarang', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();

  // 1. Admin login
  const adminLogin = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'login',
    body: { username: 'admin', password: TEST_ENV.INITIAL_ADMIN_PASSWORD }
  });
  assert.equal(adminLogin.status, 200);
  const adminToken = adminLogin.json.token;

  // 2. Admin membuat akun Wali Kelas (walas)
  const createWalas = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'manage_users', token: adminToken,
    body: {
      op: 'create',
      username: 'walas_xdkv1',
      displayName: 'Ibu Rina (Walas X DKV 1)',
      role: 'walas',
      assignedUnitId: 'smk',
      assignedClass: 'X DKV 1',
      password: 'Walas#Password123'
    }
  });
  assert.equal(createWalas.status, 201);
  assert.equal(createWalas.json.user.role, 'walas');
  assert.equal(createWalas.json.user.assignedClass, 'X DKV 1');

  // 3. Walas login
  const walasLogin = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'login',
    body: { username: 'walas_xdkv1', password: 'Walas#Password123' }
  });
  assert.equal(walasLogin.status, 200);
  assert.equal(walasLogin.json.user.role, 'walas');
  const walasToken = walasLogin.json.token;

  // 4. Walas mencatat kasus siswa -> 200 & tersinkron di bootstrap
  const saveRes = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'save_student_case', token: walasToken,
    body: {
      caseItem: {
        studentName: 'Ahmad Fauzi',
        studentClass: 'X DKV 1',
        severity: 'sedang',
        category: 'Absensi / Terlambat / Bolos',
        chronology: 'Terlambat 4 kali berturut-turut dan perlu pembinaan orang tua.'
      }
    }
  });
  assert.equal(saveRes.status, 200);
  assert.equal(saveRes.json.ok, true);
  assert.equal(saveRes.json.studentCases.length, 1);
  const createdCaseId = saveRes.json.item.id;

  const bootRes = await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'bootstrap', token: walasToken
  });
  assert.equal(bootRes.status, 200);
  assert.equal(bootRes.json.workspace.studentCases.length, 1);

  // 5. Walas diblokir (403) saat mencoba akses manajemen user / hapus surat keluar / sahkan QR
  const blockedManage = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'manage_users', token: walasToken,
    body: { op: 'list' }
  });
  assert.equal(blockedManage.status, 403);

  const blockedDeleteOut = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'delete_outgoing', token: walasToken,
    body: { id: 'out-1' }
  });
  assert.equal(blockedDeleteOut.status, 403);

  // 6. Walas boleh menghapus catatan kasus miliknya sendiri
  const delOwn = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'delete_student_case', token: walasToken,
    body: { caseId: createdCaseId }
  });
  assert.equal(delOwn.status, 200);
  assert.equal(delOwn.json.studentCases.length, 0);
});
