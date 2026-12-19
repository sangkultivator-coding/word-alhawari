import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  CASE_LETTER_PRESETS,
  buildCaseFollowUpDocModel
} from '../js/letters/studentCases.js';
import { computeCorrespondenceAnalytics } from '../js/letters/analytics.js';
import { getDefaultSchoolProfileForUnit } from '../js/letters/schoolProfile.js';
import {
  docModelToSmartPages,
  buildDocModelFromSmartPagesData,
  extractSmartSnapshotFromPages
} from '../js/ui/smartWordCanvas.js';
import { renderDocx } from '../js/docx/render.js';
import { renderDocModelToVectorPdf } from '../js/utils/vectorPdfEngine.js';
import { validateDocument } from '../js/model/schema.js';
import { store } from '../js/state.js';
import {
  OUTLINE_SYSTEM_PROMPT,
  SECTION_SYSTEM_PROMPT,
  REWRITE_SYSTEM_PROMPT,
  buildOutlineUserPrompt,
  buildSectionUserPrompt,
  buildRewriteUserPrompt
} from '../js/ai/prompts.js';
import { handleWorkspaceRequest } from '../netlify/functions/workspace.mjs';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT_DIR = path.resolve(__dirname, '..');

function makeEmptyDoc(title = 'Dokumen Uji') {
  return {
    meta: { title },
    profile: 'suratdinasf4',
    blocks: []
  };
}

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
  AUTH_SESSION_SECRET: 'audit-session-secret-64chars-abcdefghijklmnopqrstuvwxyz123456',
  INITIAL_ADMIN_PASSWORD: 'AuditAdmin#Password1',
  INITIAL_KEPSEK_PASSWORD: 'AuditKepsek#Password2',
  INITIAL_TU_PASSWORD: 'AuditTu#Password3',
  INITIAL_KEPSEK_SMP_PASSWORD: 'AuditKepsekSmp#Password4',
  INITIAL_TU_SMP_PASSWORD: 'AuditTuSmp#Password5'
};

async function callWorkspace({
  wsStore,
  verifyStore,
  method = 'GET',
  action = '',
  query = null,
  token = '',
  body = null,
  fetchImpl = null
}) {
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
    fetchImpl: fetchImpl || (async () => new Response(JSON.stringify({ ok: false }), { status: 404 }))
  });
  return { status: res.status, json: await res.json() };
}

function collectFilesByExtension(dirPath, ext) {
  const out = [];
  for (const entry of fs.readdirSync(dirPath, { withFileTypes: true })) {
    const abs = path.join(dirPath, entry.name);
    if (entry.isDirectory()) {
      out.push(...collectFilesByExtension(abs, ext));
    } else if (entry.isFile() && entry.name.endsWith(ext)) {
      const rel = './' + path.relative(ROOT_DIR, abs).split(path.sep).join('/');
      out.push(rel);
    }
  }
  return out;
}

test('Pipeline Dokumen: metaRows Sifat/Lampiran/Perihal terjaga utuh saat round-trip SmartWordCanvas, DOCX & Vector PDF', async () => {
  const school = getDefaultSchoolProfileForUnit('smk');

  // 1. Surat tindak lanjut kasus siswa (explicit metaRows)
  for (const presetId of ['PGL', 'SP1', 'MUT', 'CUSTOM']) {
    const preset = CASE_LETTER_PRESETS.find(p => p.id === presetId);
    assert.ok(preset, `Preset ${presetId} harus tersedia`);
    const doc = buildCaseFollowUpDocModel({
      id: 'case-rt-1',
      caseCode: 'KS-010/2026',
      unitId: 'smk',
      studentName: 'Rizky Pratama',
      studentNis: '202610',
      studentClass: 'XI TKJ 1',
      parentName: 'Hendra Wijaya',
      chronology: 'Tidak mengikuti kegiatan pembelajaran tanpa keterangan.',
      incidentDate: '2026-12-15',
      severity: 'sedang'
    }, {
      schoolProfile: school,
      presetId,
      directiveText: 'Orang tua wajib hadir menghadap Kepala Sekolah.',
      meetingSchedule: 'Senin, 22 Desember 2026 pukul 09.00 WIB'
    });

    const smart = docModelToSmartPages(doc, school);
    const snap = extractSmartSnapshotFromPages(smart.pages, school);
    assert.equal(snap.hal, preset.defaultPerihal, `Perihal snapshot untuk ${presetId} tidak boleh jatuh ke fallback`);

    const rebuilt = buildDocModelFromSmartPagesData({
      pages: smart.pages,
      schoolProfile: school,
      meta: doc.meta
    });
    assert.equal(validateDocument(rebuilt).valid, true);

    const rebuiltMetaBlk = rebuilt.blocks.find(b => b.type === 'letterMetaRecipient')
      || rebuilt.blocks.find(b => b.type === 'letterTitle')?.metaRecipient;
    assert.ok(rebuiltMetaBlk, `metaRecipient harus ada pada ${presetId}`);
    const perihalRow = (rebuiltMetaBlk.metaRows || []).find(r => /perihal|hal/i.test(r.label || ''));
    assert.equal(perihalRow?.value, preset.defaultPerihal);

    const docxBytes = await renderDocx(rebuilt, 'uint8array');
    assert.ok(docxBytes instanceof Uint8Array && docxBytes.length > 1000);
    const pdfRes = await renderDocModelToVectorPdf(rebuilt, { schoolProfile: school });
    const pdfBytes = pdfRes?.bytes || pdfRes;
    assert.ok(pdfBytes instanceof Uint8Array && pdfBytes.length > 500);
  }

  // 2. Fallback synthesis ketika letterMetaRecipient dibuat tanpa properti metaRows eksplisit
  const customDoc = makeEmptyDoc('Surat Tanpa metaRows Eksplisit');
  customDoc.blocks = [
    { id: 'b1', type: 'letterOpening', nomor: '005/077/UND.SMKITA/XII/2026', placeDateText: 'Garut, 19 Desember 2026' },
    {
      id: 'b2',
      type: 'letterMetaRecipient',
      sifat: 'Segera',
      lampiran: '1 (Satu) Berkas',
      perihal: 'Undangan Rapat Evaluasi Akhir Semester',
      recipientLines: ['Yth. Bapak/Ibu Dewan Guru', 'di Tempat']
    },
    { id: 'b3', type: 'paragraph', text: 'Dimohon kehadirannya tepat waktu.' }
  ];
  const customSmart = docModelToSmartPages(customDoc, school);
  const customSnap = extractSmartSnapshotFromPages(customSmart.pages, school);
  assert.equal(customSnap.hal, 'Undangan Rapat Evaluasi Akhir Semester');
  assert.equal(customSnap.sifat, 'Segera');
  const customRebuilt = buildDocModelFromSmartPagesData({
    pages: customSmart.pages,
    schoolProfile: school,
    meta: customDoc.meta
  });
  const customMetaBlk = customRebuilt.blocks.find(b => b.type === 'letterMetaRecipient')
    || customRebuilt.blocks.find(b => b.type === 'letterTitle')?.metaRecipient;
  assert.ok(customMetaBlk);
  const lampRow = (customMetaBlk.metaRows || []).find(r => /lampiran/i.test(r.label || ''));
  assert.equal(lampRow?.value, '1 (Satu) Berkas');

  const customPdf = await renderDocModelToVectorPdf(customDoc, { schoolProfile: school });
  const customPdfBytes = customPdf?.bytes || customPdf;
  assert.ok(customPdfBytes instanceof Uint8Array && customPdfBytes.length > 500);
});

test('Cloud Backup & Restore menyimpan dan memulihkan studentCases, generalDocFolders, dan arsip PDF Surat Keluar 1:1', async () => {
  const wsStore1 = createMockBlobStore();
  const verifyStore1 = createMockBlobStore();

  const login1 = await callWorkspace({
    wsStore: wsStore1, verifyStore: verifyStore1, method: 'POST', action: 'login',
    body: { username: 'admin', password: TEST_ENV.INITIAL_ADMIN_PASSWORD }
  });
  assert.equal(login1.status, 200);
  const token1 = login1.json.token;

  // Simpan kasus siswa di SMK dan SMP
  await callWorkspace({
    wsStore: wsStore1, verifyStore: verifyStore1, method: 'POST', action: 'save_student_case', token: token1,
    body: { caseItem: { id: 'case-bk-smk', unitId: 'smk', studentName: 'Siswa SMK Backup', chronology: 'Kronologi backup SMK' } }
  });
  await callWorkspace({
    wsStore: wsStore1, verifyStore: verifyStore1, method: 'POST', action: 'save_student_case', token: token1,
    body: { caseItem: { id: 'case-bk-smp', unitId: 'smp', studentName: 'Siswa SMP Backup', chronology: 'Kronologi backup SMP' } }
  });

  // Simpan folder kustom Gudang File
  const saveFolders = await callWorkspace({
    wsStore: wsStore1, verifyStore: verifyStore1, method: 'POST', action: 'save_general_doc_folders', token: token1,
    body: { folders: [{ id: 'fld-kurikulum', name: 'Dokumen Kurikulum 2026', group: 'documents', kategori: 'Kurikulum & Akademik' }] }
  });
  assert.equal(saveFolders.status, 200);

  // Simpan Surat Keluar + Arsip PDF 1:1
  const recOut = await callWorkspace({
    wsStore: wsStore1, verifyStore: verifyStore1, method: 'POST', action: 'record_outgoing', token: token1,
    body: {
      authorizeSah: false,
      entry: {
        id: 'out-pdf-bk-1',
        nomorSurat: '421.5/088/SK.SMKITA/XII/2026',
        title: 'SK Panitia Ujian',
        recipientName: 'Panitia Ujian',
        tanggalSurat: '19 Desember 2026'
      }
    }
  });
  assert.equal(recOut.status, 201);

  const samplePdfB64 = Buffer.from('%PDF-1.4\n1 0 obj\n<<>>\nendobj\n%%EOF', 'utf8').toString('base64');
  const savePdf = await callWorkspace({
    wsStore: wsStore1, verifyStore: verifyStore1, method: 'POST', action: 'save_outgoing_pdf', token: token1,
    body: {
      outgoingId: 'out-pdf-bk-1',
      pdfBase64: samplePdfB64,
      archivedPdfMeta: { fileName: 'SK-Panitia.pdf', pageCount: 2, sizeBytes: 42 }
    }
  });
  assert.equal(savePdf.status, 200);

  // Ekspor cadangan penuh terkompresi + checksum SHA-256
  const exported = await callWorkspace({
    wsStore: wsStore1, verifyStore: verifyStore1, method: 'GET', action: 'export_backup', token: token1
  });
  assert.equal(exported.status, 200);
  assert.equal(exported.json.ok, true);
  assert.ok(exported.json.compressedBackupGzipB64.length > 50);

  // Pulihkan ke store kosong baru
  const wsStore2 = createMockBlobStore();
  const verifyStore2 = createMockBlobStore();
  const login2 = await callWorkspace({
    wsStore: wsStore2, verifyStore: verifyStore2, method: 'POST', action: 'login',
    body: { username: 'admin', password: TEST_ENV.INITIAL_ADMIN_PASSWORD }
  });
  assert.equal(login2.status, 200);
  const token2 = login2.json.token;

  const restored = await callWorkspace({
    wsStore: wsStore2, verifyStore: verifyStore2, method: 'POST', action: 'restore_backup', token: token2,
    body: { compressedBackupGzipB64: exported.json.compressedBackupGzipB64 }
  });
  assert.equal(restored.status, 200);
  assert.equal(restored.json.ok, true);

  // Verifikasi hasil pemulihan
  const boot2 = await callWorkspace({
    wsStore: wsStore2, verifyStore: verifyStore2, method: 'GET', action: 'bootstrap', token: token2
  });
  assert.equal(boot2.status, 200);
  const restoredCaseIds = boot2.json.workspace.studentCases.map(c => c.id);
  assert.ok(restoredCaseIds.includes('case-bk-smk'));
  assert.ok(restoredCaseIds.includes('case-bk-smp'));
  assert.equal(boot2.json.workspace.generalDocFolders.length, 1);
  assert.equal(boot2.json.workspace.generalDocFolders[0].name, 'Dokumen Kurikulum 2026');

  const outDetail2 = await callWorkspace({
    wsStore: wsStore2, verifyStore: verifyStore2, method: 'GET', action: 'get_outgoing_detail',
    query: { id: 'out-pdf-bk-1' }, token: token2
  });
  assert.equal(outDetail2.status, 200);
  assert.equal(outDetail2.json.item.archivedPdfBase64, samplePdfB64);
});

test('Multi-Unit Unified Admin (SMP + SMK) vs Isolasi Unit Tunggal bekerja konsisten tanpa 404 atau kebocoran unit', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();

  const adminLogin = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'login',
    body: { username: 'admin', password: TEST_ENV.INITIAL_ADMIN_PASSWORD }
  });
  const adminToken = adminLogin.json.token;

  const tuSmkLogin = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'login',
    body: { username: 'tu', password: TEST_ENV.INITIAL_TU_PASSWORD }
  });
  const tuSmkToken = tuSmkLogin.json.token;

  const tuSmpLogin = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'login',
    body: { username: 'tu_smp', password: TEST_ENV.INITIAL_TU_SMP_PASSWORD }
  });
  const tuSmpToken = tuSmpLogin.json.token;

  const sampleB64 = Buffer.from('isi berkas uji lintas unit', 'utf8').toString('base64');

  // TU SMP mengunggah Surat Masuk, Gudang File, & Kasus Siswa di unit SMP
  const smpInc = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'record_incoming', query: { unit: 'smp' }, token: tuSmpToken,
    body: {
      fileBase64: sampleB64,
      entry: { id: 'inc-smp-1', namaSurat: 'Undangan Dinas SMP', fileName: 'undangan-smp.pdf', mimeType: 'application/pdf' }
    }
  });
  assert.equal(smpInc.status, 201);

  const smpDoc = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'record_general_doc', query: { unit: 'smp' }, token: tuSmpToken,
    body: {
      fileBase64: sampleB64,
      entry: { id: 'gdoc-smp-1', judul: 'RKAS SMP 2026', kategori: 'Keuangan & BOS', folder: 'Folder Lama', fileName: 'rkas-smp.pdf', mimeType: 'application/pdf' }
    }
  });
  assert.equal(smpDoc.status, 201);

  const smpCase = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'save_student_case', query: { unit: 'smp' }, token: tuSmpToken,
    body: {
      caseItem: { id: 'case-smp-1', studentName: 'Dinda SMP', studentClass: 'VIII B', chronology: 'Catatan pembinaan awal SMP.' }
    }
  });
  assert.equal(smpCase.status, 200);
  assert.equal(smpCase.json.item.unitId, 'smp');

  // Admin mengunggah 1 dokumen Gudang File di SMK (default unit=smk)
  const smkDoc = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'record_general_doc', token: adminToken,
    body: {
      fileBase64: sampleB64,
      entry: { id: 'gdoc-smk-1', judul: 'RKAS SMK 2026', kategori: 'Keuangan & BOS', folder: 'Folder Lama', fileName: 'rkas-smk.pdf', mimeType: 'application/pdf' }
    }
  });
  assert.equal(smkDoc.status, 201);
  // Respon ke Unified Admin harus tetap menyertakan dokumen SMP + SMK
  assert.equal(smkDoc.json.generalDocuments.length, 2);

  // 1. Unified Admin membaca berkas SMP tanpa menyertakan ?unit=smp (default ?unit=smk) -> sukses 200
  const getSmpIncFile = await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'get_incoming_file',
    query: { id: 'inc-smp-1' }, token: adminToken
  });
  assert.equal(getSmpIncFile.status, 200);
  assert.equal(getSmpIncFile.json.unitId, 'smp');
  assert.equal(getSmpIncFile.json.fileBase64, sampleB64);

  const getSmpDocFile = await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'get_general_doc_file',
    query: { id: 'gdoc-smp-1' }, token: adminToken
  });
  assert.equal(getSmpDocFile.status, 200);
  assert.equal(getSmpDocFile.json.unitId, 'smp');
  assert.equal(getSmpDocFile.json.fileBase64, sampleB64);

  // 2. Unified Admin merapikan batch Gudang File lintas unit (SMK + SMP sekaligus)
  const batchUpdate = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'update_general_doc', token: adminToken,
    body: {
      docIds: ['gdoc-smk-1', 'gdoc-smp-1'],
      patch: { folder: 'Laporan BOS 2026' }
    }
  });
  assert.equal(batchUpdate.status, 200);
  assert.equal(batchUpdate.json.updatedCount, 2);
  assert.equal(batchUpdate.json.generalDocuments.length, 2);
  assert.ok(batchUpdate.json.generalDocuments.every(d => d.folder === 'Laporan BOS 2026'));

  // 3. Unified Admin mengedit kasus SMP tanpa mengirim unitId eksplisit -> tetap ter-update di SMP tanpa duplikasi
  const editSmpCase = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'save_student_case', token: adminToken,
    body: {
      caseItem: {
        id: 'case-smp-1',
        studentName: 'Dinda SMP',
        studentClass: 'VIII B',
        status: 'pembinaan',
        chronology: 'Catatan pembinaan awal SMP (diperbarui Admin).'
      }
    }
  });
  assert.equal(editSmpCase.status, 200);
  assert.equal(editSmpCase.json.item.unitId, 'smp');
  assert.equal(editSmpCase.json.studentCases.filter(c => c.id === 'case-smp-1').length, 1);

  // 4. Isolasi Unit: TU SMK tidak boleh menghapus atau menyuntikkan kasus ke unit SMP meski mengirim body.unitId='smp' dengan ?unit=smk
  const blockedCrossDelete = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'delete_student_case',
    query: { unit: 'smk' }, token: tuSmkToken,
    body: { caseId: 'case-smp-1', unitId: 'smp' }
  });
  assert.equal(blockedCrossDelete.status, 404);

  // 5. Polling penuh oleh Unified Admin memuat gabungan SMK + SMP
  const pollAdmin = await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'poll_updates',
    query: { since: 0 }, token: adminToken
  });
  assert.equal(pollAdmin.status, 200);
  assert.equal(pollAdmin.json.workspace.incomingLetters.length, 1);
  assert.equal(pollAdmin.json.workspace.generalDocuments.length, 2);
  assert.equal(pollAdmin.json.workspace.studentCases.length, 1);

  // 6. Unified Admin menghapus kasus SMP dari tampilan gabungan -> terhapus bersih
  const adminDelSmpCase = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'delete_student_case', token: adminToken,
    body: { caseId: 'case-smp-1' }
  });
  assert.equal(adminDelSmpCase.status, 200);
  assert.equal(adminDelSmpCase.json.studentCases.length, 0);
});

test('Wali Kelas (walas) dapat mengajukan draf surat ke Antrean ACC Kepala Sekolah namun diblokir menerbitkan QR langsung', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();

  const adminLogin = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'login',
    body: { username: 'admin', password: TEST_ENV.INITIAL_ADMIN_PASSWORD }
  });
  const adminToken = adminLogin.json.token;

  const createWalas = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'manage_users', token: adminToken,
    body: {
      op: 'create',
      username: 'walas_smp_8a',
      displayName: 'Pak Budi (Walas VIII A)',
      role: 'walas',
      assignedUnitId: 'smp',
      assignedClass: 'VIII A',
      password: 'WalasSmp#Password1'
    }
  });
  assert.equal(createWalas.status, 201);

  const walasLogin = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'login',
    body: { username: 'walas_smp_8a', password: 'WalasSmp#Password1' }
  });
  assert.equal(walasLogin.status, 200);
  const walasToken = walasLogin.json.token;

  // 1. Walas mencoba menerbitkan QR SAH langsung -> wajib ditolak 403
  const directSahAttempt = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'record_outgoing', token: walasToken,
    body: {
      authorizeSah: true,
      entry: {
        id: 'out-walas-illegal',
        nomorSurat: '005/012/PGL.SMPITA/XII/2026',
        title: 'Surat Panggilan Orang Tua'
      }
    }
  });
  assert.equal(directSahAttempt.status, 403);

  // 2. Walas mengajukan draf surat tindak lanjut ke Antrean ACC Kepala Sekolah -> sukses 201 + request_acc 200
  const draftRecord = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'record_outgoing', token: walasToken,
    body: {
      authorizeSah: false,
      requestAcc: true,
      entry: {
        id: 'out-walas-acc-1',
        nomorSurat: '005/012/PGL.SMPITA/XII/2026',
        typeCode: 'PGL',
        title: 'Surat Panggilan Orang Tua — Rizky',
        recipientName: 'Orang Tua Rizky',
        perihal: 'Panggilan Orang Tua / Wali Peserta Didik',
        tanggalSurat: '19 Desember 2026'
      }
    }
  });
  assert.equal(draftRecord.status, 201);
  assert.equal(draftRecord.json.item.isVerifiedSah, false);

  const reqAcc = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'request_acc', token: walasToken,
    body: {
      outgoingId: 'out-walas-acc-1',
      signerRole: 'kepala_sekolah',
      requestNote: 'Mohon ACC panggilan orang tua siswa kelas VIII A.'
    }
  });
  assert.equal(reqAcc.status, 200);
  assert.equal(reqAcc.json.item.verificationStatus, 'pending_acc');
  assert.equal(reqAcc.json.item.requestedByRole, 'walas');

  // 3. Kepala Sekolah SMP melihat surat tersebut di Antrean ACC
  const kepsekSmpLogin = await callWorkspace({
    wsStore, verifyStore, method: 'POST', action: 'login',
    body: { username: 'kepsek_smp', password: TEST_ENV.INITIAL_KEPSEK_SMP_PASSWORD }
  });
  const bootKepsek = await callWorkspace({
    wsStore, verifyStore, method: 'GET', action: 'bootstrap', token: kepsekSmpLogin.json.token
  });
  assert.equal(bootKepsek.status, 200);
  assert.equal(bootKepsek.json.pendingAccCount, 1);
});

test('PWA Service Worker precache lengkap, ekspor AI legacy utuh, StateStore block helper & analitik Drive akurat', () => {
  // 1. Cek kelengkapan PRECACHE_ASSETS pada sw.js terhadap seluruh file js/ dan css/
  const swText = fs.readFileSync(path.join(ROOT_DIR, 'sw.js'), 'utf8');
  const allJsFiles = collectFilesByExtension(path.join(ROOT_DIR, 'js'), '.js');
  const allCssFiles = collectFilesByExtension(path.join(ROOT_DIR, 'css'), '.css');
  for (const relAsset of [...allJsFiles, ...allCssFiles]) {
    assert.ok(
      swText.includes(`'${relAsset}'`) || swText.includes(`"${relAsset}"`),
      `Aset ${relAsset} belum terdaftar dalam PRECACHE_ASSETS di sw.js`
    );
  }

  // 2. Cek ekspor legacy js/ai/prompts.js
  assert.equal(typeof OUTLINE_SYSTEM_PROMPT, 'string');
  assert.equal(typeof SECTION_SYSTEM_PROMPT, 'string');
  assert.equal(typeof REWRITE_SYSTEM_PROMPT, 'string');
  assert.ok(buildOutlineUserPrompt({ topic: 'Laporan Kegiatan', profileName: 'pkl' }).includes('Laporan Kegiatan'));
  assert.ok(buildSectionUserPrompt({ docTitle: 'Laporan', chapterTitle: 'Bab I Pendahuluan', subchapterTitle: '1.1 Latar Belakang' }).includes('Bab I Pendahuluan'));
  assert.ok(buildRewriteUserPrompt({ action: 'Perhalus bahasa', currentBlock: { text: 'Teks awal' } }).includes('Teks awal'));

  // 3. Cek StateStore block CRUD helper (mendukung index numerik editor.js maupun block.id)
  store.setDocument(makeEmptyDoc('Uji Block CRUD'), false);
  const added = store.addBlock({ type: 'paragraph', text: 'Paragraf Uji 1' });
  assert.ok(added?.id);
  const added2 = store.addBlock({ type: 'paragraph', text: 'Paragraf Uji 2' });
  assert.equal(store.updateBlock(0, { text: 'Paragraf Uji 1 Diperbarui' }), true);
  assert.equal(store.getDocument().blocks.find(b => b.id === added.id)?.text, 'Paragraf Uji 1 Diperbarui');
  assert.equal(store.moveBlock(1, 0), true);
  assert.equal(store.getDocument().blocks[0]?.id, added2.id);
  assert.equal(store.removeBlock(added.id), true);
  assert.equal(store.getDocument().blocks.some(b => b.id === added.id), false);

  // 4. Cek perhitungan driveSyncedOutgoingCount untuk driveDocxFileId / driveDocxUrl
  const analytics = computeCorrespondenceAnalytics({
    outgoingLetters: [
      { id: 'o1', tanggalSurat: '2026-12-01', driveDocxFileId: 'drv-docx-1', driveSynced: false },
      { id: 'o2', tanggalSurat: '2026-12-02', driveDocxUrl: 'https://drive.google.com/file/d/2/view', driveSynced: false },
      { id: 'o3', tanggalSurat: '2026-12-03', driveSynced: false }
    ],
    year: '2026'
  });
  assert.equal(analytics.kpi.driveSyncedOutgoingCount, 2);
});
