import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';

import { handleWorkspaceRequest } from '../netlify/functions/workspace.mjs';
import {
  GENERAL_DOC_CATEGORIES,
  MAX_GENERAL_DOC_RAW_BYTES,
  computeGeneralDocsStats,
  deriveGeneralDocTitle,
  detectGeneralDocFileKind,
  filterAndSortGeneralDocs,
  formatGeneralDocCode,
  getNextGeneralDocSequence,
  isAllowedGeneralDocFile,
  normalizeGeneralDocTags,
  scoreGeneralDocMatch,
  detectGeneralDocCategory,
  suggestCategoryAndFolderForFiles,
  scanGeneralDocsAnomalies
} from '../js/letters/generalDocs.js';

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

test('Helper Gudang Dokumen: deteksi PDF/Word/Excel, tolak ekstensi terlarang, penomoran, filter, & statistik', () => {
  assert.equal(MAX_GENERAL_DOC_RAW_BYTES, 10 * 1024 * 1024);
  assert.ok(GENERAL_DOC_CATEGORIES.includes('Akreditasi & Mutu'));

  assert.equal(detectGeneralDocFileKind('Instrumen_Akreditasi.pdf', 'application/pdf'), 'pdf');
  assert.equal(detectGeneralDocFileKind('Modul_Ajar_RPP.docx', ''), 'word');
  assert.equal(detectGeneralDocFileKind('Jadwal_Lama.doc', 'application/msword'), 'word');
  assert.equal(detectGeneralDocFileKind('Surat_ODT.odt', ''), 'word');
  assert.equal(detectGeneralDocFileKind('RKAS_BOS_2026.xlsx', ''), 'excel');
  assert.equal(detectGeneralDocFileKind('Rekap_Nilai.xls', 'application/vnd.ms-excel'), 'excel');
  assert.equal(detectGeneralDocFileKind('Daftar_Siswa.csv', 'text/csv'), 'excel');
  assert.equal(detectGeneralDocFileKind('Paparan_Kepala.pptx', ''), 'ppt');
  assert.equal(detectGeneralDocFileKind('Materi_Lama.ppt', 'application/vnd.ms-powerpoint'), 'ppt');
  assert.equal(detectGeneralDocFileKind('Presentasi_Libre.odp', ''), 'ppt');
  assert.equal(detectGeneralDocFileKind('Foto_Kegiatan.png', 'image/png'), 'image');
  assert.equal(detectGeneralDocFileKind('Dokumentasi.jpg', ''), 'image');
  assert.equal(detectGeneralDocFileKind('Catatan.txt', 'text/plain'), 'other');
  assert.equal(detectGeneralDocFileKind('arsip_berkas.zip', 'application/zip'), 'other');
  assert.equal(detectGeneralDocFileKind('dokumen_lain.rtf', ''), 'word');
  assert.equal(detectGeneralDocFileKind('installer.exe', 'application/x-msdownload'), 'blocked');
  assert.equal(detectGeneralDocFileKind('autorun.bat', ''), 'blocked');
  assert.equal(detectGeneralDocFileKind('script.js', 'text/javascript'), 'blocked');
  assert.equal(detectGeneralDocFileKind('deploy.ps1', ''), 'blocked');

  assert.equal(isAllowedGeneralDocFile('laporan.pdf', ''), true);
  assert.equal(isAllowedGeneralDocFile('paparan.pptx', ''), true);
  assert.equal(isAllowedGeneralDocFile('arsip.zip', ''), true);
  assert.equal(isAllowedGeneralDocFile('foto.png', ''), true);
  assert.equal(isAllowedGeneralDocFile('virus.exe', ''), false);
  assert.equal(isAllowedGeneralDocFile('malware.bat', ''), false);

  assert.equal(formatGeneralDocCode({ sequenceNumber: 1, date: new Date('2026-12-06T00:00:00Z') }), 'DOK-001/XII/2026');
  assert.equal(getNextGeneralDocSequence([{ year: '2026', sequenceNumber: 4 }, { year: '2025', sequenceNumber: 19 }], '2026'), 5);
  assert.equal(deriveGeneralDocTitle('RKAS_BOS_Triwulan-1.xlsx'), 'RKAS BOS Triwulan 1');
  assert.deepEqual(normalizeGeneralDocTags('bos, akreditasi, BOS,  nilai '), ['bos', 'akreditasi', 'nilai']);

  const docs = [
    { id: '1', kodeDokumen: 'DOK-001/XII/2026', judul: 'Laporan Akreditasi Mutu', fileName: 'akreditasi.pdf', fileKind: 'pdf', kategori: 'Akreditasi & Mutu', folder: 'Akreditasi 2026', year: '2026', fileSizeBytes: 120000, uploadedAt: '2026-12-01T08:00:00Z', driveSynced: true, tags: ['ban-sm'] },
    { id: '2', kodeDokumen: 'DOK-002/XII/2026', judul: 'Silabus Kurikulum Merdeka', fileName: 'silabus.docx', fileKind: 'word', kategori: 'Kurikulum & RPP', folder: 'Kurikulum', year: '2026', fileSizeBytes: 45000, uploadedAt: '2026-12-03T08:00:00Z', driveSynced: false, tags: ['rpp'] },
    { id: '3', kodeDokumen: 'DOK-003/XII/2026', judul: 'Rekap Dana BOS Triwulan', fileName: 'bos.xlsx', fileKind: 'excel', kategori: 'Keuangan & BOS', folder: 'Keuangan', year: '2026', fileSizeBytes: 300000, uploadedAt: '2026-12-05T08:00:00Z', driveSynced: true, tags: ['bos'] },
    { id: '4', kodeDokumen: 'DOK-004/XII/2026', judul: 'Paparan Rapat Yayasan', fileName: 'rapat.pptx', fileKind: 'ppt', kategori: 'Laporan & Kegiatan', folder: 'Rapat', year: '2026', fileSizeBytes: 25000, uploadedAt: '2026-12-06T08:00:00Z', driveSynced: true, tags: ['pptx'] },
    { id: '5', kodeDokumen: 'DOK-005/XII/2026', judul: 'Foto Gedung Baru', fileName: 'gedung.jpg', fileKind: 'image', kategori: 'Sarana Prasarana', folder: 'Rapat', year: '2026', fileSizeBytes: 10000, uploadedAt: '2026-12-06T09:00:00Z', driveSynced: false, tags: [] },
    { id: '6', kodeDokumen: 'DOK-006/XII/2026', judul: 'Arsip Lampiran Lengkap', fileName: 'lampiran.zip', fileKind: 'other', kategori: 'Umum / Lainnya', folder: 'Rapat', year: '2026', fileSizeBytes: 50000, uploadedAt: '2026-12-06T10:00:00Z', driveSynced: false, tags: [] }
  ];

  assert.ok(scoreGeneralDocMatch(docs[0], 'akredtasi') > 0, 'Pencarian typo-tolerant harus menemukan Akreditasi');
  assert.equal(filterAndSortGeneralDocs(docs, { fileKind: 'word' }).length, 1);
  assert.equal(filterAndSortGeneralDocs(docs, { fileKind: 'ppt' }).length, 1);
  assert.equal(filterAndSortGeneralDocs(docs, { folder: 'Keuangan' })[0].id, '3');
  assert.equal(filterAndSortGeneralDocs(docs, { sortBy: 'size_desc' })[0].id, '3');

  const stats = computeGeneralDocsStats(docs);
  assert.equal(stats.total, 6);
  assert.equal(stats.pdfCount, 1);
  assert.equal(stats.wordCount, 1);
  assert.equal(stats.excelCount, 1);
  assert.equal(stats.pptCount, 1);
  assert.equal(stats.imageCount, 1);
  assert.equal(stats.otherCount, 1);
  assert.equal(stats.driveSyncedCount, 3);
  assert.equal(stats.totalBytes, 550000);
  assert.deepEqual(stats.folders, ['Akreditasi 2026', 'Keuangan', 'Kurikulum', 'Rapat']);
});

test('Backend Gudang Dokumen: upload massal (PDF/Word/Excel + chunked), bootstrap terpisah, update massal, get file, & hapus massal', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();
  let driveCallIdx = 0;

  const mockFetch = async () => {
    driveCallIdx += 1;
    return new Response(JSON.stringify({
      ok: true,
      driveFileId: `gd-drive-${driveCallIdx}`,
      driveUrl: `https://drive.google.com/file/d/gd-drive-${driveCallIdx}/view`,
      driveDownloadUrl: `https://drive.google.com/uc?export=download&id=gd-drive-${driveCallIdx}`
    }), { status: 200 });
  };

  const loginRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'login',
    body: { username: 'tu', password: TEST_ENV.INITIAL_TU_PASSWORD }
  });
  assert.equal(loginRes.status, 200);
  const tuToken = (await loginRes.json()).token;

  // 1. Tolak ekstensi tidak valid (.exe)
  const badRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_general_doc',
    token: tuToken,
    body: {
      entry: { judul: 'Program Berbahaya', fileName: 'setup.exe', mimeType: 'application/x-msdownload' },
      fileBase64: Buffer.from('MZfakeexe').toString('base64')
    },
    fetchImpl: mockFetch
  });
  assert.equal(badRes.status, 400);

  // 2. Upload 3 berkas massal (PDF, Word .docx, Excel .xlsx via chunked upload)
  const pdfB64 = Buffer.from('%PDF-1.4\n%MockPDFContent').toString('base64');
  const docxB64 = Buffer.from('PK\x03\x04MockWordDocxContent').toString('base64');
  const xlsxB64 = Buffer.from('PK\x03\x04MockExcelXlsxSpreadsheet').toString('base64');

  const r1 = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_general_doc',
    token: tuToken,
    body: {
      entry: {
        judul: 'Dokumen Evaluasi Diri Sekolah',
        kategori: 'Akreditasi & Mutu',
        folder: 'Akreditasi 2026',
        tags: ['eds', 'akreditasi'],
        fileName: 'EDS_2026.pdf',
        mimeType: 'application/pdf'
      },
      fileBase64: pdfB64
    },
    fetchImpl: mockFetch
  });
  assert.equal(r1.status, 201);
  const d1 = await r1.json();
  assert.equal(d1.item.fileKind, 'pdf');
  assert.equal(d1.item.driveSynced, true);

  const r2 = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_general_doc',
    token: tuToken,
    body: {
      entry: {
        judul: 'Perangkat Ajar Informatika',
        kategori: 'Kurikulum & RPP',
        folder: 'Kurikulum',
        fileName: 'Modul_Informatika.docx',
        mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      },
      fileBase64: docxB64
    },
    fetchImpl: mockFetch
  });
  assert.equal(r2.status, 201);
  const d2 = await r2.json();
  assert.equal(d2.item.fileKind, 'word');

  // Chunked upload Excel .xlsx (2 potongan via upload_incoming_chunk)
  const mid = Math.ceil(xlsxB64.length / 2);
  const uploadId = 'up-gd-xlsx-1';
  for (let i = 0; i < 2; i++) {
    const chunkData = i === 0 ? xlsxB64.slice(0, mid) : xlsxB64.slice(mid);
    const cRes = await callWorkspace({
      wsStore,
      verifyStore,
      method: 'POST',
      action: 'upload_incoming_chunk',
      token: tuToken,
      body: { uploadId, chunkIndex: i, totalChunks: 2, chunkData }
    });
    assert.equal(cRes.status, 200);
  }

  const r3 = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_general_doc',
    token: tuToken,
    body: {
      entry: {
        judul: 'RKAS BOS 2026',
        kategori: 'Keuangan & BOS',
        folder: 'Keuangan',
        fileName: 'RKAS_2026.xlsx',
        mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      },
      uploadId,
      totalChunks: 2
    },
    fetchImpl: mockFetch
  });
  assert.equal(r3.status, 201);
  const d3 = await r3.json();
  assert.equal(d3.item.fileKind, 'excel');

  // Upload .pptx & .zip (harus diterima dengan fileKind 'ppt' dan 'other')
  const pptxB64 = Buffer.from('PK\x03\x04MockPowerPointPptx').toString('base64');
  const r4 = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_general_doc',
    token: tuToken,
    body: {
      entry: {
        judul: 'Materi Presentasi MPLS',
        kategori: 'Laporan & Kegiatan',
        folder: 'Kesiswaan',
        fileName: 'MPLS_2026.pptx',
        mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation'
      },
      fileBase64: pptxB64
    },
    fetchImpl: mockFetch
  });
  assert.equal(r4.status, 201);
  const d4 = await r4.json();
  assert.equal(d4.item.fileKind, 'ppt');

  const zipB64 = Buffer.from('PK\x03\x04MockZipArchive').toString('base64');
  const r5 = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_general_doc',
    token: tuToken,
    body: {
      entry: {
        judul: 'Arsip Lampiran Umum',
        kategori: 'Umum / Lainnya',
        fileName: 'lampiran.zip',
        mimeType: 'application/zip'
      },
      fileBase64: zipB64
    },
    fetchImpl: mockFetch
  });
  assert.equal(r5.status, 201);
  const d5 = await r5.json();
  assert.equal(d5.item.fileKind, 'other');

  // 3. Bootstrap harus mengembalikan generalDocuments terpisah dari incomingLetters / outgoingLetters / letterVault
  const bootRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'bootstrap',
    token: tuToken
  });
  assert.equal(bootRes.status, 200);
  const bootJson = await bootRes.json();
  assert.equal(bootJson.workspace.generalDocuments.length, 5);
  assert.equal(bootJson.workspace.incomingLetters.length, 0);
  assert.equal(bootJson.workspace.outgoingLetters.length, 0);

  // 4. GET binary file Excel mengembalikan base64 asli persis
  const getFileRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'get_general_doc_file',
    query: { id: d3.item.id },
    token: tuToken
  });
  assert.equal(getFileRes.status, 200);
  const getFileJson = await getFileRes.json();
  assert.equal(getFileJson.fileBase64, xlsxB64);

  // 5. Bulk update pindah folder & kategori
  const updRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'update_general_doc',
    token: tuToken,
    body: {
      docIds: [d2.item.id, d3.item.id],
      patch: { folder: 'Arsip Tahun 2026', kategori: 'Laporan & Kegiatan' }
    }
  });
  assert.equal(updRes.status, 200);
  const updJson = await updRes.json();
  assert.equal(updJson.updatedCount, 2);
  const moved2 = updJson.generalDocuments.find(x => x.id === d2.item.id);
  const moved3 = updJson.generalDocuments.find(x => x.id === d3.item.id);
  assert.equal(moved2.folder, 'Arsip Tahun 2026');
  assert.equal(moved3.kategori, 'Laporan & Kegiatan');

  // 6. Bulk delete 2 dokumen -> blob terhapus (404 saat GET)
  const delRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'delete_general_doc',
    token: tuToken,
    body: { docIds: [d2.item.id, d3.item.id] },
    fetchImpl: mockFetch
  });
  assert.equal(delRes.status, 200);
  const delJson = await delRes.json();
  assert.equal(delJson.deletedCount, 2);
  assert.equal(delJson.remaining, 3);

  const missingAfterDel = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'get_general_doc_file',
    query: { id: d3.item.id },
    token: tuToken
  });
  assert.equal(missingAfterDel.status, 404);
});

test('Apps Script Bridge & Navigasi: code.gs === apps-script/Code.gs dengan archive_general_doc & tab doc-vault terdaftar', () => {
  const codeRoot = fs.readFileSync(new URL('../code.gs', import.meta.url), 'utf8');
  const codeApp = fs.readFileSync(new URL('../apps-script/Code.gs', import.meta.url), 'utf8');
  assert.equal(codeRoot, codeApp, 'code.gs dan apps-script/Code.gs harus identik');
  assert.ok(codeRoot.includes('Gudang_Dokumen'), 'SHEET_SPECS harus menyertakan Gudang_Dokumen');
  assert.ok(codeRoot.includes("action === 'archive_general_doc'"), 'code.gs harus menangani archive_general_doc');
  assert.ok(!codeRoot.includes('.setSharing('), 'code.gs bebas setSharing');

  const indexHtml = fs.readFileSync(new URL('../index.html', import.meta.url), 'utf8');
  assert.ok(indexHtml.includes('data-tab="doc-vault"'), 'Tab Gudang Dokumen harus ada di index.html');
  assert.ok(!indexHtml.includes('data-tab="canvas"'), 'Tab lama canvas tetap tidak boleh muncul');
});

test('Auto-Organize Kategori & Folder Gudang File: pakai folder ada bila cocok, buat baru bila belum ada, & bebas ReferenceError', () => {
  assert.equal(detectGeneralDocCategory([{ name: 'RKAS_Dana_BOS_2026.xlsx' }]), 'Keuangan & BOS');
  assert.equal(detectGeneralDocCategory([{ name: 'Modul_Ajar_Kurikulum_Merdeka.docx' }]), 'Kurikulum & RPP');

  // Pakai folder existing yang cocok
  const matchExisting = suggestCategoryAndFolderForFiles(
    [{ name: 'SPJ_BOS_Triwulan_2.pdf' }],
    ['Akreditasi 2026', 'Arsip BOS Sekolah'],
    '2026'
  );
  assert.equal(matchExisting.category, 'Keuangan & BOS');
  assert.equal(matchExisting.folder, 'Arsip BOS Sekolah');
  assert.equal(matchExisting.isExistingFolder, true);

  // Buat folder baru bila belum ada folder yang cocok
  const makeNew = suggestCategoryAndFolderForFiles(
    [{ name: 'Modul_Ajar_Informatika.pdf' }],
    ['Keuangan BOS 2026', 'Kesiswaan 2026'],
    '2026'
  );
  assert.equal(makeNew.category, 'Kurikulum & RPP');
  assert.equal(makeNew.folder, 'Kurikulum & RPP 2026');
  assert.equal(makeNew.isExistingFolder, false);

  const viewSrc = fs.readFileSync(new URL('../js/ui/generalDocsView.js', import.meta.url), 'utf8');
  assert.ok(viewSrc.includes('getExistingFolderNames()'), 'generalDocsView.js harus memakai helper dinamis getExistingFolderNames()');
  assert.ok(!/enqueueFilesAndOpenModal[\s\S]{0,600}folderSummaries\.map/.test(viewSrc), 'enqueueFilesAndOpenModal tidak boleh merujuk folderSummaries yang undefined');
});

test('scanGeneralDocsAnomalies mendeteksi salah folder, tanpa folder, salah kategori, & nama belum rapi serta siapkan folder baru/ada', () => {
  const docs = [
    {
      id: 'd-ok',
      judul: 'Laporan BOS Triwulan 1',
      kategori: 'Keuangan & BOS',
      folder: 'Keuangan & BOS 2026',
      fileName: 'EXCEL_Laporan_BOS_Triwulan_1.xlsx',
      fileKind: 'excel',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      year: '2026'
    },
    {
      id: 'd-wrong-folder',
      judul: 'SPJ Dana BOS Semester 1',
      kategori: 'Kesiswaan & Nilai',
      folder: 'Kesiswaan 2026',
      fileName: 'spj_dana_bos_s1.pdf',
      fileKind: 'pdf',
      mimeType: 'application/pdf',
      year: '2026'
    },
    {
      id: 'd-missing-folder',
      judul: 'Modul Ajar Matematika Kelas X',
      kategori: 'Umum / Lainnya',
      folder: '',
      fileName: 'modul_matematika.docx',
      fileKind: 'word',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      year: '2026'
    },
    {
      id: 'd-zip-clean',
      judul: 'Arsip Soal Semester',
      kategori: 'Kurikulum & RPP',
      folder: 'Kurikulum & RPP 2026',
      fileName: 'Backup_Soal_Mentah.zip',
      fileKind: 'other',
      mimeType: 'application/zip',
      year: '2026'
    }
  ];

  const report = scanGeneralDocsAnomalies(docs, ['Keuangan & BOS 2026', 'Kesiswaan 2026'], '2026');
  assert.equal(report.totalScanned, 4);
  // d-ok aman (0 anomali), d-zip-clean masuk ke wrong_folder tidak karena Kurikulum & RPP cocok dengan folder & zip tidak direname
  const wrongFolderFix = report.anomalies.find(a => a.docId === 'd-wrong-folder');
  assert.ok(wrongFolderFix, 'd-wrong-folder harus terdeteksi anomali');
  assert.ok(wrongFolderFix.issueTypes.includes('wrong_folder'));
  assert.ok(wrongFolderFix.issueTypes.includes('wrong_category'));
  assert.ok(wrongFolderFix.issueTypes.includes('unclean_filename'));
  assert.equal(wrongFolderFix.recommendedCategory, 'Keuangan & BOS');
  assert.equal(wrongFolderFix.recommendedFolder, 'Keuangan & BOS 2026');
  assert.equal(wrongFolderFix.willCreateFolder, false);
  assert.match(wrongFolderFix.recommendedFileName, /^PDF_/);

  const missingFolderFix = report.anomalies.find(a => a.docId === 'd-missing-folder');
  assert.ok(missingFolderFix, 'd-missing-folder harus terdeteksi anomali');
  assert.equal(missingFolderFix.recommendedCategory, 'Kurikulum & RPP');
  assert.equal(missingFolderFix.recommendedFolder, 'Kurikulum & RPP 2026');
  assert.equal(missingFolderFix.willCreateFolder, true);
  assert.ok(report.newFoldersToCreate.includes('Kurikulum & RPP 2026'));

  assert.equal(report.anomalies.some(a => a.docId === 'd-ok'), false);
  assert.equal(report.anomalies.some(a => a.docId === 'd-zip-clean'), false);
});
