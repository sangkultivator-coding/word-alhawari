import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';

import { handleWorkspaceRequest } from '../netlify/functions/workspace.mjs';
import {
  GENERAL_DOC_TYPE_GROUPS,
  detectGeneralDocTypeGroup,
  getGeneralDocMimeFromName,
  sanitizeDriveCompatibleFolderName,
  buildAutoGroupedDriveFolderName,
  buildGeneralDocFolderSummaries,
  filterAndSortGeneralDocs,
  computeGeneralDocsStats,
  isZipFileName,
  isCompressibleGeneralDoc,
  autoRenameGeneralDocFile,
  readGeneralDocFileToBase64
} from '../js/letters/generalDocs.js';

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

test('Helper Gudang File: pengelompokan Dokumen/Gambar/Media/Arsip, sanitasi folder Drive, & ringkasan folder', () => {
  assert.ok(GENERAL_DOC_TYPE_GROUPS.images);
  assert.ok(GENERAL_DOC_TYPE_GROUPS.media);

  assert.equal(detectGeneralDocTypeGroup('Surat_SK.pdf'), 'documents');
  assert.equal(detectGeneralDocTypeGroup('Banner_PPDB.webp'), 'images');
  assert.equal(detectGeneralDocTypeGroup('Foto_HEIC.avif'), 'images');
  assert.equal(detectGeneralDocTypeGroup('Video_Profil.mp4'), 'media');
  assert.equal(detectGeneralDocTypeGroup('Mars_Sekolah.mp3'), 'media');
  assert.equal(detectGeneralDocTypeGroup('Backup_Arsip.7z'), 'archives');

  assert.equal(getGeneralDocMimeFromName('clip.mp4'), 'video/mp4');
  assert.equal(getGeneralDocMimeFromName('audio.mp3'), 'audio/mpeg');
  assert.equal(getGeneralDocMimeFromName('foto.avif'), 'image/avif');
  assert.equal(getGeneralDocMimeFromName('arsip.7z'), 'application/x-7z-compressed');

  assert.equal(sanitizeDriveCompatibleFolderName('Dokumentasi: MPLS / 2026!'), 'Dokumentasi MPLS 2026');
  assert.equal(
    buildAutoGroupedDriveFolderName({ folder: '', typeGroup: 'images', autoGroupByType: true }),
    'Gambar_Foto'
  );
  assert.equal(
    buildAutoGroupedDriveFolderName({ folder: 'MPLS 2026', typeGroup: 'media', autoGroupByType: true }),
    'MPLS 2026 - Media'
  );

  const sampleDocs = [
    { id: '1', judul: 'SK Panitia', fileName: 'sk.pdf', fileKind: 'pdf', typeGroup: 'documents', folder: 'MPLS 2026', fileSizeBytes: 12000, driveSynced: true, driveFolderUrl: 'https://drive.google.com/drive/folders/fld123' },
    { id: '2', judul: 'Foto Upacara', fileName: 'foto.jpg', fileKind: 'image', typeGroup: 'images', folder: 'MPLS 2026', fileSizeBytes: 85000, driveSynced: true },
    { id: '3', judul: 'Video Sambutan', fileName: 'video.mp4', fileKind: 'other', typeGroup: 'media', folder: 'Video Profil', fileSizeBytes: 420000, driveSynced: false }
  ];
  const customFolders = [
    { id: 'fld-empty', name: 'Folder Kosong Baru', group: 'archives', kategori: 'Umum / Lainnya', description: 'Menunggu berkas' }
  ];

  const stats = computeGeneralDocsStats(sampleDocs);
  assert.equal(stats.groupCounts.documents, 1);
  assert.equal(stats.groupCounts.images, 1);
  assert.equal(stats.groupCounts.media, 1);
  assert.equal(stats.groupCounts.archives, 0);

  const filteredImages = filterAndSortGeneralDocs(sampleDocs, { typeGroup: 'images' });
  assert.deepEqual(filteredImages.map(x => x.id), ['2']);

  const summaries = buildGeneralDocFolderSummaries(sampleDocs, customFolders);
  assert.equal(summaries.length, 3);
  const mplsSummary = summaries.find(s => s.name === 'MPLS 2026');
  assert.equal(mplsSummary.count, 2);
  assert.equal(mplsSummary.driveFolderUrl, 'https://drive.google.com/drive/folders/fld123');
  assert.equal(mplsSummary.byGroup.documents, 1);
  assert.equal(mplsSummary.byGroup.images, 1);
  const emptySummary = summaries.find(s => s.name === 'Folder Kosong Baru');
  assert.equal(emptySummary.count, 0);
  assert.equal(emptySummary.group, 'archives');
});

test('Backend workspace.mjs: simpan gambar & video dengan driveFolderUrl + sinkron save_general_doc_folders ke bootstrap', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();
  const capturedGasPayloads = [];

  const mockFetch = async (_url, init) => {
    const parsed = JSON.parse(String(init?.body || '{}'));
    capturedGasPayloads.push(parsed);
    const fldSlug = String(parsed?.item?.folder || 'Umum').replace(/\s+/g, '_');
    return new Response(JSON.stringify({
      ok: true,
      driveFileId: `drv-${capturedGasPayloads.length}`,
      driveUrl: `https://drive.google.com/file/d/drv-${capturedGasPayloads.length}/view`,
      driveDownloadUrl: `https://drive.google.com/uc?export=download&id=drv-${capturedGasPayloads.length}`,
      driveFolderUrl: `https://drive.google.com/drive/folders/fld_${fldSlug}`
    }), { status: 200 });
  };

  const loginRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'login',
    body: { username: 'tu', password: TEST_ENV.INITIAL_TU_PASSWORD }
  });
  const tuToken = (await loginRes.json()).token;

  // Simpan daftar folder kustom terlebih dahulu
  const saveFldRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'save_general_doc_folders',
    token: tuToken,
    body: {
      folders: [
        { name: 'Foto Dokumentasi 2026', group: 'images', kategori: 'Laporan & Kegiatan', description: 'Galeri foto kegiatan' },
        { name: 'Video Promosi Sekolah', group: 'media', kategori: 'Umum / Lainnya' }
      ]
    }
  });
  assert.equal(saveFldRes.status, 200);
  const fldData = await saveFldRes.json();
  assert.equal(fldData.ok, true);
  assert.equal(fldData.generalDocFolders.length, 2);

  // Upload berkas gambar ke folder Foto Dokumentasi 2026
  const imgUpRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_general_doc',
    token: tuToken,
    body: {
      entry: {
        judul: 'Dokumentasi Upacara Bendera',
        kategori: 'Laporan & Kegiatan',
        folder: 'Foto Dokumentasi 2026',
        fileName: 'upacara_senin.jpg',
        mimeType: 'image/jpeg'
      },
      fileBase64: Buffer.from('fake-jpeg-binary-data').toString('base64')
    },
    fetchImpl: mockFetch
  });
  assert.equal(imgUpRes.status, 201);
  const imgData = await imgUpRes.json();
  assert.equal(imgData.item.typeGroup, 'images');
  assert.equal(imgData.item.driveSynced, true);
  assert.equal(imgData.item.driveFolderUrl, 'https://drive.google.com/drive/folders/fld_Foto_Dokumentasi_2026');
  assert.equal(capturedGasPayloads[0].action, 'archive_general_doc');
  assert.equal(capturedGasPayloads[0].item.folder, 'Foto Dokumentasi 2026');

  // Upload berkas video ke folder Video Promosi Sekolah
  const vidUpRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_general_doc',
    token: tuToken,
    body: {
      entry: {
        judul: 'Video Profil SMK 2026',
        kategori: 'Umum / Lainnya',
        folder: 'Video Promosi Sekolah',
        fileName: 'profil_smk.mp4',
        mimeType: 'video/mp4'
      },
      fileBase64: Buffer.from('fake-mp4-video-stream').toString('base64')
    },
    fetchImpl: mockFetch
  });
  assert.equal(vidUpRes.status, 201);
  const vidData = await vidUpRes.json();
  assert.equal(vidData.item.typeGroup, 'media');
  assert.equal(vidData.item.driveFolderUrl, 'https://drive.google.com/drive/folders/fld_Video_Promosi_Sekolah');

  // Bootstrap harus mengembalikan generalDocuments dan generalDocFolders
  const bootRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'bootstrap',
    token: tuToken
  });
  assert.equal(bootRes.status, 200);
  const bootJson = await bootRes.json();
  assert.equal(bootJson.workspace.generalDocuments.length, 2);
  assert.equal(bootJson.workspace.generalDocFolders.length, 2);
});

test('code.gs sudah kompatibel penuh dengan penyimpanan folder & semua tipe file tanpa modifikasi', async () => {
  const codeGs = await fs.readFile(path.resolve('code.gs'), 'utf8');
  assert.match(codeGs, /action === 'archive_general_doc'/);
  assert.match(codeGs, /05_Gudang_Dokumen/);
  assert.match(codeGs, /sanitizeFileSlug\(subLabel, 'Umum'\)/);
  assert.match(codeGs, /driveFolderUrl:\s*driveFolderUrlFromId/);
  assert.match(codeGs, /action === 'delete_general_doc'/);
});

test('Gudang File mobile UI & foto kamera langsung dikonfigurasi lengkap di netlify.toml, view, dan app.css', async () => {
  const [tomlSrc, viewSrc, cssSrc] = await Promise.all([
    fs.readFile(path.resolve('netlify.toml'), 'utf8'),
    fs.readFile(path.resolve('js/ui/generalDocsView.js'), 'utf8'),
    fs.readFile(path.resolve('css/app.css'), 'utf8')
  ]);

  assert.match(tomlSrc, /camera=\(self\)/, 'netlify.toml wajib mengizinkan camera=(self)');

  assert.match(viewSrc, /id="gd-camera-capture-input"[^>]*capture="environment"/);
  assert.match(viewSrc, /id="btn-gd-camera-capture"/);
  assert.match(viewSrc, /id="btn-gd-mobile-camera"/);
  assert.match(viewSrc, /id="btn-gd-modal-camera"/);
  assert.match(viewSrc, /class="doc-vault-mobile-dock"/);

  assert.match(cssSrc, /@media \(max-width: 768px\)/);
  assert.match(cssSrc, /\.doc-vault-mobile-dock\s*\{/);
  assert.match(cssSrc, /\.doc-vault-kpi-grid\s*\{[\s\S]*scroll-snap-type:\s*x mandatory/);
});

test('Auto-Rename sesuai jenis file (kecuali ZIP tetap nama asli) & deteksi kompresibilitas', async () => {
  assert.equal(isZipFileName('Arsip_Nilai_2026.zip'), true);
  assert.equal(isZipFileName('BACKUP_DATA.ZIP'), true);
  assert.equal(isZipFileName('Laporan.pdf'), false);

  // .zip TIDAK boleh pernah di-rename
  const zipRes1 = autoRenameGeneralDocFile('Arsip_Nilai_2026.zip', { title: 'Arsip Nilai Semester 1', enabled: true });
  assert.equal(zipRes1.fileName, 'Arsip_Nilai_2026.zip');
  assert.equal(zipRes1.wasRenamed, false);
  assert.equal(zipRes1.skippedZip, true);

  const zipRes2 = autoRenameGeneralDocFile('BACKUP_SMK.ZIP', { title: 'Cadangan', enabled: true });
  assert.equal(zipRes2.fileName, 'BACKUP_SMK.ZIP');
  assert.equal(zipRes2.wasRenamed, false);
  assert.equal(zipRes2.skippedZip, true);

  // Format non-zip otomatis ter-rename sesuai jenis file tanpa duplikasi prefix
  const pdfRes = autoRenameGeneralDocFile('dok_rapat.pdf', { title: 'Laporan Rapat Guru 2026', enabled: true });
  assert.equal(pdfRes.fileName, 'PDF_Laporan_Rapat_Guru_2026.pdf');
  assert.equal(pdfRes.wasRenamed, true);
  assert.equal(pdfRes.skippedZip, false);

  const noDupPdf = autoRenameGeneralDocFile('scan.pdf', { title: 'PDF Surat Keputusan Yayasan', enabled: true });
  assert.equal(noDupPdf.fileName, 'PDF_Surat_Keputusan_Yayasan.pdf');

  const wordRes = autoRenameGeneralDocFile('silabus.docx', { enabled: true });
  assert.equal(wordRes.fileName, 'WORD_silabus.docx');

  const excelRes = autoRenameGeneralDocFile('rkas.xlsx', { enabled: true });
  assert.equal(excelRes.fileName, 'EXCEL_rkas.xlsx');

  const pptRes = autoRenameGeneralDocFile('paparan.pptx', { enabled: true });
  assert.equal(pptRes.fileName, 'PPT_paparan.pptx');

  const imgRes = autoRenameGeneralDocFile('IMG_0012.jpg', { title: 'Upacara Bendera', enabled: true });
  assert.equal(imgRes.fileName, 'FOTO_Upacara_Bendera.jpg');

  const vidRes = autoRenameGeneralDocFile('kegiatan.mp4', { enabled: true });
  assert.equal(vidRes.fileName, 'VIDEO_kegiatan.mp4');

  const audRes = autoRenameGeneralDocFile('mars.mp3', { enabled: true });
  assert.equal(audRes.fileName, 'AUDIO_mars.mp3');

  const rarRes = autoRenameGeneralDocFile('paket_lama.rar', { enabled: true });
  assert.equal(rarRes.fileName, 'ARSIP_paket_lama.rar');

  // Mode auto-rename OFF menjaga nama asli
  const offRes = autoRenameGeneralDocFile('dok_rapat.pdf', { title: 'Laporan Rapat', enabled: false });
  assert.equal(offRes.fileName, 'dok_rapat.pdf');
  assert.equal(offRes.wasRenamed, false);

  // Kompresibilitas: PDF & raster images = true; ZIP/Office/Video/SVG/GIF = false
  assert.equal(isCompressibleGeneralDoc('laporan.pdf', 'application/pdf'), true);
  assert.equal(isCompressibleGeneralDoc('foto.jpg', 'image/jpeg'), true);
  assert.equal(isCompressibleGeneralDoc('scan.png', 'image/png'), true);
  assert.equal(isCompressibleGeneralDoc('gambar.webp', 'image/webp'), true);
  assert.equal(isCompressibleGeneralDoc('vektor.svg', 'image/svg+xml'), false);
  assert.equal(isCompressibleGeneralDoc('animasi.gif', 'image/gif'), false);
  assert.equal(isCompressibleGeneralDoc('arsip.zip', 'application/zip'), false);
  assert.equal(isCompressibleGeneralDoc('naskah.docx', ''), false);
  assert.equal(isCompressibleGeneralDoc('rekap.xlsx', ''), false);
  assert.equal(isCompressibleGeneralDoc('klip.mp4', 'video/mp4'), false);

  // readGeneralDocFileToBase64 mengizinkan berkas > 10 MB (mis. 11 MB) & tetap menolak .exe
  const bigBytes = new Uint8Array(11 * 1024 * 1024);
  bigBytes[0] = 0x25; bigBytes[1] = 0x50; bigBytes[2] = 0x44; bigBytes[3] = 0x46;
  const bigBlob = new File([bigBytes], 'Video_Rekaman_Panjang.mp4', { type: 'video/mp4' });
  const readBig = await readGeneralDocFileToBase64(bigBlob);
  assert.equal(readBig.fileSizeBytes, 11 * 1024 * 1024);
  assert.equal(readBig.typeGroup, 'media');
  assert.ok(readBig.fileBase64.length > 14_500_000);

  await assert.rejects(
    () => readGeneralDocFileToBase64(new File([new Uint8Array([1, 2, 3])], 'malware.exe')),
    /diblokir/i
  );
});

test('Backend workspace.mjs: mendukung upload > 12 chunk & berkas > 10 MB pada record_general_doc', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();

  const mockFetch = async () => new Response(JSON.stringify({
    ok: true,
    driveFileId: 'drv-big-1',
    driveUrl: 'https://drive.google.com/file/d/drv-big-1/view',
    driveFolderUrl: 'https://drive.google.com/drive/folders/fld_big'
  }), { status: 200 });

  const loginRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'login',
    body: { username: 'tu', password: TEST_ENV.INITIAL_TU_PASSWORD }
  });
  const tuToken = (await loginRes.json()).token;

  // 1. Uji 15 chunk (> batas lama 12 chunk) via upload_incoming_chunk -> record_general_doc
  const totalChunks = 15;
  const chunkPayload = Buffer.from('CHUNKDATA').toString('base64');
  for (let i = 0; i < totalChunks; i++) {
    const cRes = await callWorkspace({
      wsStore,
      verifyStore,
      method: 'POST',
      action: 'upload_incoming_chunk',
      token: tuToken,
      body: { uploadId: 'up-15-chunks', chunkIndex: i, totalChunks, chunkData: chunkPayload }
    });
    assert.equal(cRes.status, 200, `Chunk ke-${i + 1}/15 wajib berhasil`);
  }

  const rec15Res = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_general_doc',
    token: tuToken,
    body: {
      entry: {
        judul: 'Arsip Paket Besar 15 Chunk',
        folder: 'Arsip_Besar',
        fileName: 'Arsip_Paket_Besar.zip',
        mimeType: 'application/zip'
      },
      uploadId: 'up-15-chunks',
      totalChunks
    },
    fetchImpl: mockFetch
  });
  assert.equal(rec15Res.status, 201);
  const rec15Json = await rec15Res.json();
  assert.equal(rec15Json.item.fileName, 'Arsip_Paket_Besar.zip');
  assert.equal(rec15Json.item.driveSynced, true);

  // 2. Uji payload > 10 MB (> 14.500.000 char base64) harus sukses disimpan (status 201, bukan 400)
  const over10MbB64 = 'A'.repeat(14_800_000);
  const bigRecRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_general_doc',
    token: tuToken,
    body: {
      entry: {
        judul: 'Video Dokumentasi Sekolah HD',
        folder: 'Audio_Video',
        fileName: 'VIDEO_Dokumentasi_Sekolah_HD.mp4',
        mimeType: 'video/mp4',
        fileSizeBytes: 11_100_000
      },
      fileBase64: over10MbB64
    },
    fetchImpl: mockFetch
  });
  assert.equal(bigRecRes.status, 201);
  const bigRecJson = await bigRecRes.json();
  assert.equal(bigRecJson.item.hasCloudFile, true);
  assert.equal(bigRecJson.item.fileSizeBytes, 11_100_000);
});

test('Thumbnail foto lintas perangkat (thumbDataUrl), pinch-zoom Word Pro, perbaikan icon lonceng, & navigasi mobile', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();
  const mockFetch = async () => new Response(JSON.stringify({
    ok: true,
    driveFileId: 'drv-thumb-1',
    driveUrl: 'https://drive.google.com/file/d/drv-thumb-1/view'
  }), { status: 200 });

  const loginRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'login',
    body: { username: 'tu', password: TEST_ENV.INITIAL_TU_PASSWORD }
  });
  const tuToken = (await loginRes.json()).token;

  const validThumb = 'data:image/jpeg;base64,/9j/4AAQSkZJRgABAQAAAQABAAD/';
  const badThumb = 'data:text/html;base64,PHNjcmlwdD5hbGVydCgxKTwvc2NyaXB0Pg==';

  // 1. record_general_doc menyimpan thumbDataUrl gambar yang aman
  const recImg = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_general_doc',
    token: tuToken,
    body: {
      entry: {
        judul: 'Foto Proyek Gedung',
        folder: 'Berkas revit - Gambar',
        fileName: 'FOTO_Gedung.jpg',
        mimeType: 'image/jpeg',
        thumbDataUrl: validThumb
      },
      fileBase64: Buffer.from('jpeg-binary').toString('base64')
    },
    fetchImpl: mockFetch
  });
  assert.equal(recImg.status, 201);
  const recImgJson = await recImg.json();
  assert.equal(recImgJson.item.thumbDataUrl, validThumb);

  // 2. Foto lama tanpa thumbDataUrl bisa dibackfill via update_general_doc, dan payload non-image ditolak (kosong)
  const recLegacy = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_general_doc',
    token: tuToken,
    body: {
      entry: {
        judul: 'Foto Lama Tanpa Thumb',
        fileName: 'lama.jpg',
        mimeType: 'image/jpeg',
        thumbDataUrl: badThumb
      },
      fileBase64: Buffer.from('jpeg-legacy').toString('base64')
    },
    fetchImpl: mockFetch
  });
  assert.equal(recLegacy.status, 201);
  const legacyId = (await recLegacy.json()).item.id;

  const backfillRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'update_general_doc',
    token: tuToken,
    body: {
      docId: legacyId,
      patch: { thumbDataUrl: validThumb }
    }
  });
  assert.equal(backfillRes.status, 200);
  const backfillJson = await backfillRes.json();
  assert.equal(backfillJson.item.thumbDataUrl, validThumb);

  const rejectBadBackfill = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'update_general_doc',
    token: tuToken,
    body: {
      docId: legacyId,
      patch: { thumbDataUrl: badThumb }
    }
  });
  assert.equal(rejectBadBackfill.status, 200);
  assert.equal((await rejectBadBackfill.json()).item.thumbDataUrl, '');

  // 3. Verifikasi sumber UI/CSS untuk preview gambar lintas perangkat, pinch-zoom, icon lonceng & navigasi native mobile
  const [gdViewSrc, smartCanvasSrc, shellHelperSrc, htmlSrc, cssSrc] = await Promise.all([
    fs.readFile(path.resolve('js/ui/generalDocsView.js'), 'utf8'),
    fs.readFile(path.resolve('js/ui/smartWordCanvas.js'), 'utf8'),
    fs.readFile(path.resolve('js/ui/workspaceShellHelper.js'), 'utf8'),
    fs.readFile(path.resolve('index.html'), 'utf8'),
    fs.readFile(path.resolve('css/app.css'), 'utf8')
  ]);

  assert.doesNotMatch(gdViewSrc, /drive\.google\.com\/thumbnail/, 'Tidak boleh bergantung pada thumbnail Drive yang butuh login Google');
  assert.doesNotMatch(gdViewSrc, /onerror="this\.parentElement\.style\.display='none'"/, 'Kotak pratinjau tidak boleh disembunyikan permanen');
  assert.match(gdViewSrc, /hydrateMissingImageThumbnails/);
  assert.match(gdViewSrc, /btn-gd-toggle-folders/);

  assert.match(smartCanvasSrc, /smart-pinch-zoom-hud/);
  assert.match(smartCanvasSrc, /computeSmartResponsiveFitZoom/);
  assert.match(smartCanvasSrc, /attachCanvasPinchAndWheelZoom/);
  assert.match(shellHelperSrc, /addEventListener\('touchstart'/);
  assert.match(shellHelperSrc, /addEventListener\('touchmove'/);
  assert.match(shellHelperSrc, /addEventListener\('wheel'/);
  assert.match(smartCanvasSrc, /min="30"\s+max="200"/);

  assert.match(htmlSrc, /id="header-btn-notif"[\s\S]*?<svg[^>]*width="17"[^>]*height="17"/);
  assert.match(htmlSrc, /id="mobile-nav-sheet"/);
  assert.match(htmlSrc, /data-bottom-slot="doc-vault"/);
  assert.match(cssSrc, /\.doc-vault-mobile-dock\s*\{[\s\S]*?position:\s*sticky;/);
});

test('Super-App Mobile Home, Header Terang, Circular Center CTA, & Gudang File Horizontal Mobile Card', async () => {
  const [mobileHomeSrc, mainSrc, gdViewSrc, htmlSrc, cssSrc] = await Promise.all([
    fs.readFile(path.resolve('js/ui/mobileHomeView.js'), 'utf8'),
    fs.readFile(path.resolve('js/main.js'), 'utf8'),
    fs.readFile(path.resolve('js/ui/generalDocsView.js'), 'utf8'),
    fs.readFile(path.resolve('index.html'), 'utf8'),
    fs.readFile(path.resolve('css/app.css'), 'utf8')
  ]);

  assert.match(mobileHomeSrc, /export function renderMobileHomeView/);
  for (const lbl of ['Buat Surat', 'Surat Masuk', 'Surat Keluar', 'Gudang Surat', 'Gudang File', 'Mail Merge', 'Antrean ACC', 'Lainnya']) {
    assert.ok(mobileHomeSrc.includes(lbl), `Beranda mobile harus memiliki menu cepat "${lbl}"`);
  }
  assert.match(mobileHomeSrc, /Dokumen Terbaru/);
  assert.match(mobileHomeSrc, /Penyimpanan Drive/);
  assert.match(mobileHomeSrc, /mh-global-search/);

  assert.match(mainSrc, /renderMobileHomeView/);
  assert.match(mainSrc, /case 'mobile-home':/);

  assert.match(gdViewSrc, /doc-vault-mobile-hero/);
  assert.match(gdViewSrc, /doc-vault-card-nonimg-media/);

  assert.match(htmlSrc, /id="bottom-home-label">Beranda</);
  assert.match(htmlSrc, /id="bottom-fab-label">Buat Surat</);

  assert.match(cssSrc, /#btn-mobile-fab,\s*\.mobile-bottom-action\s*\{[\s\S]*?border-radius:\s*999px;/);
  assert.match(cssSrc, /\.mh-quick-grid\s*\{[\s\S]*?repeat\(4,/);
  assert.match(cssSrc, /\.doc-vault-mobile-hero\s*\{/);

  // Verifikasi impor ESM nyata agar tidak pernah memicu 404 ERR_MODULE_NOT_FOUND di browser
  const mobileHomeMod = await import('../js/ui/mobileHomeView.js');
  assert.equal(typeof mobileHomeMod.renderMobileHomeView, 'function');

  // Verifikasi eksekusi nyata renderMobileHomeView tidak melempar TypeError dan menghasilkan UI lengkap
  const mockContainer = {
    innerHTML: '',
    querySelector() { return null; },
    querySelectorAll() { return []; }
  };
  mobileHomeMod.renderMobileHomeView(mockContainer, {
    onNavigateTab: () => {},
    onOpenMenuSheet: () => {}
  });
  assert.match(mockContainer.innerHTML, /id="mh-global-search"/);
  assert.match(mockContainer.innerHTML, /class="mh-kpi-strip"/);
  assert.match(mockContainer.innerHTML, /Navigasi Utama/);
  assert.match(mockContainer.innerHTML, /Profil &amp; Kop|Profil & Kop/);
  assert.match(mockContainer.innerHTML, /Dokumen Terbaru/);
  assert.match(mockContainer.innerHTML, /Penyimpanan Drive/);

  for (const [entryRel, src] of [
    ['js/ui/mobileHomeView.js', mobileHomeSrc],
    ['js/main.js', mainSrc],
    ['js/ui/generalDocsView.js', gdViewSrc]
  ]) {
    const dir = path.dirname(path.resolve(entryRel));
    const specs = [...src.matchAll(/import\s+(?:[\s\S]*?\s+from\s+)?['"](\.[^'"]+)['"]/g)].map(m => m[1]);
    for (const spec of specs) {
      const resolved = path.resolve(dir, spec);
      await fs.access(resolved);
    }
  }
});

test('Gudang File Kapasitas Penyimpanan: hitung ruang digunakan, ruang kosong, total kapasitas, & rincian segmen', async () => {
  const {
    DEFAULT_STORAGE_CAPACITY_GB,
    BYTES_PER_GB,
    computeStorageCapacityMetrics,
    formatStorageCapacitySize,
    formatGeneralDocSize
  } = await import('../js/letters/generalDocs.js');

  assert.equal(DEFAULT_STORAGE_CAPACITY_GB, 15);
  assert.equal(formatStorageCapacitySize(0), '0 B');
  assert.equal(formatStorageCapacitySize(15 * BYTES_PER_GB), '15 GB');
  assert.equal(formatStorageCapacitySize(1024 * BYTES_PER_GB), '1 TB');
  assert.equal(formatGeneralDocSize(2 * BYTES_PER_GB), '2.00 GB');

  const docs = [
    { fileName: 'Laporan.pdf', fileKind: 'pdf', typeGroup: 'documents', fileSizeBytes: 2 * BYTES_PER_GB },
    { fileName: 'Foto.jpg', fileKind: 'image', typeGroup: 'images', fileSizeBytes: 1 * BYTES_PER_GB },
    { fileName: 'Video.mp4', fileKind: 'other', typeGroup: 'media', fileSizeBytes: 1 * BYTES_PER_GB },
    { fileName: 'Arsip.zip', fileKind: 'other', typeGroup: 'archives', fileSizeBytes: 1 * BYTES_PER_GB }
  ];
  const incoming = [{ fileSizeBytes: 1 * BYTES_PER_GB }];

  // Total terpakai = 6 GB dari 15 GB -> Ruang Kosong = 9 GB (40% terpakai, 60% kosong, status 'healthy')
  const mHealthy = computeStorageCapacityMetrics({
    generalDocs: docs,
    incomingLetters: incoming,
    totalCapacityBytes: 15 * BYTES_PER_GB
  });
  assert.equal(mHealthy.vaultUsedBytes, 5 * BYTES_PER_GB);
  assert.equal(mHealthy.incomingUsedBytes, 1 * BYTES_PER_GB);
  assert.equal(mHealthy.usedBytes, 6 * BYTES_PER_GB);
  assert.equal(mHealthy.freeBytes, 9 * BYTES_PER_GB);
  assert.equal(mHealthy.usedBytes + mHealthy.freeBytes, mHealthy.totalCapacityBytes);
  assert.equal(Math.round(mHealthy.usedPercent), 40);
  assert.equal(Math.round(mHealthy.freePercent), 60);
  assert.equal(mHealthy.statusLevel, 'healthy');
  assert.equal(mHealthy.usedByGroupBytes.documents, 2 * BYTES_PER_GB);
  assert.equal(mHealthy.usedByGroupBytes.images, 1 * BYTES_PER_GB);
  assert.equal(mHealthy.usedByGroupBytes.media, 1 * BYTES_PER_GB);
  assert.equal(mHealthy.usedByGroupBytes.archives, 1 * BYTES_PER_GB);
  assert.equal(mHealthy.usedByGroupBytes.incoming, 1 * BYTES_PER_GB);

  // Ambang peringatan (>= 75%) dan kritis (>= 90%)
  const mWarn = computeStorageCapacityMetrics({
    generalDocs: [{ fileName: 'Big.zip', fileSizeBytes: 12 * BYTES_PER_GB }],
    totalCapacityBytes: 15 * BYTES_PER_GB
  });
  assert.equal(mWarn.statusLevel, 'warning');

  const mCrit = computeStorageCapacityMetrics({
    generalDocs: [{ fileName: 'Huge.zip', fileSizeBytes: 14 * BYTES_PER_GB }],
    totalCapacityBytes: 15 * BYTES_PER_GB
  });
  assert.equal(mCrit.statusLevel, 'critical');

  // Pastikan UI Gudang File menampilkan Ruang Digunakan, Ruang Kosong, Total Kapasitas, & modal Atur Kapasitas
  const [gdViewSrc, mhViewSrc, cssSrc] = await Promise.all([
    fs.readFile(path.resolve('js/ui/generalDocsView.js'), 'utf8'),
    fs.readFile(path.resolve('js/ui/mobileHomeView.js'), 'utf8'),
    fs.readFile(path.resolve('css/app.css'), 'utf8')
  ]);
  assert.match(gdViewSrc, /id="gd-storage-capacity-card"/);
  assert.match(gdViewSrc, /Ruang Digunakan/);
  assert.match(gdViewSrc, /Ruang Kosong/);
  assert.match(gdViewSrc, /Total Kapasitas/);
  assert.match(gdViewSrc, /id="btn-gd-config-capacity"/);
  assert.match(gdViewSrc, /id="gd-capacity-modal"/);
  assert.match(mhViewSrc, /computeStorageCapacityMetrics/);
  assert.match(cssSrc, /\.doc-vault-storage-card\s*\{/);
});

test('Kuota Live Akun Google Drive (400 GB / 5 TB): code.gs, workspace.mjs GET drive_storage_quota, & UI', async () => {
  const { BYTES_PER_GB, computeStorageCapacityMetrics, formatStorageCapacitySize } = await import('../js/letters/generalDocs.js');
  const [codeRoot, codeApp] = await Promise.all([
    fs.readFile(path.resolve('code.gs'), 'utf8'),
    fs.readFile(path.resolve('apps-script/Code.gs'), 'utf8')
  ]);
  assert.equal(codeRoot, codeApp, 'code.gs dan apps-script/Code.gs wajib identik byte-per-byte');
  assert.match(codeRoot, /function getDriveStorageQuotaSafe\(\)/);
  assert.match(codeRoot, /DriveApp\.getStorageLimit\(\)/);
  assert.match(codeRoot, /action === 'get_storage_quota'/);
  assert.equal(codeRoot.includes('.setSharing('), false, 'code.gs tidak boleh memakai .setSharing(');

  // Hitung kapasitas live 400 GB & 5 TB (5120 GB)
  assert.equal(formatStorageCapacitySize(5120 * BYTES_PER_GB), '5 TB');
  const live400 = computeStorageCapacityMetrics({
    generalDocs: [{ fileName: 'Laporan.pdf', fileKind: 'pdf', typeGroup: 'documents', fileSizeBytes: 10 * BYTES_PER_GB }],
    incomingLetters: [{ fileSizeBytes: 2 * BYTES_PER_GB }],
    liveDriveQuota: {
      limitBytes: 400 * BYTES_PER_GB,
      usedBytes: 120 * BYTES_PER_GB,
      freeBytes: 280 * BYTES_PER_GB,
      accountEmail: 'tuancraf1@gmail.com',
      fetchedAt: new Date().toISOString()
    }
  });
  assert.equal(live400.isLiveDriveQuota, true);
  assert.equal(live400.totalCapacityBytes, 400 * BYTES_PER_GB);
  assert.equal(live400.usedBytes, 120 * BYTES_PER_GB);
  assert.equal(live400.freeBytes, 280 * BYTES_PER_GB);
  assert.equal(live400.appUsedBytes, 12 * BYTES_PER_GB);
  assert.equal(live400.otherDriveUsedBytes, 108 * BYTES_PER_GB);
  assert.equal(live400.driveAccountEmail, 'tuancraf1@gmail.com');

  // Login dan uji endpoint backend GET action=drive_storage_quota
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();
  const loginRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'login',
    body: { username: 'admin', password: TEST_ENV.INITIAL_ADMIN_PASSWORD },
    fetchImpl: async () => new Response(JSON.stringify({ ok: true }), { status: 200 })
  });
  assert.equal(loginRes.status, 200);
  const { token } = await loginRes.json();

  // Skenario 1: GAS versi lama mengembalikan "Aksi tidak dikenali" -> needGasUpdate: true (HTTP 200)
  const oldGasRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'drive_storage_quota',
    query: { force: '1' },
    token,
    fetchImpl: async () => new Response(JSON.stringify({
      ok: false,
      error: 'Aksi tidak dikenali: get_storage_quota'
    }), { status: 200 })
  });
  assert.equal(oldGasRes.status, 200);
  const oldJson = await oldGasRes.json();
  assert.equal(oldJson.ok, false);
  assert.equal(oldJson.needGasUpdate, true);

  // Skenario 2: GAS terbaru mengembalikan kuota asli 400 GB dari DriveApp -> tersimpan di driveStatus.storageQuota
  const liveGasRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'drive_storage_quota',
    query: { force: '1' },
    token,
    fetchImpl: async () => new Response(JSON.stringify({
      ok: true,
      storageQuota: {
        limitBytes: 400 * BYTES_PER_GB,
        usedBytes: 50 * BYTES_PER_GB,
        freeBytes: 350 * BYTES_PER_GB,
        accountEmail: 'tuancraf1@gmail.com',
        source: 'drive_app',
        fetchedAt: new Date().toISOString()
      },
      syncedAt: new Date().toISOString()
    }), { status: 200 })
  });
  assert.equal(liveGasRes.status, 200);
  const liveJson = await liveGasRes.json();
  assert.equal(liveJson.ok, true);
  assert.equal(liveJson.storageQuota.limitBytes, 400 * BYTES_PER_GB);
  assert.equal(liveJson.driveStatus.storageQuota.limitBytes, 400 * BYTES_PER_GB);
  assert.equal(liveJson.driveStatus.accountEmail, 'tuancraf1@gmail.com');

  const gdViewSrc = await fs.readFile(path.resolve('js/ui/generalDocsView.js'), 'utf8');
  assert.match(gdViewSrc, /id="btn-gd-sync-quota"/);
  assert.match(gdViewSrc, /Live Google Drive/);
});
