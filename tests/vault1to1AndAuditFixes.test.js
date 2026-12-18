import test from 'node:test';
import assert from 'node:assert/strict';
import zlib from 'node:zlib';

import { sanitizeDocumentHtml } from '../js/utils/htmlSanitizer.js';
import { cleanSmartPageHtmlForStorage, buildDocModelFromSmartPagesData } from '../js/ui/smartWordCanvas.js';
import { store, createEmptyDocumentModel } from '../js/state.js';
import { getTypeLabel, registerBatchVerificationsInCloud } from '../js/letters/verification.js';
import {
  normalizeSignatureConfig,
  buildRecipientDocModel,
  matchBestExcelHeader
} from '../js/letters/mailMerge.js';
import { DEFAULT_SCHOOL_PROFILE } from '../js/letters/schoolProfile.js';
import { renderDocx, getProfile } from '../js/docx/render.js';
import { readZipPackage } from '../js/utils/zip.js';
import { renderDocModelToVectorPdf } from '../js/utils/vectorPdfEngine.js';
import { handleWorkspaceRequest } from '../netlify/functions/workspace.mjs';
import { BLOB_KEYS, getUnitBlob, setUnitBlob } from '../netlify/functions/_lib/workspaceStore.mjs';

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

test('htmlSanitizer & cleanSmartPageHtmlForStorage: mempertahankan <font> sebagai <span style> dan membersihkan UI editor', () => {
  const sanitized = sanitizeDocumentHtml('<p><font face="Georgia" size="5" color="#112233">Teks Resmi</font></p>', { mode: 'document' });
  assert.ok(sanitized.includes('<span'), 'Tag <font> harus dikonversi menjadi <span>');
  assert.ok(/font-family\s*:\s*Georgia/i.test(sanitized), `Harus memuat font-family Georgia: ${sanitized}`);
  assert.ok(/font-size\s*:\s*18pt/i.test(sanitized), `Size 5 harus menjadi 18pt: ${sanitized}`);
  assert.ok(/color\s*:\s*#112233/i.test(sanitized), `Harus memuat color #112233: ${sanitized}`);

  const dirtyHtml = `
    <div data-floating-qr="true" style="position:absolute;">QR Overlay</div>
    <table class="word-table word-table-whole-selected is-dragging"><tbody><tr><td>Sel</td></tr></tbody></table>
    <p><font face="Arial" size="3" color="#0f172a">Isi 1:1</font></p>
  `;
  const cleaned = cleanSmartPageHtmlForStorage(dirtyHtml);
  assert.ok(!cleaned.includes('data-floating-qr'), 'Overlay QR melayang wajib dibuang');
  assert.ok(!cleaned.includes('word-table-whole-selected'), 'Class seleksi sementara wajib dibuang');
  assert.ok(!cleaned.includes('is-dragging'), 'Class drag sementara wajib dibuang');
  assert.ok(cleaned.includes('Isi 1:1') && cleaned.includes('Arial'));
});

test('Gudang Surat 1:1: _mergeVaultCloudWithLocalCache, loadLetterToCanvas & versionHistory menjaga isi 1:1 utuh', () => {
  const nowIso = new Date().toISOString();
  const sampleDoc = createEmptyDocumentModel('suratDinas');
  sampleDoc.meta.title = 'SURAT UJI 1:1';
  const customKop = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
  const snapV1 = {
    version: 2,
    pages: [{ id: 'p1', html: '<p><span style="font-family:Georgia;font-size:14pt;">Isi Versi 1</span></p>' }],
    letterOptions: { paperSize: 'f4', fontSizePt: 13, marginLeftMm: 30 },
    kopImage: customKop,
    schoolProfile: { schoolName: 'SMK IT Al-Hawari Custom', kopImage: customKop }
  };

  // Remote summary with hasExternalDetail: true must not wipe matching local 1:1 body
  const merged = store._mergeVaultCloudWithLocalCache(
    [{ id: 'vault-1to1-test', title: 'SURAT UJI 1:1', hasExternalDetail: true, updatedAt: nowIso }],
    [{
      id: 'vault-1to1-test',
      title: 'SURAT UJI 1:1',
      unitId: 'smk',
      updatedAt: nowIso,
      document: sampleDoc,
      smartPagesSnapshot: snapV1,
      versionHistory: []
    }]
  );
  assert.equal(merged.length, 1);
  assert.ok(merged[0].smartPagesSnapshot?.pages?.length === 1, 'Snapshot 1:1 lokal harus bertahan saat remote mengirim summary external detail');
  assert.equal(merged[0].smartPagesSnapshot.kopImage, customKop);

  const prevState = JSON.parse(JSON.stringify(store.state));
  try {
    const saved = store.addLetterVaultEntry({
      id: 'vault-1to1-roundtrip',
      title: 'Uji Roundtrip 1:1',
      unitId: 'smk',
      document: sampleDoc,
      smartPagesSnapshot: snapV1
    });
    assert.ok(saved?.id);

    // Update entry with v2 and check versionHistory restore brings v1 smartPagesSnapshot back
    const snapV2 = {
      ...snapV1,
      pages: [{ id: 'p1', html: '<p>Isi Versi 2</p>' }],
      letterOptions: { paperSize: 'a4', fontSizePt: 11, marginLeftMm: 20 }
    };
    const updated = store.updateLetterVaultEntry(saved.id, {
      title: 'Uji Roundtrip 1:1',
      unitId: 'smk',
      document: sampleDoc,
      smartPagesSnapshot: snapV2
    });
    assert.ok(Array.isArray(updated.versionHistory) && updated.versionHistory.length >= 1);
    const v1Ver = updated.versionHistory.find(v => v.smartPagesSnapshot?.pages?.[0]?.html?.includes('Isi Versi 1'));
    assert.ok(v1Ver, 'VersionHistory harus menyimpan smartPagesSnapshot versi sebelumnya');

    const restored = store.restoreLetterVaultVersion(saved.id, v1Ver.id || v1Ver.versionId);
    assert.ok(restored?.smartPagesSnapshot?.pages?.[0]?.html?.includes('Isi Versi 1'));

    const loaded = store.loadLetterToCanvas(saved.id, { preserveExact: true });
    assert.equal(loaded, true);
    const activeSmart = store.getState().smartDocument;
    assert.ok(activeSmart?.pages?.[0]?.html?.includes('Isi Versi 1'));
    assert.equal(activeSmart?.schoolProfile?.kopImage, customKop);
    assert.equal(store.getLetterOptions().paperSize, 'f4');
  } finally {
    store.setState(prevState, false);
  }
});

test('verification.js: getTypeLabel mengembalikan string & registerBatchVerificationsInCloud wajib all-or-nothing', async () => {
  const label = getTypeLabel('ST');
  assert.equal(typeof label, 'string');
  assert.ok(label.includes('Surat Tugas'), `Label ST harus teks biasa yang menjelaskan Surat Tugas, didapat: ${label}`);

  const origFetch = globalThis.fetch;
  let callIdx = 0;
  try {
    globalThis.fetch = async () => {
      callIdx++;
      if (callIdx === 1) {
        return new Response(JSON.stringify({
          ok: true,
          results: [{ ok: true, id: 'VER-001' }]
        }), { status: 200 });
      }
      return new Response(JSON.stringify({ ok: false, error: 'Gagal batch chunk 2' }), { status: 500 });
    };

    const items = Array.from({ length: 42 }, (_, i) => ({
      id: `VER-${String(i + 1).padStart(3, '0')}`,
      manageToken: `tok-${i}`
    }));
    const partialRes = await registerBatchVerificationsInCloud(items, { chunkSize: 40 });
    assert.equal(partialRes.ok, false, 'Kegagalan sebagian chunk harus membuat ok=false');
    assert.equal(partialRes.totalCount, 42);
    assert.ok(partialRes.registeredCount < partialRes.totalCount);
  } finally {
    globalThis.fetch = origFetch;
  }
});

test('mailMerge.js: normalizeSignatureConfig leftTitle, variabel sistem, requireExplicitVerification, dan filter stop-word', () => {
  const sigCfg = normalizeSignatureConfig({
    leftEnabled: true,
    leftTitle: 'Bendahara Sekolah',
    leftName: 'Siti Aminah'
  });
  assert.equal(sigCfg.leftTitle, 'Bendahara Sekolah');

  const recipientDoc = buildRecipientDocModel(
    {
      title: 'SURAT TAGIHAN',
      masterMode: 'canvas_html',
      nomorPattern: '421.3/{urut}/TAG.SMKITA/{bulanRomawi}/{tahun}',
      tableConfig: {
        mode: 'breakdown_rows',
        breakdownItems: [{ label: 'SPP Bulanan', field: 'Nominal SPP' }]
      },
      masterPages: [
        {
          id: 'p1',
          html: '<p>Urut: {{No_Urut}} | Kepsek: {{Nama_Kepsek}} ({{NIP_Kepsek}}) | Total: {{Total_Tagihan}} ({{Total_Tagihan_Terbilang}})</p>'
        }
      ],
      signatureConfig: {
        rightRole: 'kepala_sekolah',
        showSignatureBox: true
      }
    },
    {
      unitId: 'smk',
      recipientName: 'Budi Santoso',
      primaryRow: { 'Nama Siswa': 'Budi Santoso', 'Nominal SPP': '250000' },
      rows: [{ 'Nama Siswa': 'Budi Santoso', 'Nominal SPP': '250000' }]
    },
    0,
    {
      schoolProfile: { ...DEFAULT_SCHOOL_PROFILE, principalName: 'Dian Nurhamdani, S.Pd.', principalNip: '19850101' },
      buildDocModelFromPages: (data) => buildDocModelFromSmartPagesData(data),
      requireExplicitVerification: true
    }
  );
  const combinedText = JSON.stringify(recipientDoc.blocks);
  assert.ok(combinedText.includes('Urut: 001'), `No_Urut harus terisi: ${combinedText}`);
  assert.ok(combinedText.includes('Dian Nurhamdani, S.Pd.'), `Nama_Kepsek harus terisi: ${combinedText}`);
  assert.ok(combinedText.includes('250.000'), `Total_Tagihan harus terisi: ${combinedText}`);
  assert.ok(/dua ratus lima puluh ribu/i.test(combinedText), `Total_Tagihan_Terbilang harus terisi: ${combinedText}`);

  const sigBlock = recipientDoc.blocks.find(b => b.type === 'letterSignature');
  assert.notEqual(sigBlock?.qrMode, 'embed', 'requireExplicitVerification=true tanpa verificationEntry tidak boleh langsung embed QR');

  // Stop-word "dan" / "di" tidak boleh memicu match ke kolom berisi kata "dari"/"dan" saja
  const noMatch = matchBestExcelHeader('dan di ke', ['Nama Siswa', 'Alamat Rumah', 'Tanggal Masuk']);
  assert.equal(noMatch, '');
});

test('render.js OOXML: justify -> both, citation/crossRef terbungkus <w:p>, dan profil landscape tidak bermutasi', async () => {
  const beforeWidth = getProfile('suratDinas').page.width;
  const beforeHeight = getProfile('suratDinas').page.height;

  const doc = createEmptyDocumentModel('suratDinas');
  doc.pageSetup = { paperSize: 'a4', orientation: 'landscape' };
  doc.blocks = [
    { type: 'paragraph', align: 'justify', runs: [{ text: 'Paragraf rata kanan-kiri sejati.' }] },
    { type: 'citation', refId: 'PERMENDIKBUD-2024' },
    { type: 'crossRef', prefix: 'Lihat', targetId: 'Lampiran-1' }
  ];

  const docxBytes = await renderDocx(doc, 'uint8array');
  const zip = await readZipPackage(docxBytes);
  const docXml = await zip.file('word/document.xml').async('string');

  assert.ok(docXml.includes('w:val="both"'), 'align="justify" harus dirender sebagai w:val="both"');
  assert.ok(!docXml.includes('w:val="justify"'), 'OOXML tidak boleh memakai w:val="justify"');
  assert.ok(docXml.includes('<w:p><w:r><w:t>[PERMENDIKBUD-2024]</w:t></w:r></w:p>'), 'citation harus dibungkus <w:p>');
  assert.ok(docXml.includes('Lihat'), 'crossRef prefix harus terender');
  assert.ok(!/<w:body>\s*<w:r>|<\/w:p>\s*<w:r>/.test(docXml), 'Tidak boleh ada <w:r> yatim di luar <w:p>');

  // Ensure shared profile dimensions remain portrait
  assert.equal(getProfile('suratDinas').page.width, beforeWidth);
  assert.equal(getProfile('suratDinas').page.height, beforeHeight);
});

test('vectorPdfEngine.js: profil suratdinasf4 case-insensitive, options precedence, penomoran Romawi, dan blockquote', async () => {
  const doc = createEmptyDocumentModel('suratDinas');
  doc.profileKey = 'suratdinasf4';
  doc.letterData = {
    options: {
      paperSize: 'f4',
      orientation: 'portrait',
      pageNumbering: { enabled: true, format: 'lowerRoman', startAt: 2 }
    }
  };
  doc.blocks = [
    { type: 'blockquote', text: 'Kutipan resmi peraturan sekolah dalam kotak.' }
  ];

  const res = await renderDocModelToVectorPdf(doc, { outputType: 'uint8array' });
  assert.equal(res.vector, true);
  assert.equal(res.pageCount, 1);

  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const parsed = await pdfjs.getDocument({ data: new Uint8Array(res.bytes) }).promise;
  const page1 = await parsed.getPage(1);
  const vp = page1.getViewport({ scale: 1 });
  // F4 height = 330mm = ~935.43pt (A4 = ~841.89pt)
  assert.ok(vp.height > 920, `Tinggi halaman F4 harus > 920pt, didapat ${vp.height}`);

  const tc = await page1.getTextContent();
  const txt = tc.items.map(i => i.str).join(' ');
  assert.ok(txt.includes('Kutipan resmi peraturan sekolah'), 'Blockquote harus terender ke PDF vektor');
  assert.ok(/\bii\b/.test(txt), `Nomor halaman lowerRoman startAt=2 harus merender "ii", didapat: ${txt}`);
});

test('workspace.mjs: admin lintas unit get_vault_detail, approve_acc SMP + HMAC seal, dan restore apiVault global', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();

  const adminLogin = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'login',
    body: { username: 'admin', password: TEST_ENV.INITIAL_ADMIN_PASSWORD }
  });
  assert.equal(adminLogin.status, 200);
  const adminLoginJson = await adminLogin.json();
  const adminToken = adminLoginJson.token;

  // Simpan detail arsip Gudang milik SMP sementara session activeUnit bisa smk
  await setUnitBlob(wsStore, 'smp', BLOB_KEYS.VAULT_DETAIL_PREFIX + 'vault-smp-cross', {
    id: 'vault-smp-cross',
    title: 'Surat SMP Lintas Unit',
    unitId: 'smp',
    smartPagesSnapshot: { version: 2, pages: [{ id: 'p1', html: '<p>Konten SMP 1:1</p>' }] }
  });

  // Query tanpa ?unit=smp harus tetap menemukan detail SMP lewat fallback lintas unit untuk Admin
  const detailRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'get_vault_detail',
    query: { id: 'vault-smp-cross' },
    token: adminToken
  });
  assert.equal(detailRes.status, 200);
  const detailJson = await detailRes.json();
  assert.equal(detailJson.ok, true);
  assert.equal(detailJson.unitId, 'smp');
  assert.equal(detailJson.item?.title, 'Surat SMP Lintas Unit');
  assert.equal(detailJson.item?.smartPagesSnapshot?.pages?.[0]?.html, '<p>Konten SMP 1:1</p>');

  // Record outgoing SMP letter and approve ACC as Admin without ?unit=smp on approve_acc
  const recRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'record_outgoing',
    query: { unit: 'smp' },
    token: adminToken,
    body: {
      requestAcc: true,
      signerRole: 'kepala_sekolah',
      entry: {
        id: 'out-smp-acc-test',
        unitId: 'smp',
        title: 'Surat Tugas SMP Uji',
        nomorSurat: '421.2/001/ST.SMPITA/XII/2026',
        typeCode: 'ST',
        year: 2026,
        sequenceNumber: 1,
        signerRole: 'kepala_sekolah',
        signerName: 'Yangyang Budiman, S.Pd.'
      }
    }
  });
  assert.ok(recRes.status === 200 || recRes.status === 201, `record_outgoing status harus 200/201, didapat ${recRes.status}`);

  const accRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'approve_acc',
    token: adminToken,
    body: {
      outgoingId: 'out-smp-acc-test',
      signerRole: 'kepala_sekolah'
    }
  });
  assert.equal(accRes.status, 200);
  const accJson = await accRes.json();
  assert.equal(accJson.ok, true);
  assert.equal(accJson.item?.unitId, 'smp');
  assert.equal(accJson.item?.accStatus, 'approved');
  assert.ok(accJson.item?.verificationUrl, 'Harus menghasilkan verificationUrl saat ACC');

  // Verify global apiVault is exported and restored cleanly in backup
  await wsStore.setJSON(BLOB_KEYS.API_VAULT, [
    { id: 'key-1', label: 'Gemini Primary', provider: 'gemini', apiKey: 'AIzaSyTestKey123456' }
  ]);
  const backupRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'GET',
    action: 'export_backup',
    token: adminToken
  });
  assert.equal(backupRes.status, 200);
  const backupJson = await backupRes.json();
  assert.ok(backupJson.compressedBackupGzipB64, 'export_backup harus mengembalikan compressedBackupGzipB64');
  const decodedBackup = JSON.parse(zlib.gunzipSync(Buffer.from(backupJson.compressedBackupGzipB64, 'base64')).toString('utf8'));
  assert.ok(Array.isArray(decodedBackup.global?.apiVault) && decodedBackup.global.apiVault.length === 1);

  await wsStore.setJSON(BLOB_KEYS.API_VAULT, []);
  const restoreRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'restore_backup',
    token: adminToken,
    body: { backup: decodedBackup }
  });
  assert.equal(restoreRes.status, 200);
  const restoredVault = await wsStore.get(BLOB_KEYS.API_VAULT, { type: 'json' });
  assert.equal(restoredVault.length, 1);
  assert.equal(restoredVault[0].label, 'Gemini Primary');
});

test('Backend handleUpdateOutgoingQr menerima perubahan spasi/tata letak murni & menolak perubahan isi teks (403)', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();
  const loginRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'login',
    body: { username: 'admin', password: TEST_ENV.INITIAL_ADMIN_PASSWORD }
  });
  assert.equal(loginRes.status, 200);
  const loginData = await loginRes.json();
  const adminToken = loginData.token;

  await setUnitBlob(wsStore, 'smk', BLOB_KEYS.OUTGOING_LIST, [
    {
      id: 'out-layout-1',
      unitId: 'smk',
      nomorSurat: '005/052/UND.SMKITA/XII/2026',
      title: 'Surat Undangan',
      recipientName: 'Wali Murid',
      isVerifiedSah: true,
      verificationStatus: 'sah',
      smartPagesSnapshot: {
        pages: [{ id: 'p1', html: '<p>Kepala Sekolah,</p><p><strong>Dian Nurhamdani, S.Pd.</strong></p>' }]
      }
    }
  ]);

  // 1. Ubah posisi marginTop + tambah spacer kosong <br> (teks tetap sama persis) -> HARUS DITERIMA (200)
  const okRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'update_outgoing_qr',
    token: adminToken,
    body: {
      outgoingId: 'out-layout-1',
      qrPlacement: { pageIndex: 0, xPct: 68, yPct: 72, sizePx: 76, customPositioned: true },
      smartPagesSnapshot: {
        pages: [{ id: 'p1', html: '<p>Kepala Sekolah,</p><p style="margin-top: 48px;"><br data-qr-spacer="1"><strong>Dian Nurhamdani, S.Pd.</strong></p>' }]
      }
    }
  });
  assert.equal(okRes.status, 200);
  const okData = await okRes.json();
  assert.equal(okData.ok, true);
  assert.match(okData.item.smartPagesSnapshot.pages[0].html, /margin-top:\s*48px/);

  // 2. Simulasi round-trip DOM: entitas HTML (&amp;, &#39;, &quot;, &ndash;, &nbsp;) + sync Nomor surat resmi + tag <style> pada snapshot asal -> HARUS DITERIMA (200)
  await setUnitBlob(wsStore, 'smk', BLOB_KEYS.OUTGOING_LIST, [
    {
      id: 'out-layout-1',
      unitId: 'smk',
      nomorSurat: '005/052/UND.SMKITA/XII/2026',
      title: 'Surat Undangan',
      recipientName: 'Wali Murid',
      isVerifiedSah: true,
      verificationStatus: 'sah',
      smartPagesSnapshot: {
        pages: [{
          id: 'p1',
          html: '<style>.x{color:red}</style><p class="smart-doc-nomor" data-smart-role="nomor">Nomor: -</p><p>SMP &amp; SMK &#39;Al-Hawari&#39; &quot;Resmi&quot; &ndash;&nbsp;Kepala Sekolah,</p><p><strong>Dian Nurhamdani, S.Pd.</strong></p>'
        }]
      }
    }
  ]);

  const entitySyncedRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'update_outgoing_qr',
    token: adminToken,
    body: {
      outgoingId: 'out-layout-1',
      qrPlacement: { pageIndex: 0, xPct: 70, yPct: 74, sizePx: 60, customPositioned: true },
      smartPagesSnapshot: {
        pages: [{
          id: 'p1',
          html: '<p class="smart-doc-nomor" data-smart-role="nomor">Nomor: 005/052/UND.SMKITA/XII/2026</p><p>SMP &amp; SMK \'Al-Hawari\' "Resmi" – Kepala Sekolah,</p><p style="margin-top: 64px;"><strong>Dian Nurhamdani, S.Pd.</strong></p>'
        }]
      }
    }
  });
  assert.equal(entitySyncedRes.status, 200);

  // 3. Coba ubah teks "Dian" -> "Budi" via endpoint ini -> HARUS DITOLAK (403)
  const tamperRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'update_outgoing_qr',
    token: adminToken,
    body: {
      outgoingId: 'out-layout-1',
      qrPlacement: { pageIndex: 0, xPct: 68, yPct: 72, sizePx: 76, customPositioned: true },
      smartPagesSnapshot: {
        pages: [{ id: 'p1', html: '<p>Kepala Sekolah,</p><p><strong>Budi Nurhamdani, S.Pd.</strong></p>' }]
      }
    }
  });
  assert.equal(tamperRes.status, 403);
});

test('findOutgoingItemWithUnit simetris lintas unit (?unit=smp menemukan item di smk) & update_outgoing_from_editor menjaga QR/nomor', async () => {
  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();
  const loginRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'login',
    body: { username: 'admin', password: TEST_ENV.INITIAL_ADMIN_PASSWORD }
  });
  assert.equal(loginRes.status, 200);
  const adminToken = (await loginRes.json()).token;

  // Simpan arsip SMP (#053) di dalam blob 'smk' (kasus historis lintas unit)
  await setUnitBlob(wsStore, 'smk', BLOB_KEYS.OUTGOING_LIST, [
    {
      id: 'out-pip-053',
      unitId: 'smp',
      sequenceNumber: 53,
      year: 2025,
      nomorSurat: '421.2/053/KET.SMPITA/IX/2025',
      title: 'Surat Keterangan Pencairan Dana PIP',
      perihal: 'Pencairan Dana PIP',
      recipientName: 'Nadya',
      tanggalSurat: '15 September 2025',
      typeCode: 'KET',
      signerRole: 'kepala_sekolah',
      signerName: 'Yangyang Budiman, S.Pd.',
      isVerifiedSah: true,
      verificationStatus: 'sah',
      verificationId: 'ver-pip-053',
      qrDataUrl: 'data:image/png;base64,iVBORw0KGgo=',
      smartPagesSnapshot: {
        pages: [{ id: 'p1', html: '<p>Kepala Sekolah</p><p>Yangyang Budiman, S.Pd.</p>' }]
      }
    }
  ]);
  await verifyStore.setJSON('ver-pip-053', {
    verificationId: 'ver-pip-053',
    title: 'Surat Keterangan Pencairan Dana PIP',
    recipientName: 'Nadya',
    nomorSurat: '421.2/053/KET.SMPITA/IX/2025',
    status: 'sah'
  });

  // 1. Panggil update_outgoing_qr dengan ?unit=smp -> HARUS ketemu di smk (200, bukan 404!)
  const qrRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'update_outgoing_qr',
    query: { unit: 'smp' },
    token: adminToken,
    body: {
      outgoingId: 'out-pip-053',
      qrPlacement: { pageIndex: 0, xPct: 72, yPct: 76, sizePx: 76, customPositioned: true },
      smartPagesSnapshot: {
        pages: [{ id: 'p1', html: '<p>Kepala Sekolah</p><p style="margin-top: 64px;">Yangyang Budiman, S.Pd.</p>' }]
      }
    }
  });
  assert.equal(qrRes.status, 200);
  const qrJson = await qrRes.json();
  assert.equal(qrJson.unitId, 'smk');
  assert.equal(qrJson.item.qrPlacement.sizePx, 76);

  // 2. Panggil update_outgoing_from_editor dari Word Pro -> harus perbarui item yang sama tanpa duplikat
  const updRes = await callWorkspace({
    wsStore,
    verifyStore,
    method: 'POST',
    action: 'update_outgoing_from_editor',
    query: { unit: 'smp' },
    token: adminToken,
    body: {
      outgoingId: 'out-pip-053',
      signerRole: 'kepala_sekolah',
      archiveFormat: 'pdf',
      entry: {
        id: 'out-pip-053',
        title: 'Surat Keterangan Pencairan Dana PIP (Revisi Rapi)',
        perihal: 'Pencairan Dana PIP',
        recipientName: 'Nadya Putri',
        tanggalSurat: '15 September 2025',
        nomorSurat: '421.2/053/KET.SMPITA/IX/2025',
        typeCode: 'KET',
        qrPlacement: { pageIndex: 0, xPct: 74, yPct: 78, sizePx: 60, customPositioned: true },
        smartPagesSnapshot: {
          pages: [{ id: 'p1', html: '<p>Surat resmi rapi.</p><p>Kepala Sekolah</p><p style="margin-top: 70px;">Yangyang Budiman, S.Pd.</p>' }]
        }
      }
    }
  });
  assert.equal(updRes.status, 200);
  const updJson = await updRes.json();
  assert.equal(updJson.item.id, 'out-pip-053');
  assert.equal(updJson.item.sequenceNumber, 53);
  assert.equal(updJson.item.verificationId, 'ver-pip-053');
  assert.equal(updJson.item.title, 'Surat Keterangan Pencairan Dana PIP (Revisi Rapi)');
  assert.equal(updJson.item.qrPlacement.sizePx, 60);

  const listAfter = await getUnitBlob(wsStore, 'smk', BLOB_KEYS.OUTGOING_LIST, { type: 'json' });
  assert.equal(listAfter.length, 1, 'Update dari Word Pro tidak boleh membuat duplikat di Surat Keluar');
  const verAfter = await verifyStore.get('ver-pip-053', { type: 'json' });
  assert.equal(verAfter.recipientName, 'Nadya Putri');
});
