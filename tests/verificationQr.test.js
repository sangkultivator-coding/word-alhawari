/**
 * tests/verificationQr.test.js - Unit & Integration Tests for Surat Keluar Digital QR Verification (Option B)
 */

import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { DOMParser as XmlDomParser } from '@xmldom/xmldom';
import {
  buildVerificationId,
  generateManageToken,
  buildVerificationUrl,
  generateQrPngDataUrl,
  buildSignerSelectionInfo,
  buildQrCaptionLines,
  formatSignerNipLine,
  buildTypeSpecificVerificationDetails,
  buildVerificationPayload,
  applySignatureModeToDocModel
} from '../js/letters/verification.js';
import {
  buildPrintQrBoxHtml,
  runDocumentPreFlightCheck,
  scanDocumentBracketPlaceholders,
  clampOutgoingQrSizePx,
  buildSignerRoleSelectorHtml,
  issueCanvasQrOnly,
  authorizeAndRecordOutgoing
} from '../js/ui/printChoiceModal.js';
import {
  renderReadOnlyDocumentHtml,
  extractMailMergeRecipientGroups,
  buildOutgoingPagesDocModel
} from '../js/ui/outgoingLettersView.js';
import { runBatchPdfZipInWorker } from '../js/workers/workerClient.js';
import {
  computePrintableDimsMm,
  normalizeQrPlacement,
  findPreferredSignatureQrPlacement,
  calibratePlacementFromDom,
  buildFloatingQrElementHtml,
  buildFloatingQrContextMenuHtml,
  mountInteractiveFloatingQr
} from '../js/ui/qrFloatingHelper.js';
import { attachInteractiveTables } from '../js/ui/tableInteraction.js';
import { buildSuratTugasSppdDocModel } from '../js/letters/templates/suratTugasSppd.js';
import { DEFAULT_SCHOOL_PROFILE, getDefaultSchoolProfileForUnit } from '../js/letters/schoolProfile.js';
import { sanitizeSignatureDataUrl, stripWhiteBackgroundAndTrimImageData } from '../js/letters/signatureMedia.js';
import { buildVerificationCardHtml } from '../js/ui/verifyView.js';
import { BLOB_KEYS, setUnitBlob } from '../netlify/functions/_lib/workspaceStore.mjs';
import { suratKeteranganTemplate } from '../js/letters/templates/suratKeterangan.js';
import { renderDocx } from '../js/docx/render.js';
import { readZipPackage } from '../js/utils/zip.js';
import { store } from '../js/state.js';
import { handleVerifyRequest } from '../netlify/functions/verify-letter.mjs';

function createMockBlobStore() {
  const map = new Map();
  return {
    async get(key, options = {}) {
      if (!map.has(key)) return null;
      const val = map.get(key);
      return options?.type === 'json' ? JSON.parse(val) : val;
    },
    async setJSON(key, value, options = {}) {
      if (options?.onlyIfNew && map.has(key)) {
        return { modified: false, etag: 'existing' };
      }
      map.set(key, JSON.stringify(value));
      return { modified: true, etag: 'etag-1' };
    }
  };
}

test('QR PNG Generator menghasilkan data URL PNG valid di Node/Browser tanpa canvas', () => {
  const vId = buildVerificationId('KET', 2026);
  assert.match(vId, /^SMKIT-2026-KET-[A-Z0-9]{8}$/);

  const url = buildVerificationUrl(vId, 'https://copilot-dokumen-alhawari.netlify.app');
  assert.equal(url, `https://copilot-dokumen-alhawari.netlify.app/?v=${vId}`);

  const dataUrl = generateQrPngDataUrl(url);
  assert.ok(dataUrl.startsWith('data:image/png;base64,'));

  const bytes = Buffer.from(dataUrl.split(',')[1], 'base64');
  // Check PNG 8-byte signature
  assert.deepEqual([...bytes.subarray(0, 8)], [137, 80, 78, 71, 13, 10, 26, 10]);
  assert.equal(bytes.subarray(12, 16).toString('ascii'), 'IHDR');
  assert.ok(bytes.includes(Buffer.from('IDAT', 'ascii')));
  assert.ok(bytes.includes(Buffer.from('IEND', 'ascii')));
});

test('Pemilihan Pejabat Pengesahan mendukung Kepala Sekolah, Tata Usaha (TU), dan Kepsek & TU', () => {
  const customSchool = {
    ...DEFAULT_SCHOOL_PROFILE,
    name: 'SMK IT Al-Hawari',
    principalName: 'Dian Nurhadian, S.Pd.',
    principalTitle: 'Kepala Sekolah',
    tuName: 'Hendra Wijaya, S.Kom.',
    tuTitle: 'Kepala Tata Usaha'
  };

  const kepsek = buildSignerSelectionInfo(customSchool, 'kepala_sekolah');
  assert.equal(kepsek.signerRole, 'kepala_sekolah');
  assert.equal(kepsek.signerName, 'Dian Nurhadian, S.Pd.');
  assert.match(kepsek.verificationStatement, /atas nama Kepala Sekolah/i);

  const tu = buildSignerSelectionInfo(customSchool, 'tata_usaha');
  assert.equal(tu.signerRole, 'tata_usaha');
  assert.equal(tu.signerName, 'Hendra Wijaya, S.Kom.');
  assert.equal(tu.signerTitle, 'Kepala Tata Usaha');
  assert.match(tu.verificationStatement, /atas nama Tata Usaha \(TU\)/i);

  const both = buildSignerSelectionInfo(customSchool, 'kepsek_dan_tu');
  assert.equal(both.signerRole, 'kepsek_dan_tu');
  assert.match(both.signerName, /Dian Nurhadian/);
  assert.match(both.signerName, /Hendra Wijaya/);
  assert.match(both.verificationStatement, /Kepala Sekolah.*Tata Usaha \(TU\)/i);

  // Caption QR di bawah barcode hanya "Disahkan secara elektronik" (tanpa duplikasi nama / a.n.), dan NIP kosong tampil "NIP. -"
  assert.equal(formatSignerNipLine('-'), 'NIP. -');
  assert.equal(formatSignerNipLine(''), 'NIP. -');
  assert.equal(formatSignerNipLine('198001012010011001'), 'NIP. 198001012010011001');

  const qrCapKepsek = buildQrCaptionLines({ signerRole: 'kepala_sekolah', school: customSchool });
  assert.equal(qrCapKepsek.line1, 'Disahkan secara elektronik');
  assert.equal(qrCapKepsek.line2, '');

  const qrCapTu = buildQrCaptionLines({ signerRole: 'tata_usaha', school: customSchool });
  assert.equal(qrCapTu.line1, 'Disahkan secara elektronik');
  assert.equal(qrCapTu.line2, '');

  const htmlKepsek = buildPrintQrBoxHtml({
    qrDataUrl: 'data:image/png;base64,AA==',
    signerRole: 'kepala_sekolah',
    school: customSchool
  });
  assert.ok(htmlKepsek.includes('Disahkan secara elektronik'));
  assert.ok(!htmlKepsek.includes('Dian Nurhadian'), 'Nama penanda tangan tidak boleh duplikat di bawah QR');
  assert.ok(!htmlKepsek.includes('a.n.'), 'Caption QR cetak tidak boleh lagi memakai teks a.n.');

  const htmlTu = buildPrintQrBoxHtml({
    qrDataUrl: 'data:image/png;base64,AA==',
    signerRole: 'tata_usaha',
    school: customSchool
  });
  assert.ok(htmlTu.includes('Disahkan secara elektronik'));
  assert.ok(!htmlTu.includes('a.n.'), 'Caption QR TU tidak boleh menampilkan a.n.');
  assert.ok(!htmlTu.includes('Hendra Wijaya') && !htmlTu.includes('Dian Nurhadian'), 'Caption QR TU tidak boleh menampilkan nama di bawah Disahkan secara elektronik');
});

test('Detil Verifikasi menyesuaikan jenis surat (KET, UND, KEP, ST)', () => {
  const ketDetails = buildTypeSpecificVerificationDetails('KET', {
    nomorSurat: '421.3/001/KET.SMKITA/XI/2026',
    title: 'SURAT KETERANGAN SISWA AKTIF',
    perihal: 'Keterangan Aktif Sekolah',
    recipientName: 'Ahmad Fauzi',
    tanggalSurat: '15 November 2026'
  }, DEFAULT_SCHOOL_PROFILE);
  assert.ok(ketDetails.some(d => d.label === 'Subjek Keterangan' && d.value === 'Ahmad Fauzi'));

  const stDetails = buildTypeSpecificVerificationDetails('ST', {
    nomorSurat: '421.3/002/ST.SMKITA/XI/2026',
    title: 'SURAT TUGAS',
    perihal: 'Pelatihan Kurikulum Merdeka',
    recipientName: 'Dewi Sartika, S.Pd.',
    tanggalSurat: '15 November 2026'
  }, DEFAULT_SCHOOL_PROFILE);
  assert.ok(stDetails.some(d => d.label === 'Pihak Ditugaskan / Tujuan' && d.value === 'Dewi Sartika, S.Pd.'));

  const kepDetails = buildTypeSpecificVerificationDetails('KEP', {
    nomorSurat: '421.3/003/KEP.SMKITA/XI/2026',
    title: 'SURAT KEPUTUSAN KEPALA SEKOLAH',
    perihal: 'Pembagian Tugas Mengajar'
  }, DEFAULT_SCHOOL_PROFILE);
  assert.ok(kepDetails.some(d => d.label === 'Status Ketetapan'));
});

test('Render .docx Mode QR menyematkan media/qr.png & rIdQr, sedangkan Mode Manual menjaga ruang TTD pulpen', async () => {
  const baseDoc = suratKeteranganTemplate.generateDocumentModel(
    {
      nomorSurat: '421.3/010/KET.SMKITA/XI/2026',
      tanggalSurat: '15 November 2026',
      namaSiswa: 'Siti Aminah',
      keperluan: 'Pendaftaran Beasiswa'
    },
    DEFAULT_SCHOOL_PROFILE,
    { paperSize: 'f4' }
  );

  const payload = buildVerificationPayload({
    entry: {
      sequenceNumber: 10,
      year: 2026,
      typeCode: 'KET',
      nomorSurat: '421.3/010/KET.SMKITA/XI/2026',
      title: 'SURAT KETERANGAN',
      recipientName: 'Siti Aminah'
    },
    school: DEFAULT_SCHOOL_PROFILE,
    signerRole: 'tata_usaha'
  });
  const qrDataUrl = generateQrPngDataUrl(payload.verificationUrl);

  // 1a. Uji Mode QR sebagai TU (tidak ada nama / a.n. di bawah Disahkan secara elektronik)
  const tuSignerInfo = buildSignerSelectionInfo(DEFAULT_SCHOOL_PROFILE, 'tata_usaha');
  const qrDocModel = applySignatureModeToDocModel(baseDoc, {
    mode: 'qr',
    qrDataUrl,
    verificationUrl: payload.verificationUrl,
    signerRole: 'tata_usaha',
    signerInfo: tuSignerInfo,
    school: DEFAULT_SCHOOL_PROFILE
  });

  // Model asli harus tetap manual (non-destruktif)
  const origSig = baseDoc.blocks.find(b => b.type === 'letterSignature');
  assert.notEqual(origSig.signatureMode, 'qr');

  const qrBytes = await renderDocx(qrDocModel, 'uint8array');
  const qrZip = await readZipPackage(qrBytes);
  assert.ok(qrZip.file('word/media/qr.png'), 'word/media/qr.png harus ada saat mode QR');

  const qrRelsXml = await qrZip.file('word/_rels/document.xml.rels').async('text');
  assert.ok(qrRelsXml.includes('Id="rIdQr"') && qrRelsXml.includes('media/qr.png'));

  const qrDocXml = await qrZip.file('word/document.xml').async('text');
  assert.ok(qrDocXml.includes('r:embed="rIdQr"'));
  assert.ok(qrDocXml.includes('cx="864000" cy="864000"'), 'Ukuran QR .docx harus minimal 2.4x2.4 cm (864000 EMU)');
  assert.ok(qrDocXml.includes('Disahkan secara elektronik'));
  assert.ok(!qrDocXml.includes('a.n.'), 'DOKUMEN .docx tidak boleh mencantumkan a.n.');
  assert.ok(qrDocXml.includes('NIP. -'), 'Jika belum memiliki NIP, baris di bawah nama harus menampilkan NIP. -');
  assert.ok(!qrDocXml.includes('Kepala SMKS IT Al-Hawari') && !qrDocXml.includes('Kepala SMK IT Al-Hawari'), 'Keterangan Kepala SMK IT Al-Hawari tidak boleh muncul di bawah nama TTD');
  assert.equal((qrDocXml.match(/166534/g) || []).length, 1, 'Caption QR hanya 1 baris hijau tanpa duplikasi nama');

  const parsedQrXml = new XmlDomParser().parseFromString(qrDocXml, 'text/xml');
  assert.equal(parsedQrXml.documentElement.localName, 'document');

  // 1b. Uji Mode QR sebagai Kepala Sekolah (tanpa duplikasi nama di caption QR & tetap menampilkan NIP. -)
  const kepsekSignerInfo = buildSignerSelectionInfo(DEFAULT_SCHOOL_PROFILE, 'kepala_sekolah');
  const qrKepsekDocModel = applySignatureModeToDocModel(baseDoc, {
    mode: 'qr',
    qrDataUrl,
    verificationUrl: payload.verificationUrl,
    signerRole: 'kepala_sekolah',
    signerInfo: kepsekSignerInfo,
    school: DEFAULT_SCHOOL_PROFILE
  });
  const qrKepsekBytes = await renderDocx(qrKepsekDocModel, 'uint8array');
  const qrKepsekZip = await readZipPackage(qrKepsekBytes);
  const qrKepsekXml = await qrKepsekZip.file('word/document.xml').async('text');
  assert.ok(qrKepsekXml.includes('Disahkan secara elektronik'));
  assert.ok(qrKepsekXml.includes('NIP. -'));
  assert.ok(!qrKepsekXml.includes('Kepala SMKS IT Al-Hawari') && !qrKepsekXml.includes('Kepala SMK IT Al-Hawari'));
  assert.equal((qrKepsekXml.match(/166534/g) || []).length, 1, 'Mode Kepala Sekolah cukup 1 baris hijau Disahkan secara elektronik agar tidak duplikat nama');
  assert.ok(!qrKepsekXml.includes('a.n.'));

  // 2. Uji Mode Manual Pulpen (kosongan)
  const manualDocModel = applySignatureModeToDocModel(qrDocModel, { mode: 'manual' });
  const manualBytes = await renderDocx(manualDocModel, 'uint8array');
  const manualZip = await readZipPackage(manualBytes);
  assert.equal(manualZip.file('word/media/qr.png'), null, 'word/media/qr.png tidak boleh ada saat mode manual pulpen');

  const manualRelsXml = await manualZip.file('word/_rels/document.xml.rels').async('text');
  assert.ok(!manualRelsXml.includes('rIdQr'));

  const manualDocXml = await manualZip.file('word/document.xml').async('text');
  assert.ok(!manualDocXml.includes('rIdQr'));
  assert.ok(manualDocXml.includes('w:before="720"'), 'Ruang kosong TTD manual pulpen harus dipertahankan');
});

test('Store & Netlify Function /api/verify: POST SAH -> GET -> PATCH revoke/sahkan ulang + Clone bersih', async () => {
  const mockStore = createMockBlobStore();
  const factory = () => mockStore;

  const manageToken = generateManageToken();
  const payload = buildVerificationPayload({
    entry: {
      sequenceNumber: 1,
      year: 2026,
      typeCode: 'UND',
      nomorSurat: '421.3/001/UND.SMKITA/XI/2026',
      title: 'UNDANGAN RAPAT WALI MURID',
      perihal: 'Rapat Evaluasi Semester Ganjil',
      recipientName: 'Orang Tua / Wali Siswa Kelas XII',
      tanggalSurat: '15 November 2026'
    },
    school: { ...DEFAULT_SCHOOL_PROFILE, tuName: 'Hendra Wijaya, S.Kom.' },
    signerRole: 'kepsek_dan_tu',
    manageToken
  });

  // 1. POST buat record SAH
  const postRes = await handleVerifyRequest(
    new Request('https://example.netlify.app/verify-letter', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(payload)
    }),
    {},
    factory
  );
  assert.equal(postRes.status, 201);
  const postJson = await postRes.json();
  assert.equal(postJson.ok, true);
  assert.equal(postJson.verification.status, 'sah');
  assert.equal(postJson.verification.manageHash, undefined, 'manageHash rahasia tidak boleh bocor ke response publik');

  // 2. GET publik ?v=...
  const getRes = await handleVerifyRequest(
    new Request(`https://example.netlify.app/verify-letter?v=${encodeURIComponent(payload.verificationId)}`, {
      method: 'GET'
    }),
    {},
    factory
  );
  assert.equal(getRes.status, 200);
  const getJson = await getRes.json();
  assert.equal(getJson.verification.status, 'sah');
  assert.equal(getJson.verification.signerRole, 'kepsek_dan_tu');
  assert.match(getJson.verification.verificationStatement, /Kepala Sekolah.*Tata Usaha/i);

  // 3. PATCH dengan token salah harus 403
  const badPatch = await handleVerifyRequest(
    new Request('https://example.netlify.app/verify-letter', {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ verificationId: payload.verificationId, manageToken: 'salah-token', status: 'revoked' })
    }),
    {},
    factory
  );
  assert.equal(badPatch.status, 403);

  // 4. PATCH cabut pengesahan dengan token valid -> 200 & status revoked
  const revokePatch = await handleVerifyRequest(
    new Request('https://example.netlify.app/verify-letter', {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        verificationId: payload.verificationId,
        manageToken,
        status: 'revoked',
        reason: 'Revisi jadwal rapat'
      })
    }),
    {},
    factory
  );
  assert.equal(revokePatch.status, 200);
  const revokedJson = await revokePatch.json();
  assert.equal(revokedJson.verification.status, 'revoked');
  assert.equal(revokedJson.verification.revokedReason, 'Revisi jadwal rapat');

  // 5. GET tidak ditemukan -> 404
  const notFoundRes = await handleVerifyRequest(
    new Request('https://example.netlify.app/verify-letter?v=TIDAK-ADA-999', { method: 'GET' }),
    {},
    factory
  );
  assert.equal(notFoundRes.status, 404);

  // 6. Store persistence & clone cleanup
  const docWithQr = applySignatureModeToDocModel(
    suratKeteranganTemplate.generateDocumentModel({}, DEFAULT_SCHOOL_PROFILE),
    { mode: 'qr', qrDataUrl: generateQrPngDataUrl(payload.verificationUrl) }
  );
  const saved = store.addOutgoingLetter({
    ...payload,
    isVerifiedSah: true,
    verificationStatus: 'sah',
    qrDataUrl: generateQrPngDataUrl(payload.verificationUrl),
    document: docWithQr,
    skipAutoAdvanceNumber: true
  });
  assert.equal(saved.isVerifiedSah, true);

  store.cloneOutgoingToNewDraft(saved.id);
  const clonedStateDoc = store.getState().document;
  assert.equal(clonedStateDoc.verification, undefined, 'Draf hasil salin tidak boleh membawa status SAH lama');
  const clonedSig = clonedStateDoc.blocks.find(b => b.type === 'letterSignature');
  assert.equal(clonedSig.signatureMode, undefined, 'Draf hasil salin tidak boleh membawa QR surat lama');
});

test('Pratinjau 1:1 Surat Keluar & Floating QR (Depan/Belakang Teks, Anti Halaman Kosong, Show/Hide Kanvas)', () => {
  const sppdDoc = buildSuratTugasSppdDocModel(
    {
      nomorSurat: '800/006/ST.SMKITA/XI/2026',
      tujuanLokasi: 'DRAGON MOTION PICTURE ASIA'
    },
    DEFAULT_SCHOOL_PROFILE,
    { paperSize: 'f4' }
  );

  // 1. Default placement Surat Tugas menempatkan QR pada halaman 0 (halaman Surat Tugas)
  const pref = findPreferredSignatureQrPlacement(sppdDoc, 3);
  assert.equal(pref.pageIndex, 0);

  // 2. Uji layer 'behind' (Di Belakang Teks) & koordinat kustom + hide di kanvas
  const customPlacement = normalizeQrPlacement({
    pageIndex: 0,
    xPct: 62.5,
    yPct: 71.2,
    sizePx: 96,
    layer: 'behind',
    visibleOnCanvas: false,
    showCaption: true,
    customPositioned: true
  }, 3);
  assert.equal(customPlacement.layer, 'behind');
  assert.equal(customPlacement.visibleOnCanvas, false);

  const behindHtml = buildFloatingQrElementHtml({
    qrDataUrl: 'data:image/png;base64,AA==',
    placement: customPlacement,
    interactive: true,
    pageCount: 3
  });
  assert.ok(behindHtml.includes('layer-behind'));
  assert.ok(behindHtml.includes('left: 62.5%; top: 71.2%; width: 96px;'));
  assert.ok(!behindHtml.includes('floating-qr-toolbar'), 'Kanvas barcode harus bersih tanpa toolbar menempel');

  const ctxHtml = buildFloatingQrContextMenuHtml({
    placement: customPlacement,
    pageCount: 3
  });
  assert.ok(ctxHtml.includes('Di Belakang Teks'));
  assert.ok(ctxHtml.includes('data-qr-action="hide-canvas"'));
  assert.ok(ctxHtml.includes('data-qr-action="move-page"'));
  assert.ok(ctxHtml.includes('data-qr-action="regenerate-qr"'));
  assert.ok(ctxHtml.includes('data-qr-action="remove-qr"'));

  // 3. Printable dimensions mencegah halaman ekstra kosong akibat overlay
  const f4Dims = computePrintableDimsMm({
    paperSize: 'f4',
    orientation: 'portrait',
    margins: { top: 2, bottom: 2, left: 2.5, right: 2 }
  });
  assert.equal(f4Dims.sheetHeightMm, 330);
  assert.equal(f4Dims.printableHeightMm, 288);

  // 4. Pratinjau Surat Keluar wajib mempertahankan ke-3 halaman, tabel SPPD, & floating QR meski visibleOnCanvas === false
  sppdDoc.qrPlacement = customPlacement;
  const savedOut = store.addOutgoingLetter({
    sequenceNumber: 6,
    year: 2026,
    typeCode: 'ST',
    nomorSurat: '800/006/ST.SMKITA/XI/2026',
    title: 'SURAT TUGAS',
    recipientName: 'Guru PKL',
    isVerifiedSah: true,
    verificationStatus: 'sah',
    qrDataUrl: 'data:image/png;base64,AA==',
    document: sppdDoc,
    skipAutoAdvanceNumber: true
  });

  const previewHtml = renderReadOnlyDocumentHtml(savedOut, { signatureMode: 'auto', isForPrint: false });
  assert.equal((previewHtml.match(/class="smart-paper-sheet /g) || []).length, 3, 'Pratinjau Surat Keluar wajib menampilkan tepat 3 halaman kertas 1:1');
  assert.ok(previewHtml.includes('smart-word-table'), 'Tabel pegawai dan keterangan wajib tampil di pratinjau Surat Keluar');
  assert.ok(previewHtml.includes('smart-table-sppd'), 'Tabel SPPD wajib tampil utuh di pratinjau Surat Keluar');
  assert.ok(previewHtml.includes('data-floating-qr="true"'), 'Barcode QR wajib tetap muncul di Surat Keluar walau disembunyikan di kanvas');
  assert.ok(previewHtml.includes('layer-behind'), 'Posisi lapisan Belakang Teks terbawa ke Surat Keluar');

  const printManualHtml = renderReadOnlyDocumentHtml(savedOut, { signatureMode: 'manual', isForPrint: true });
  assert.ok(!printManualHtml.includes('data-floating-qr="true"'), 'Mode cetak TTD manual tidak boleh merender Barcode QR');

  // Persistensi setActiveQrPlacement sinkron ke arsip outgoing terkait
  store.setState({ smartDocument: { pages: [{ id: 'p1', html: '<p>tes</p>' }], verification: { outgoingId: savedOut.id } } }, false);
  store.setActiveQrPlacement({ ...customPlacement, layer: 'front', xPct: 70 }, 'smart');
  const updatedOut = store.getOutgoingLetters().find(x => x.id === savedOut.id);
  assert.equal(updatedOut.qrPlacement.layer, 'front');
  assert.equal(updatedOut.qrPlacement.xPct, 70);

  store.removeOutgoingLetter(savedOut.id);
});

function createMiniDomEnv() {
  const createEvent = (type, props = {}) => {
    const ev = {
      type,
      bubbles: props.bubbles !== false,
      cancelable: props.cancelable !== false,
      defaultPrevented: false,
      cancelBubble: false,
      target: null,
      currentTarget: null,
      button: props.button ?? 0,
      buttons: props.buttons ?? 1,
      clientX: props.clientX ?? 0,
      clientY: props.clientY ?? 0,
      key: props.key ?? '',
      preventDefault() { ev.defaultPrevented = true; },
      stopPropagation() { ev.cancelBubble = true; },
      stopImmediatePropagation() { ev.cancelBubble = true; }
    };
    return ev;
  };

  class MiniElement {
    constructor(tagName = 'div') {
      this.tagName = tagName.toUpperCase();
      this.parentNode = null;
      this.children = [];
      this.attributes = {};
      this.dataset = {};
      this.style = {};
      this._listeners = {};
      this._rect = { left: 0, top: 0, right: 600, bottom: 900, width: 600, height: 900 };
      this.offsetWidth = 600;
      const self = this;
      this.classList = {
        _set: new Set(),
        add(...cls) { cls.forEach(c => c && this._set.add(c)); self._syncClassAttr(); },
        remove(...cls) { cls.forEach(c => this._set.delete(c)); self._syncClassAttr(); },
        contains(c) { return this._set.has(c); },
        toggle(c, force) {
          if (force === true) { this._set.add(c); }
          else if (force === false) { this._set.delete(c); }
          else if (this._set.has(c)) { this._set.delete(c); }
          else { this._set.add(c); }
          self._syncClassAttr();
        }
      };
    }
    _syncClassAttr() {
      this.attributes.class = [...this.classList._set].join(' ');
    }
    set className(val) {
      this.classList._set = new Set(String(val || '').split(/\s+/).filter(Boolean));
      this._syncClassAttr();
    }
    get className() {
      return [...this.classList._set].join(' ');
    }
    setAttribute(k, v) {
      const val = String(v ?? '');
      this.attributes[k] = val;
      if (k === 'class') this.className = val;
      if (k.startsWith('data-')) {
        const camel = k.slice(5).replace(/-([a-z])/g, (_, ch) => ch.toUpperCase());
        this.dataset[camel] = val;
      }
    }
    getAttribute(k) {
      if (k === 'class') return this.className;
      return this.attributes[k] ?? null;
    }
    appendChild(child) {
      if (child.parentNode) {
        const idx = child.parentNode.children.indexOf(child);
        if (idx >= 0) child.parentNode.children.splice(idx, 1);
      }
      child.parentNode = this;
      this.children.push(child);
      return child;
    }
    remove() {
      if (this.parentNode) {
        const idx = this.parentNode.children.indexOf(this);
        if (idx >= 0) this.parentNode.children.splice(idx, 1);
        this.parentNode = null;
      }
    }
    set innerHTML(htmlStr) {
      this.children = [];
      const root = parseMiniHtml(String(htmlStr || ''));
      [...root.children].forEach(c => this.appendChild(c));
    }
    get innerHTML() {
      return this.children.map(c => c.outerHTML || '').join('');
    }
    matchesSelectorPart(part) {
      const s = part.trim();
      if (!s) return false;
      const tagMatch = s.match(/^[a-zA-Z0-9_-]+/);
      let rest = s;
      if (tagMatch) {
        if (this.tagName !== tagMatch[0].toUpperCase()) return false;
        rest = rest.slice(tagMatch[0].length);
      }
      while (rest.length > 0) {
        if (rest.startsWith('.')) {
          const m = rest.match(/^\.([a-zA-Z0-9_-]+)/);
          if (!m || !this.classList.contains(m[1])) return false;
          rest = rest.slice(m[0].length);
        } else if (rest.startsWith('[')) {
          const m = rest.match(/^\[([a-zA-Z0-9_-]+)(?:="([^"]*)")?\]/);
          if (!m) return false;
          const attrVal = this.getAttribute(m[1]);
          if (attrVal === null) return false;
          if (m[2] !== undefined && attrVal !== m[2]) return false;
          rest = rest.slice(m[0].length);
        } else {
          return false;
        }
      }
      return true;
    }
    matches(selector) {
      return String(selector || '').split(',').some((commaSel) => {
        const parts = commaSel.trim().split(/\s+/).filter(Boolean);
        if (parts.length === 0) return false;
        if (!this.matchesSelectorPart(parts[parts.length - 1])) return false;
        let cur = this.parentNode;
        for (let i = parts.length - 2; i >= 0; i--) {
          while (cur && !cur.matchesSelectorPart(parts[i])) cur = cur.parentNode;
          if (!cur) return false;
          cur = cur.parentNode;
        }
        return true;
      });
    }
    closest(selector) {
      let cur = this;
      while (cur) {
        if (cur.matches && cur.matches(selector)) return cur;
        cur = cur.parentNode;
      }
      return null;
    }
    contains(other) {
      let cur = other;
      while (cur) {
        if (cur === this) return true;
        cur = cur.parentNode;
      }
      return false;
    }
    querySelectorAll(selector) {
      const out = [];
      const walk = (node) => {
        for (const ch of node.children) {
          if (ch.matches(selector)) out.push(ch);
          walk(ch);
        }
      };
      walk(this);
      return out;
    }
    querySelector(selector) {
      return this.querySelectorAll(selector)[0] || null;
    }
    addEventListener(type, fn, opts = false) {
      const capture = typeof opts === 'boolean' ? opts : Boolean(opts?.capture);
      if (!this._listeners[type]) this._listeners[type] = [];
      this._listeners[type].push({ fn, capture });
    }
    removeEventListener(type, fn, opts = false) {
      const capture = typeof opts === 'boolean' ? opts : Boolean(opts?.capture);
      if (!this._listeners[type]) return;
      this._listeners[type] = this._listeners[type].filter(l => l.fn !== fn || l.capture !== capture);
    }
    dispatchEvent(ev) {
      if (!ev.target) ev.target = this;
      const chain = [];
      let cur = this;
      while (cur) { chain.push(cur); cur = cur.parentNode; }
      const fullPath = [win, ...chain.reverse()];
      for (const node of fullPath) {
        if (ev.cancelBubble) break;
        const list = (node._listeners[ev.type] || []).filter(l => l.capture);
        for (const l of list) {
          ev.currentTarget = node;
          l.fn.call(node, ev);
          if (ev.cancelBubble) break;
        }
      }
      if (!ev.cancelBubble && ev.bubbles) {
        for (let i = fullPath.length - 1; i >= 0; i--) {
          if (ev.cancelBubble) break;
          const node = fullPath[i];
          const list = (node._listeners[ev.type] || []).filter(l => !l.capture);
          for (const l of list) {
            ev.currentTarget = node;
            l.fn.call(node, ev);
            if (ev.cancelBubble) break;
          }
        }
      }
      return !ev.defaultPrevented;
    }
    getBoundingClientRect() {
      return { ...this._rect };
    }
  }

  function parseMiniHtml(html) {
    const root = new MiniElement('div');
    const stack = [root];
    const tokenRe = /<\/([a-zA-Z0-9]+)\s*>|<([a-zA-Z0-9]+)([^>]*?)(\/?)>/g;
    let m;
    while ((m = tokenRe.exec(html))) {
      if (m[1]) {
        if (stack.length > 1) stack.pop();
      } else {
        const tag = m[2].toLowerCase();
        const attrsStr = m[3] || '';
        const selfClose = Boolean(m[4]) || tag === 'img';
        const el = new MiniElement(tag);
        const attrRe = /([a-zA-Z0-9_-]+)="([^"]*)"/g;
        let am;
        while ((am = attrRe.exec(attrsStr))) {
          el.setAttribute(am[1], am[2]);
        }
        stack[stack.length - 1].appendChild(el);
        if (!selfClose) stack.push(el);
      }
    }
    return root;
  }

  const docBody = new MiniElement('body');
  const docEl = new MiniElement('document');
  docEl.body = docBody;
  docEl.createElement = (tag) => new MiniElement(tag);
  docEl.createRange = () => ({ selectNodeContents() {} });

  const win = new MiniElement('window');
  win.appendChild(docEl);
  docEl.appendChild(docBody);
  win.getSelection = () => ({ removeAllRanges() {}, addRange() {} });

  return { win, docEl, docBody, MiniElement, createEvent };
}

test('Interaksi Floating QR (Drag Bersih, Resize, Menu Klik Kanan MS Word, Lintas Halaman, Sembunyi) & Isolasi Border Tabel', () => {
  const prevWin = globalThis.window;
  const prevDoc = globalThis.document;
  const prevGCS = globalThis.getComputedStyle;
  const env = createMiniDomEnv();
  globalThis.window = env.win;
  globalThis.document = env.docEl;
  globalThis.getComputedStyle = () => ({ position: 'relative' });

  try {
    // 1. Pastikan CSS bersih tanpa toolbar menempel permanen & tidak memerangkap visual layer
    const cssText = fs.readFileSync(path.resolve('css/app.css'), 'utf8');
    const boxBehindRule = cssText.match(/\.floating-qr-box\.layer-behind\s*\{([^}]*)\}/)?.[1] || '';
    assert.ok(!/z-index\s*:/.test(boxBehindRule), '.floating-qr-box.layer-behind tidak boleh memiliki z-index agar layer tetap rapi');
    assert.match(cssText, /\.floating-qr-box\.layer-behind\s+\.floating-qr-visual\s*\{[^}]*z-index:\s*2;/);
    assert.match(cssText, /\.floating-qr-box\.layer-front\s+\.floating-qr-visual\s*\{[^}]*z-index:\s*70;/);
    assert.match(cssText, /\.fqr-context-menu\s*\{[^}]*position:\s*fixed;[^}]*z-index:\s*99999;/);
    assert.match(cssText, /\.floating-qr-resize\s*\{[^}]*z-index:\s*90;/);

    // 2. Bangun kanvas desk dengan tabel SPPD di bawah overlay QR
    const desk = new env.MiniElement('div');
    env.docBody.appendChild(desk);
    const page1 = new env.MiniElement('div');
    page1.className = 'smart-paper-sheet';
    const page2 = new env.MiniElement('div');
    page2.className = 'smart-paper-sheet';
    const tbl = new env.MiniElement('table');
    tbl._rect = { left: 40, top: 80, right: 560, bottom: 520, width: 520, height: 440 };
    const tr1 = new env.MiniElement('tr');
    const tr2 = new env.MiniElement('tr');
    const td1 = new env.MiniElement('td');
    td1._rect = { left: 40, top: 80, right: 300, bottom: 200, width: 260, height: 120 };
    const td2 = new env.MiniElement('td');
    td2._rect = { left: 300, top: 80, right: 560, bottom: 200, width: 260, height: 120 };
    const td3 = new env.MiniElement('td');
    td3.setAttribute('colspan', '2');
    td3._rect = { left: 40, top: 200, right: 560, bottom: 520, width: 520, height: 320 };
    tr1.appendChild(td1);
    tr1.appendChild(td2);
    tr2.appendChild(td3);
    tbl.appendChild(tr1);
    tbl.appendChild(tr2);
    page1.appendChild(tbl);

    const stage1 = new env.MiniElement('div');
    stage1.className = 'floating-qr-stage';
    stage1._rect = { left: 50, top: 40, right: 550, bottom: 740, width: 500, height: 700 };
    stage1.offsetWidth = 625; // Simulasi zoom 80% (500 / 625 = 0.8)
    page1.appendChild(stage1);

    const stage2 = new env.MiniElement('div');
    stage2.className = 'floating-qr-stage';
    stage2._rect = { left: 50, top: 800, right: 550, bottom: 1500, width: 500, height: 700 };
    stage2.offsetWidth = 625;
    page2.appendChild(stage2);

    desk.appendChild(page1);
    desk.appendChild(page2);

    const tableCtrl = attachInteractiveTables({
      deskEl: desk,
      tableSelector: 'table',
      onMutate: () => { throw new Error('Tabel tidak boleh ikut terseret saat klik/drag QR'); }
    });

    let latestPlacement = null;
    mountInteractiveFloatingQr({
      stages: [stage1, stage2],
      verification: { isVerifiedSah: true, qrDataUrl: 'data:image/png;base64,AA==' },
      rawPlacement: { pageIndex: 0, xPct: 50, yPct: 30, sizePx: 86, layer: 'front', visibleOnCanvas: true, showCaption: true, customPositioned: true },
      onPlacementChange: (p) => { latestPlacement = p; }
    });

    const getBox = (st) => st.querySelector('[data-floating-qr="true"]');
    const getCtxMenu = () => env.docBody.querySelector('.fqr-context-menu');

    let box = getBox(stage1);
    assert.ok(box, 'Floating QR harus terpasang pada stage halaman 1');
    assert.equal(box.querySelector('.floating-qr-toolbar'), null, 'Tidak boleh ada bar tombol muncul permanen bersama barcode');
    box._rect = { left: 300, top: 200, right: 386, bottom: 300, width: 86, height: 100 };

    // A. Hover dulu ke batas baris tabel (x = 350, y = 200 -> armedHit aktif), lalu pindah ke QR di titik x = 350, y = 200:
    //    tableInteraction wajib melepas armedHit, membersihkan cursor resize, dan tidak membajak drag QR!
    const visualEl = box.querySelector('.floating-qr-visual');
    tbl.dispatchEvent(env.createEvent('mousemove', { clientX: 350, clientY: 200 }));
    assert.equal(env.docBody.classList.contains('cursor-row-resize'), true, 'Pra-syarat: batas tabel asli memicu cursor-row-resize');

    visualEl.dispatchEvent(env.createEvent('mousemove', { clientX: 350, clientY: 200 }));
    assert.equal(env.docBody.classList.contains('cursor-row-resize'), false, 'Hover QR di atas garis tabel wajib membersihkan row-resize');
    assert.equal(env.docBody.classList.contains('cursor-col-resize'), false, 'Hover QR di atas garis kolom tabel wajib membersihkan col-resize');

    const mdVisualEv = env.createEvent('mousedown', { clientX: 350, clientY: 200 });
    visualEl.dispatchEvent(mdVisualEv);
    assert.equal(env.docBody.classList.contains('word-table-dragging'), false, 'Klik QR di atas garis tabel tidak boleh membajak drag tabel');
    env.win.dispatchEvent(env.createEvent('mouseup', { clientX: 350, clientY: 200 }));

    // B. Klik kanan (contextmenu) pada QR membuka menu konteks profesional di document.body
    assert.equal(getCtxMenu(), null, 'Menu konteks belum boleh muncul sebelum klik kanan');
    box.dispatchEvent(env.createEvent('contextmenu', { clientX: 340, clientY: 240 }));
    let ctxMenu = getCtxMenu();
    assert.ok(ctxMenu, 'Klik kanan pada barcode QR wajib membuka menu konteks .fqr-context-menu');

    // Switch ke Belakang Teks lewat menu konteks
    ctxMenu.querySelector('[data-qr-action="set-layer"][data-layer="behind"]').dispatchEvent(env.createEvent('click'));
    assert.equal(latestPlacement.layer, 'behind');
    assert.equal(getCtxMenu(), null, 'Menu konteks otomatis menutup setelah memilih aksi');

    // C. Saat mode Belakang Teks (pointer-events: none), klik kanan di koordinat di atas QR (di sel td3 di balik QR) tetap membuka menu QR!
    box = getBox(stage1);
    box._rect = { left: 300, top: 200, right: 386, bottom: 300, width: 86, height: 100 };
    td3.dispatchEvent(env.createEvent('contextmenu', { clientX: 340, clientY: 240 }));
    ctxMenu = getCtxMenu();
    assert.ok(ctxMenu, 'Klik kanan di area barcode meski dalam mode Belakang Teks wajib tetap membuka menu konteks');

    // Ubah ke mode Depan Teks lagi
    ctxMenu.querySelector('[data-qr-action="set-layer"][data-layer="front"]').dispatchEvent(env.createEvent('click'));
    assert.equal(latestPlacement.layer, 'front');

    // D. Klik kanan -> Toggle Caption, Pindah ke H2, & Ubah Ukuran Preset Besar (114px)
    box = getBox(stage1);
    box.dispatchEvent(env.createEvent('contextmenu', { clientX: 340, clientY: 240 }));
    ctxMenu = getCtxMenu();
    ctxMenu.querySelector('[data-qr-action="set-size"][data-size="114"]').dispatchEvent(env.createEvent('click'));
    assert.equal(latestPlacement.sizePx, 114);

    ctxMenu.querySelector('[data-qr-action="toggle-caption"]').dispatchEvent(env.createEvent('click'));
    assert.equal(latestPlacement.showCaption, false);

    box = getBox(stage1);
    box.dispatchEvent(env.createEvent('contextmenu', { clientX: 340, clientY: 240 }));
    ctxMenu = getCtxMenu();
    ctxMenu.querySelector('[data-qr-action="move-page"][data-page="1"]').dispatchEvent(env.createEvent('click'));
    assert.equal(latestPlacement.pageIndex, 1);
    assert.ok(getBox(stage2), 'QR harus berpindah ke stage halaman 2 setelah memilih H2');
    assert.equal(getBox(stage1), null);

    // E. Drag langsung pada visual barcode QR (pointerdown -> pointermove -> pointerup) antar halaman
    box = getBox(stage2);
    box._rect = { left: 200, top: 900, right: 312, bottom: 1012, width: 112, height: 112 };
    const qrDragZone = box.querySelector('[data-qr-drag="true"]');
    qrDragZone.dispatchEvent(env.createEvent('pointerdown', { clientX: 240, clientY: 940 }));
    env.win.dispatchEvent(env.createEvent('pointermove', { clientX: 160, clientY: 120 }));
    env.win.dispatchEvent(env.createEvent('pointerup', { clientX: 160, clientY: 120 }));
    assert.equal(latestPlacement.pageIndex, 0, 'Drag ke area atas harus memindahkan QR kembali ke halaman 1');
    assert.ok(latestPlacement.yPct < 20, 'Koordinat Y hasil drag harus diperbarui');

    // F. Resize sudut memperhitungkan zoom dinamis (0.8 => dx 40px layar = +50px ukuran QR: 114 + 50 = 164px)
    box = getBox(stage1);
    const resizeBtn = box.querySelector('[data-qr-resize="true"]');
    resizeBtn.dispatchEvent(env.createEvent('mousedown', { clientX: 300, clientY: 300 }));
    env.win.dispatchEvent(env.createEvent('mousemove', { clientX: 340, clientY: 340 }));
    env.win.dispatchEvent(env.createEvent('mouseup', { clientX: 340, clientY: 340 }));
    assert.equal(latestPlacement.sizePx, 164, 'Resize pada skala zoom 80% harus akurat diskalakan');

    // G. Klik kanan -> Sembunyikan di Kanvas
    box = getBox(stage1);
    box.dispatchEvent(env.createEvent('contextmenu', { clientX: 200, clientY: 150 }));
    ctxMenu = getCtxMenu();
    ctxMenu.querySelector('[data-qr-action="hide-canvas"]').dispatchEvent(env.createEvent('click'));
    assert.equal(latestPlacement.visibleOnCanvas, false);
    assert.equal(getBox(stage1), null);

    tableCtrl.destroy();
  } finally {
    globalThis.window = prevWin;
    globalThis.document = prevDoc;
    globalThis.getComputedStyle = prevGCS;
  }
});

test('Pratinjau Surat Keluar fallback otomatis saat smartPagesSnapshot kosong/rusak dan mendukung fallback uploadedDocx', () => {
  const sppdDoc = buildSuratTugasSppdDocModel(
    {
      nomorSurat: '800/014/ST.SMKITA/XI/2026',
      tujuanLokasi: 'Golden Tulip Essential Tangerang'
    },
    DEFAULT_SCHOOL_PROFILE,
    { paperSize: 'f4' }
  );

  // 1. Jika smartPagesSnapshot punya halaman kosong namun documentSnapshot valid -> wajib fallback ke documentSnapshot
  const emptySnapItem = {
    id: 'out-empty-snap-reg',
    sequenceNumber: 14,
    typeCode: 'ST',
    nomorSurat: '800/014/ST.SMKITA/XI/2026',
    title: 'SURAT TUGAS',
    recipientName: 'Umum',
    tanggalSurat: '23 November 2026',
    isVerifiedSah: true,
    verificationStatus: 'sah',
    qrDataUrl: 'data:image/png;base64,AA==',
    documentSnapshot: sppdDoc,
    smartPagesSnapshot: {
      pages: [{ id: 'p1', html: '' }, { id: 'p2', html: '<p><br></p>' }],
      letterOptions: { paperSize: 'f4', orientation: 'portrait', showKop: true }
    }
  };
  const recoveredHtml = renderReadOnlyDocumentHtml(emptySnapItem, { signatureMode: 'auto', isForPrint: false });
  assert.ok(recoveredHtml.includes('SURAT TUGAS'), 'Pratinjau tidak boleh putih kosong ketika smartPagesSnapshot kosong');
  assert.ok(recoveredHtml.includes('Golden Tulip Essential Tangerang'), 'Isi documentSnapshot harus dirender saat snapshot halaman kosong');

  // 2. Jika hanya ada uploadedDocx.paragraphs (tanpa smartPagesSnapshot & tanpa blocks) -> tetap tampil teks surat
  const docxOnlyItem = {
    id: 'out-docx-only-reg',
    sequenceNumber: 15,
    typeCode: 'KET',
    nomorSurat: '421.3/015/KET.SMPITA/XI/2026',
    title: 'SURAT KETERANGAN',
    recipientName: 'Siswa SMP',
    tanggalSurat: '23 November 2026',
    uploadedDocx: {
      paragraphs: [
        { text: 'SURAT KETERANGAN AKTIF' },
        { text: 'Nomor: 421.3/015/KET.SMPITA/XI/2026' },
        { text: 'Kepala SMP IT Al-Hawari menerangkan bahwa siswa terkait aktif.' }
      ]
    }
  };
  const docxFallbackHtml = renderReadOnlyDocumentHtml(docxOnlyItem, { signatureMode: 'manual', isForPrint: false });
  assert.ok(docxFallbackHtml.includes('SURAT KETERANGAN AKTIF'));
  assert.ok(docxFallbackHtml.includes('Kepala SMP IT Al-Hawari menerangkan'));
});

test('Deteksi Otomatis Area Tanda Tangan QR menolak tabel Kendaraan/SPPD Hal 3 & tabel Identitas, namun menghormati customPositioned', () => {
  // 1. Model bebas 3 halaman: Hal 0 tabel identitas (Nama: Yangyang Budiman / Jabatan: Kepala Sekolah),
  //    Hal 1 blok TTD bebas Kepala Sekolah + Yangyang Budiman, Hal 2 tabel Keterangan I/II (Mobil / Umum)
  const customThreePageDoc = {
    blocks: [
      {
        type: 'paragraph',
        runs: [{ text: 'Yang bertanda tangan di bawah ini, Kepala SMP IT Al-Hawari menerangkan bahwa:' }]
      },
      {
        type: 'table',
        rows: [
          [{ text: 'Nama' }, { text: ': Yangyang Budiman, S.Pd.' }],
          [{ text: 'Jabatan' }, { text: ': Kepala Sekolah' }]
        ]
      },
      { type: 'pageBreak' },
      { type: 'paragraph', text: 'Demikian surat tugas ini dibuat untuk dilaksanakan.' },
      { type: 'paragraph', text: 'Kepala SMP IT Al-Hawari', alignment: 'right' },
      { type: 'paragraph', text: 'Yangyang Budiman, S.Pd.', alignment: 'right' },
      { type: 'pageBreak' },
      {
        type: 'table',
        rows: [
          [{ text: 'Tempat kedudukan pegawai' }, { text: 'Dengan Kendaraan' }, { text: 'Tanda Tangan' }],
          [{ text: 'SMKS IT Al-Hawari' }, { text: 'Mobil / Umum' }, { text: '' }]
        ]
      }
    ]
  };

  const modelPlacement = findPreferredSignatureQrPlacement(
    customThreePageDoc,
    3,
    { principalName: 'Yangyang Budiman, S.Pd.' }
  );
  assert.equal(
    modelPlacement.pageIndex,
    1,
    'Deteksi otomatis wajib memilih Halaman 2 (indeks 1) tempat TTD Kepala Sekolah, bukan Hal 1 identitas atau Hal 3 Mobil/Umum'
  );

  // 2. Uji DOM calibratePlacementFromDom ketika rawPlacement awal salah di halaman 3 (index 2, Mobil / Umum) dengan customPositioned: false
  const env = createMiniDomEnv();
  const makeMiniStage = (pageIdx, htmlStr) => {
    const sheet = new env.MiniElement('div');
    sheet.className = 'smart-paper-sheet';
    const page = new env.MiniElement('div');
    page.className = 'smart-editable-page';
    page.innerHTML = htmlStr;
    sheet.appendChild(page);

    const stage = new env.MiniElement('div');
    stage.className = 'floating-qr-stage';
    stage.dataset.qrPage = String(pageIdx);
    stage._rect = { left: 40, top: 40 + pageIdx * 900, right: 640, bottom: 840 + pageIdx * 900, width: 600, height: 800 };
    stage.offsetWidth = 600;
    sheet.appendChild(stage);
    env.docBody.appendChild(sheet);
    return stage;
  };

  const st0 = makeMiniStage(0, `
    <p></p>
    <table><tbody><tr><td></td><td></td></tr></tbody></table>
    <table><tbody><tr><td></td><td></td></tr></tbody></table>
  `);
  const p0Tables = st0.parentNode.querySelectorAll('table');
  const idTable = p0Tables[0];
  const idTds = idTable.querySelectorAll('td');
  idTds[0].textContent = 'Nama';
  idTds[1].textContent = ': Dian Nurhamdani, S.Pd.';
  idTds.forEach((td) => { td._rect = { left: 80, top: 200, right: 300, bottom: 230, width: 220, height: 30 }; td.parentElement = td.parentNode; });
  idTable.textContent = 'Nama : Dian Nurhamdani, S.Pd.';

  const sigTable = p0Tables[1];
  const p0Tds = sigTable.querySelectorAll('td');
  p0Tds[0].textContent = '';
  p0Tds[0]._rect = { left: 60, top: 440, right: 350, bottom: 560, width: 290, height: 120 };
  p0Tds[0].parentElement = p0Tds[0].parentNode;
  const sigTd = p0Tds[1];
  sigTd.textContent = 'Garut, 23 November 2026 Kepala SMKS IT Al-Hawari Dian Nurhamdani, S.Pd.';
  sigTd.childNodes = [
    { nodeType: 3, nodeValue: 'Garut, 23 November 2026', parentElement: { tagName: 'TD', getBoundingClientRect: () => ({ left: 380, top: 445, right: 590, bottom: 463, width: 210, height: 18 }) } },
    { nodeType: 3, nodeValue: 'Kepala SMKS IT Al-Hawari', parentElement: { tagName: 'TD', getBoundingClientRect: () => ({ left: 380, top: 465, right: 590, bottom: 483, width: 210, height: 18 }) } },
    { nodeType: 3, nodeValue: 'Dian Nurhamdani, S.Pd.', parentElement: { tagName: 'STRONG', getBoundingClientRect: () => ({ left: 380, top: 535, right: 590, bottom: 553, width: 210, height: 18 }) } }
  ];
  sigTd._rect = { left: 360, top: 440, right: 610, bottom: 560, width: 250, height: 120 };
  sigTd.parentElement = sigTd.parentNode;
  sigTable.textContent = sigTd.textContent;

  const st1 = makeMiniStage(1, '<p></p>');
  const st2 = makeMiniStage(2, '<table><tbody><tr><td></td><td></td><td></td></tr></tbody></table>');
  const p2Table = st2.parentNode.querySelector('table');
  const p2Tds = st2.parentNode.querySelectorAll('td');
  ['Dengan Kendaraan', 'Mobil / Umum', 'Tanda Tangan'].forEach((label, i) => {
    p2Tds[i].textContent = label;
    p2Tds[i].parentElement = p2Tds[i].parentNode;
    p2Tds[i]._rect = { left: 60 + i * 160, top: 2100, right: 200 + i * 160, bottom: 2300, width: 140, height: 200 };
  });
  p2Table.textContent = 'Dengan Kendaraan Mobil / Umum Tanda Tangan';

  const recalibrated = calibratePlacementFromDom(
    [st0, st1, st2],
    { pageIndex: 2, xPct: 68, yPct: 64, sizePx: 86, customPositioned: false },
    86,
    { school: { principalName: 'Dian Nurhamdani, S.Pd.' } }
  );
  assert.equal(recalibrated.pageIndex, 0, 'Kalibrasi otomatis wajib menarik QR dari halaman 3 (Mobil/Umum) ke sel TTD halaman 1');

  // Jika user sudah menggeser manual (customPositioned: true), posisi manual TIDAK boleh ditimpa
  const manualPinned = calibratePlacementFromDom(
    [st0, st1, st2],
    { pageIndex: 2, xPct: 55, yPct: 45, sizePx: 86, customPositioned: true },
    86,
    { school: { principalName: 'Dian Nurhamdani, S.Pd.' } }
  );
  assert.equal(manualPinned.pageIndex, 2);
  assert.equal(manualPinned.xPct, 55);
});

test('Regresi Pratinjau Surat Keluar SPPD dari Halaman Kerja: margin twips dikonversi ke cm & tidak blank putih', () => {
  const sppdModel = buildSuratTugasSppdDocModel({
    schoolProfile: DEFAULT_SCHOOL_PROFILE,
    nomorSurat: '421.3/001/ST.SMKITA/XI/2026',
    customMargins: { top: 1134, bottom: 1134, left: 1418, right: 1134 },
    pageSize: 'F4'
  });

  const html = renderReadOnlyDocumentHtml({
    id: 'out-sppd-twips-repro',
    title: 'Surat Tugas — Test SPPD',
    nomorSurat: '421.3/001/ST.SMKITA/XI/2026',
    sourceMode: 'canvas',
    targetUnitId: 'smk',
    signatureMode: 'digital_qr',
    signerName: DEFAULT_SCHOOL_PROFILE.principalName,
    signerTitle: 'Kepala Sekolah',
    documentSnapshot: sppdModel
  }, { isForPrint: false });

  assert.ok(!/--margin-top:\s*(?:1134|1418)cm/i.test(html), 'Margin twips tidak boleh dicetak mentah sebagai ratusan sentimeter');
  assert.match(html, /--margin-top:\s*2cm/i);
  assert.match(html, /--margin-left:\s*2\.5cm/i);
  assert.ok(html.includes('paper-f4'), 'Ukuran kertas F4 harus dipertahankan di pratinjau Surat Keluar');
  assert.ok(html.includes('SURAT TUGAS'));
  assert.ok(html.includes('Surat Perintah Perjalanan Dinas'));
  assert.ok(html.includes('DARI PEJABAT PEMBERI PERINTAH JALAN'));
});

test('Tanda Tangan Digital Kepala Sekolah: pembersihan latar putih, persistensi profil tanpa bloat dokumen, & portal QR (?v=)', async () => {
  // 1. Pembersihan latar putih menjadi PNG transparan & tight bounding-box trim
  // Grid 4x4: pojok/luar putih (255,255,255,255), piksel tengah (1,1) dan (2,2) tinta hitam (10,15,20,255)
  const rgba = new Uint8ClampedArray(4 * 4 * 4);
  for (let i = 0; i < 16; i += 1) {
    rgba[i * 4] = 255;
    rgba[i * 4 + 1] = 255;
    rgba[i * 4 + 2] = 255;
    rgba[i * 4 + 3] = 255;
  }
  for (const idx of [1 * 4 + 1, 2 * 4 + 2]) {
    rgba[idx * 4] = 12;
    rgba[idx * 4 + 1] = 18;
    rgba[idx * 4 + 2] = 28;
    rgba[idx * 4 + 3] = 255;
  }
  const trimmed = stripWhiteBackgroundAndTrimImageData(rgba, 4, 4, { removeWhiteBg: true, padPx: 0 });
  assert.equal(trimmed.hasContent, true);
  assert.equal(trimmed.rgba[0 + 3], 0, 'Latar putih harus berubah transparan (alpha=0)');
  assert.equal(trimmed.rgba[(1 * 4 + 1) * 4 + 3], 255, 'Goresan tinta gelap harus tetap solid (alpha=255)');
  assert.equal(trimmed.x, 1);
  assert.equal(trimmed.y, 1);
  assert.equal(trimmed.cropWidth, 2);
  assert.equal(trimmed.cropHeight, 2);

  // Validasi Data URL
  const sampleSig = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
  assert.equal(sanitizeSignatureDataUrl(sampleSig), sampleSig);
  assert.equal(sanitizeSignatureDataUrl('javascript:alert(1)'), '');

  // 2. Persistensi di store per unit tanpa membebani document.blocks[].school
  const smpSchool = {
    ...getDefaultSchoolProfileForUnit('smp'),
    principalSignatureImage: sampleSig,
    signatureUpdatedAt: '2026-11-28T05:00:00Z'
  };
  store.updateSchoolProfile(smpSchool);
  assert.equal(store.getSchoolProfile().principalSignatureImage, sampleSig);
  const kopBlock = store.getState().document?.blocks?.find(b => b.type === 'letterKop');
  if (kopBlock?.school) {
    assert.ok(!kopBlock.school.principalSignatureImage, 'Data URL tanda tangan tidak boleh menumpuk di dalam block dokumen kanvas');
  }

  // 3. Payload & /verify-letter + fallback dinamis dari workspace store
  const verifyStore = createMockBlobStore();
  const wsStore = createMockBlobStore();
  await setUnitBlob(wsStore, 'smp', BLOB_KEYS.SCHOOL_PROFILE, smpSchool);

  const payloadKepsek = buildVerificationPayload({
    entry: {
      sequenceNumber: 7,
      year: 2026,
      typeCode: 'ST',
      nomorSurat: '421.2/007/ST.SMPITA/XI/2026',
      title: 'SURAT TUGAS',
      recipientName: 'Azis Rahman, S.Pd.',
      tanggalSurat: '28 November 2026'
    },
    school: smpSchool,
    signerRole: 'kepala_sekolah',
    manageToken: generateManageToken()
  });
  assert.equal(payloadKepsek.unitId, 'smp');
  assert.equal(payloadKepsek.signerSignatureImage, sampleSig);

  const payloadTu = buildVerificationPayload({
    entry: { sequenceNumber: 8, year: 2026, typeCode: 'KET', nomorSurat: '421.2/008/KET.SMPITA/XI/2026' },
    school: smpSchool,
    signerRole: 'tata_usaha',
    manageToken: generateManageToken()
  });
  assert.equal(payloadTu.signerSignatureImage, '', 'Mode Tata Usaha saja tidak boleh menempelkan gambar TTD Kepala Sekolah');

  // Simulasi QR lama yang tersimpan di Blobs sebelum TTD diunggah (tanpa signerSignatureImage)
  const legacyId = 'SMKIT-2026-ST-OLD99999';
  const legacyToken = generateManageToken();
  const postLegacyRes = await handleVerifyRequest(
    new Request('https://example.netlify.app/verify-letter', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        ...payloadKepsek,
        verificationId: legacyId,
        manageToken: legacyToken,
        signerSignatureImage: ''
      })
    }),
    {},
    () => verifyStore
  );
  assert.equal(postLegacyRes.status, 201);

  // Saat GET ?v=..., backend otomatis mengambil principalSignatureImage terbaru milik unit SMP
  const getLegacyWithWsRes = await handleVerifyRequest(
    new Request(`https://example.netlify.app/verify-letter?v=${encodeURIComponent(legacyId)}`, { method: 'GET' }),
    { wsStoreFactory: () => wsStore },
    () => verifyStore
  );
  assert.equal(getLegacyWithWsRes.status, 200);
  const getLegacyJson = await getLegacyWithWsRes.json();
  assert.equal(getLegacyJson.verification.signerSignatureImage, sampleSig);

  // Render halaman detil scan QR menampilkan gambar TTD Kepala Sekolah saat SAH
  const cardSahHtml = buildVerificationCardHtml(getLegacyJson.verification);
  assert.ok(cardSahHtml.includes('Tanda Tangan Digital Kepala Sekolah'));
  assert.ok(cardSahHtml.includes('class="verify-digital-sig-img"'));
  assert.ok(cardSahHtml.includes(smpSchool.principalName));

  // Setelah dicabut (revoked), tanda tangan digital TIDAK boleh tampil di response maupun UI
  await handleVerifyRequest(
    new Request('https://example.netlify.app/verify-letter', {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ verificationId: legacyId, manageToken: legacyToken, status: 'revoked', reason: 'Dibatalkan' })
    }),
    {},
    () => verifyStore
  );
  const getRevokedRes = await handleVerifyRequest(
    new Request(`https://example.netlify.app/verify-letter?v=${encodeURIComponent(legacyId)}`, { method: 'GET' }),
    { wsStoreFactory: () => wsStore },
    () => verifyStore
  );
  const getRevokedJson = await getRevokedRes.json();
  assert.equal(getRevokedJson.verification.status, 'revoked');
  assert.equal(getRevokedJson.verification.signerSignatureImage, undefined);
  const cardRevokedHtml = buildVerificationCardHtml(getRevokedJson.verification);
  assert.ok(!cardRevokedHtml.includes('verify-digital-sig-img'), 'Surat yang dicabut tidak boleh menampilkan tanda tangan digital');
});

test('Ruang kerja terpadu SMK+SMP menyimpan TTD SMK & SMP terpisah dan QR resolve sesuai unit suratnya', async () => {
  const smkSig = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
  const smpSig = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAD0lEQVR42mNk+M9QzwAEAAgPAQG7X6sOAAAAAElFTkSuQmCC';

  const unifiedProfile = {
    ...getDefaultSchoolProfileForUnit('smk'),
    principalName: 'Dian Nurhamdani, S.Pd.',
    principalSignatureImage: smkSig,
    smpPrincipalSignatureImage: smpSig,
    smpProfile: {
      ...getDefaultSchoolProfileForUnit('smp'),
      principalName: 'Yangyang Budiman, S.Pd.',
      principalSignatureImage: smpSig
    }
  };

  const wsStore = createMockBlobStore();
  const verifyStore = createMockBlobStore();
  await setUnitBlob(wsStore, 'smk', BLOB_KEYS.SCHOOL_PROFILE, unifiedProfile);

  // Surat SMP dibuat di ruang kerja terpadu
  const smpResolvedSchool = store.getEffectiveSchoolForDocument.call({
    state: { schoolProfile: unifiedProfile, kopGallery: [] },
    getSchoolProfile() { return this.state.schoolProfile; }
  }, { targetUnitId: 'smp', nomorSurat: '421.2/010/KET.SMPITA/XI/2026' });

  assert.equal(smpResolvedSchool.unitId, 'smp');
  assert.equal(smpResolvedSchool.principalName, 'Yangyang Budiman, S.Pd.');
  assert.equal(smpResolvedSchool.principalSignatureImage, smpSig);

  const smpPayload = buildVerificationPayload({
    entry: {
      unitId: 'smp',
      sequenceNumber: 10,
      year: 2026,
      typeCode: 'KET',
      nomorSurat: '421.2/010/KET.SMPITA/XI/2026',
      title: 'SURAT KETERANGAN PINDAH SEKOLAH',
      recipientName: 'Siti Aisyah (VIII-A)',
      tanggalSurat: '28 November 2026'
    },
    school: smpResolvedSchool,
    signerRole: 'kepala_sekolah',
    manageToken: generateManageToken()
  });
  assert.equal(smpPayload.unitId, 'smp');
  assert.equal(smpPayload.signerSignatureImage, smpSig);

  // Uji fallback /verify-letter ketika record SMP tidak membawa signerSignatureImage (mengambil smpProfile dari blob terpadu)
  const smpFallbackId = 'SMKIT-2026-KET-SMPUNIF1';
  const postRes = await handleVerifyRequest(
    new Request('https://example.netlify.app/verify-letter', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        ...smpPayload,
        verificationId: smpFallbackId,
        signerSignatureImage: ''
      })
    }),
    {},
    () => verifyStore
  );
  assert.equal(postRes.status, 201);

  const getSmpRes = await handleVerifyRequest(
    new Request(`https://example.netlify.app/verify-letter?v=${encodeURIComponent(smpFallbackId)}`, { method: 'GET' }),
    { wsStoreFactory: () => wsStore },
    () => verifyStore
  );
  assert.equal(getSmpRes.status, 200);
  const getSmpJson = await getSmpRes.json();
  assert.equal(getSmpJson.verification.unitId, 'smp');
  assert.equal(getSmpJson.verification.principalName, 'Yangyang Budiman, S.Pd.');
  assert.equal(getSmpJson.verification.signerSignatureImage, smpSig);
});

test('Prioritas 3 Pre-Flight Check: mendeteksi sisa placeholder, nomor "-", & ketidakcocokan Kop SMK/SMP sebelum pengesahan', () => {
  // Kasus 1: Dokumen masih mengandung placeholder, nomor "-", dan isi SMP di bawah Kop SMK
  const dirty = runDocumentPreFlightCheck({
    entryBase: {
      nomorSurat: '-',
      title: 'SURAT KETERANGAN SISWA',
      recipientName: '_____',
      smartPagesSnapshot: {
        pages: [{ html: '<p>Yang bertanda tangan di bawah ini Kepala SMP IT Al-Hawari menerangkan bahwa nama .............. lahir di [Isi Tempat].</p>' }]
      }
    },
    school: { unitId: 'smk', schoolName: 'SMK IT Al-Hawari' }
  });
  assert.equal(dirty.ok, false);
  const codes = dirty.findings.map(f => f.code);
  assert.ok(codes.includes('missing_nomor'), 'Nomor "-" wajib terdeteksi');
  assert.ok(codes.includes('template_placeholder'), 'Placeholder _______ / ....... / [Isi Tempat] wajib terdeteksi');
  assert.ok(codes.includes('unit_kop_mismatch'), 'Kop SMK vs isi SMP wajib terdeteksi');
  assert.ok(codes.includes('recipient_placeholder'), 'Penerima placeholder wajib terdeteksi');

  // Kasus 2: Dokumen bersih lengkap dengan Kop & unit cocok
  const clean = runDocumentPreFlightCheck({
    entryBase: {
      nomorSurat: '421.5/012/SMKITA/XII/2026',
      title: 'SURAT TUGAS',
      recipientName: 'Amu Nazmudin, S.Kom',
      smartPagesSnapshot: {
        pages: [{ html: '<p>Kepala SMK IT Al-Hawari menugaskan kepada Bapak Amu Nazmudin, S.Kom untuk menghadiri kegiatan dinas di Garut.</p>' }]
      }
    },
    docModel: {
      blocks: [
        { type: 'letterTitle', title: 'SURAT TUGAS', nomor: 'Nomor: 421.5/012/SMKITA/XII/2026' },
        { type: 'paragraph', runs: [{ text: 'Kepala SMK IT Al-Hawari menugaskan kegiatan koordinasi resmi.' }] }
      ]
    },
    school: { unitId: 'smk', schoolName: 'SMK IT Al-Hawari' }
  });
  assert.equal(clean.ok, true);
  assert.equal(clean.findings.length, 0);
});

test('Mail Merge Surat Keluar: pemisahan per nama penerima & ekspor ZIP berisi PDF per file terpisah', async () => {
  const mmItem = {
    id: 'out-mm-zip-1',
    unitId: 'smk',
    sequenceNumber: 10,
    typeCode: 'PBR',
    nomorSurat: '421/010/PBR.SMKITA/XII/2026 s.d. #012 (3 Surat)',
    title: 'SURAT PEMBERITAHUAN TAGIHAN',
    isCombinedMailMerge: true,
    mailMergeVerifications: [
      { index: 1, recipientName: 'Ahmad Fauzi', nomorSurat: '421/010/PBR.SMKITA/XII/2026', unitId: 'smk' },
      { index: 2, recipientName: 'Budi Santoso', nomorSurat: '421/011/PBR.SMKITA/XII/2026', unitId: 'smk' },
      { index: 3, recipientName: 'Budi Santoso', nomorSurat: '421/012/PBR.SMKITA/XII/2026', unitId: 'smk' }
    ]
  };
  const pages = [
    { id: 'mm-out-1-1', html: '<p>Kepada Yth. Ahmad Fauzi</p><p>Tagihan SPP.</p>', showKop: true, targetUnitId: 'smk' },
    { id: 'mm-out-1-2', html: '<p>Lampiran Rincian Ahmad Fauzi.</p>', showKop: false, targetUnitId: 'smk' },
    { id: 'mm-out-2-1', html: '<p>Kepada Yth. Budi Santoso</p><p>Tagihan Praktik.</p>', showKop: true, targetUnitId: 'smk' },
    { id: 'mm-out-3-1', recipientIndex: 2, recipientName: 'Budi Santoso', nomorSurat: '421/012/PBR.SMKITA/XII/2026', html: '<p>Surat Khusus Budi ke-2.</p>', showKop: true, targetUnitId: 'smk' }
  ];

  const groups = extractMailMergeRecipientGroups(mmItem, pages);
  assert.equal(groups.length, 3);
  assert.equal(groups[0].recipientName, 'Ahmad Fauzi');
  assert.equal(groups[0].pages.length, 2, 'Penerima pertama harus menggabungkan halaman 1 & 2 miliknya');
  assert.equal(groups[0].fileBase, '010_PBR_Ahmad-Fauzi');
  assert.equal(groups[1].fileBase, '011_PBR_Budi-Santoso');
  assert.equal(groups[2].fileBase, '012_PBR_Budi-Santoso');

  // Uji nama file dedup bila 2 grup punya nama & sequence identik
  const dupGroups = extractMailMergeRecipientGroups(
    { sequenceNumber: 5, typeCode: 'KET' },
    [
      { id: 'p-1', recipientIndex: 0, recipientName: 'Siti Aminah', nomorSurat: '421/005/KET', html: '<p>A</p>' },
      { id: 'p-2', recipientIndex: 0, recipientName: 'Siti Aminah', nomorSurat: '421/005/KET', html: '<p>B</p>' },
      { id: 'mm-out-9-1', recipientName: 'Siti Aminah', nomorSurat: '421/005/KET', html: '<p>C</p>' }
    ]
  );
  assert.equal(dupGroups.length, 2);
  assert.notEqual(dupGroups[0].fileBase, dupGroups[1].fileBase);

  // Bangun DocumentModel per nama dan hasilkan ZIP PDF Vektor via runBatchPdfZipInWorker
  const workerItems = groups.map((g) => {
    const built = buildOutgoingPagesDocModel({
      pages: g.pages,
      item: mmItem,
      baseSetup: { paperSize: 'a4', orientation: 'portrait', showKop: false },
      fallbackSchool: DEFAULT_SCHOOL_PROFILE,
      kopGallery: [],
      nomorOverride: g.nomorSurat,
      recipientOverride: g.recipientName
    });
    return {
      fileName: `${g.fileBase}.pdf`,
      docModel: built.docModel,
      options: {
        paperSize: 'a4',
        orientation: 'portrait',
        signatureMode: 'manual',
        schoolProfile: built.schoolProfile
      }
    };
  });

  const zipRes = await runBatchPdfZipInWorker({ items: workerItems });
  assert.equal(zipRes.fileCount, 3);
  const parsedZip = await readZipPackage(zipRes.bytes);
  const entryNames = Object.keys(parsedZip.files).filter(k => !parsedZip.files[k].dir);
  assert.deepEqual(entryNames, [
    '010_PBR_Ahmad-Fauzi.pdf',
    '011_PBR_Budi-Santoso.pdf',
    '012_PBR_Budi-Santoso.pdf'
  ]);
  for (const name of entryNames) {
    const fileBytes = await parsedZip.file(name).async('uint8array');
    const pdfStr = Buffer.from(fileBytes).toString('latin1', 0, 16);
    assert.ok(pdfStr.startsWith('%PDF-1.'), `Entri ZIP ${name} wajib berupa file PDF valid`);
  }
});

test('Auto-update Surat Keluar tanpa refresh: upsert cross-unit & event docbuilder:outgoing-updated selalu terpicu', () => {
  const prevWin = globalThis.window;
  const prevCustomEvent = globalThis.CustomEvent;
  const events = [];
  globalThis.CustomEvent = class MockCustomEvent {
    constructor(type, init = {}) {
      this.type = type;
      this.detail = init.detail || null;
    }
  };
  globalThis.window = {
    dispatchEvent(ev) {
      events.push(ev);
    }
  };

  try {
    const prevAuth = store.getState().authUser;
    const prevUnit = store.getState().activeUnitId;
    const prevOutgoing = store.getOutgoingLetters();
    store.setState({
      authUser: { id: 'adm-1', username: 'admin', role: 'admin', unitId: 'all', active: true },
      activeUnitId: 'smk',
      outgoingLetters: []
    }, false);

    // Simulasikan pengesahan surat SMP dari Admin yang sedang aktif di SMK
    const smpItem = {
      id: 'out-auto-smp-99',
      unitId: 'smp',
      sequenceNumber: 99,
      year: 2026,
      typeCode: 'KET',
      nomorSurat: '421.2/099/KET.SMPITA/XII/2026',
      title: 'SURAT KETERANGAN SMP LIVE',
      isVerifiedSah: true,
      verificationStatus: 'sah'
    };
    store.upsertOutgoingLetterFromCloud(smpItem);
    assert.ok(store.getOutgoingLetters().some(x => x.id === 'out-auto-smp-99'), 'Surat SMP wajib langsung masuk ke daftar Surat Keluar');

    // Simulasikan pembaruan status / pencabutan / hapus
    store.updateOutgoingLetterVerification('out-auto-smp-99', { verificationStatus: 'revoked', isVerifiedSah: false });
    store.removeOutgoingLetter('out-auto-smp-99');

    const outgoingEvents = events.filter(e => e.type === 'docbuilder:outgoing-updated');
    assert.deepEqual(
      outgoingEvents.map(e => e.detail?.action),
      ['upsert', 'verify_update', 'remove'],
      'Setiap mutasi pengesahan surat keluar wajib memicu event docbuilder:outgoing-updated'
    );

    store.setState({
      authUser: prevAuth,
      activeUnitId: prevUnit,
      outgoingLetters: prevOutgoing
    }, false);
  } finally {
    globalThis.window = prevWin;
    globalThis.CustomEvent = prevCustomEvent;
  }
});

test('Regresi Ukuran QR Surat Keluar: celah TTD sempit tidak menyusutkan QR menjadi 50px & mempertahankan ukuran pas >= 76px', () => {
  const defPlacement = normalizeQrPlacement({}, 1);
  assert.equal(defPlacement.sizePx, 94, 'Default ukuran QR baru harus 94px (~2.5 cm) agar jelas & tegas');
  assert.equal(clampOutgoingQrSizePx(50), 76, 'Clamp ukuran QR keluar tidak boleh lebih kecil dari 76px');
  assert.equal(clampOutgoingQrSizePx(94), 94);
  assert.equal(clampOutgoingQrSizePx(114), 114);

  const env = createMiniDomEnv();
  const sheet = new env.MiniElement('div');
  sheet.className = 'smart-paper-sheet';
  const page = new env.MiniElement('div');
  page.className = 'smart-editable-page';
  const sigTd = new env.MiniElement('td');
  sigTd.textContent = 'Garut, 5 Desember 2026 Kepala Sekolah Dian Nurhamdani, S.Pd.';
  sigTd.childNodes = [
    { nodeType: 3, nodeValue: 'Garut, 5 Desember 2026', parentElement: { tagName: 'P', getBoundingClientRect: () => ({ left: 420, top: 520, right: 600, bottom: 536, width: 180, height: 16 }) } },
    { nodeType: 3, nodeValue: 'Kepala Sekolah', parentElement: { tagName: 'P', getBoundingClientRect: () => ({ left: 420, top: 538, right: 600, bottom: 554, width: 180, height: 16 }) } },
    { nodeType: 3, nodeValue: 'Dian Nurhamdani, S.Pd.', parentElement: { tagName: 'STRONG', getBoundingClientRect: () => ({ left: 420, top: 610, right: 600, bottom: 626, width: 180, height: 16 }) } }
  ];
  sigTd._rect = { left: 400, top: 515, right: 620, bottom: 640, width: 220, height: 125 };
  const sigTable = new env.MiniElement('table');
  const sigTr = new env.MiniElement('tr');
  sigTr.appendChild(sigTd);
  sigTable.appendChild(sigTr);
  page.appendChild(sigTable);
  sheet.appendChild(page);

  const stage = new env.MiniElement('div');
  stage.className = 'floating-qr-stage';
  stage.dataset.qrPage = '0';
  stage._rect = { left: 0, top: 0, right: 794, bottom: 1123, width: 794, height: 1123 };
  stage.offsetWidth = 794;
  sheet.appendChild(stage);
  env.docBody.appendChild(sheet);

  // Gap between "Kepala Sekolah" (bottom 554) and "Dian" (top 610) is 56px (< 100px).
  const preserved = calibratePlacementFromDom([stage], { pageIndex: 0, sizePx: 94, customPositioned: false }, 94, {
    school: { principalName: 'Dian Nurhamdani, S.Pd.' },
    preserveExplicitSize: true
  });
  assert.equal(preserved.sizePx, 94, 'Saat dikunci ke Surat Keluar dengan preserveExplicitSize=true, ukuran pilihan user (94px) wajib utuh');

  const autoCal = calibratePlacementFromDom([stage], { pageIndex: 0, sizePx: 94, customPositioned: false }, 94, {
    school: { principalName: 'Dian Nurhamdani, S.Pd.' },
    preserveExplicitSize: false
  });
  assert.ok(autoCal.sizePx >= 76, `Mode otomatis pada celah sempit 56px minimal 76px agar tidak mengecil jadi 50px (aktual: ${autoCal.sizePx}px)`);
});

test('Alur Terpisah Tahap 1 (Terbitkan QR Dulu) -> Edit/Sesuaikan -> Tahap 2 (Kunci & Simpan ke Surat Keluar dengan QR yang sama)', async () => {
  const prevSmartDoc = store.getState().smartDocument;
  const prevOutgoing = store.getOutgoingLetters();
  const prevAuthUser = store.getState().authUser;
  const prevFetch = globalThis.fetch;

  const sampleDoc = buildSuratTugasSppdDocModel({ nomorSurat: '800/020/ST.SMKITA/XII/2026' });
  store.setState({
    authUser: { id: 'adm-1', username: 'admin', role: 'admin', unitId: 'all', active: true },
    smartDocument: sampleDoc,
    outgoingLetters: []
  }, false);

  // Mock fetch ke /verify-letter agar terdaftar sukses tanpa jaringan nyata
  globalThis.fetch = async (url) => {
    if (String(url).includes('/verify-letter')) {
      return {
        ok: true,
        status: 201,
        text: async () => JSON.stringify({ ok: true, verification: { status: 'sah' } })
      };
    }
    return { ok: false, status: 404, text: async () => '{}' };
  };

  try {
    // 1. UI modal baru tanpa checkbox membingungkan, menampilkan status strip & pilihan ukuran QR jelas
    const htmlBaru = buildSignerRoleSelectorHtml({ showInlineToggle: false, existingVerification: null });
    assert.ok(htmlBaru.includes('authorize-status-strip'), 'UI modal baru wajib menampilkan header status rapi');
    assert.ok(!htmlBaru.includes('chk-out-authorize-sah'), 'UI modal terpisah tidak menampilkan checkbox toggle ganda');
    assert.ok(htmlBaru.includes('94 px • Pas &amp; Jelas') || htmlBaru.includes('94 px • Pas & Jelas'), 'Pilihan ukuran QR jelas harus tampil');

    const entryBase = {
      nomorSurat: '800/020/ST.SMKITA/XII/2026',
      sequenceNumber: 20,
      typeCode: 'ST',
      year: '2026',
      title: 'Surat Tugas Uji Alur Terpisah',
      perihal: 'Tugas Dinas',
      recipientName: 'Guru A',
      tanggalSurat: '5 Desember 2026',
      signerName: 'Dian Nurhamdani, S.Pd.',
      sourceMode: 'smart',
      document: sampleDoc
    };

    // 2. Tahap 1: Terbitkan QR Dulu (TIDAK boleh langsung masuk Surat Keluar)
    const stage1 = await issueCanvasQrOnly({
      entryBase,
      school: DEFAULT_SCHOOL_PROFILE,
      signerRole: 'kepala_sekolah',
      preferredQrSizePx: 114,
      syncActiveDocMode: 'smart',
      skipPreFlightCheck: true
    });
    assert.equal(store.getOutgoingLetters().length, 0, 'Terbitkan QR Dulu TIDAK boleh mengunci surat ke Surat Keluar');
    assert.equal(stage1.verification.isVerifiedSah, true);
    assert.equal(stage1.verification.outgoingId, '');
    assert.equal(stage1.placement.sizePx, 114, 'Ukuran QR pilihan (114px) harus terkunci di kanvas');

    const htmlQrReady = buildSignerRoleSelectorHtml({
      showInlineToggle: false,
      existingVerification: stage1.verification
    });
    assert.ok(htmlQrReady.includes('Barcode QR SAH Sudah Aktif di Kanvas'));

    // 3. Tahap 2: Kunci & Simpan ke Surat Keluar menggunakan QR yang sudah terbit di kanvas
    const stage2 = await authorizeAndRecordOutgoing({
      entryBase: { ...entryBase, document: store.getState().smartDocument },
      school: DEFAULT_SCHOOL_PROFILE,
      signerRole: 'kepala_sekolah',
      authorizeSah: true,
      archiveFormat: 'docx',
      preferredQrSizePx: 114,
      existingVerification: store.getState().smartDocument?.verification,
      syncActiveDocMode: 'smart',
      skipPreFlightCheck: true
    });

    assert.equal(store.getOutgoingLetters().length, 1, 'Setelah Tahap 2, surat masuk tepat 1 entri di Surat Keluar');
    assert.equal(
      stage2.recorded.verificationId,
      stage1.verification.verificationId,
      'ID Barcode QR dari Tahap 1 wajib dipakai ulang tanpa menerbitkan QR duplikat'
    );
    assert.equal(
      store.getState().smartDocument?.verification?.outgoingId,
      stage2.recorded.id,
      'Verification aktif di kanvas wajib tertaut ke outgoingId Surat Keluar'
    );
  } finally {
    globalThis.fetch = prevFetch;
    store.setState({
      authUser: prevAuthUser,
      smartDocument: prevSmartDoc,
      outgoingLetters: prevOutgoing
    }, false);
  }
});

test('Kalibrasi QR multi-baris TTD tidak menimpa baris tanggal/Kepala Sekolah & UI Atur Posisi QR Surat Keluar tersedia', () => {
  const env = createMiniDomEnv();
  const sheet = new env.MiniElement('div');
  sheet.className = 'smart-paper-sheet';
  sheet.offsetWidth = 794;
  sheet.getBoundingClientRect = () => ({ left: 0, top: 0, right: 794, bottom: 1123, width: 794, height: 1123 });

  const page = new env.MiniElement('div');
  page.className = 'smart-editable-page';

  // Satu blok <p> berisi tanggal di atas & "Kepala Sekolah," di bawah (jarak vertikal berbeda)
  const titleBlock = new env.MiniElement('p');
  titleBlock.textContent = 'Garut, 17 Desember 2026 Kepala Sekolah,';
  titleBlock._rect = { left: 420, top: 700, right: 640, bottom: 742, width: 220, height: 42 };
  titleBlock.childNodes = [
    { nodeType: 3, nodeValue: 'Garut, 17 Desember 2026', parentElement: { tagName: 'SPAN', getBoundingClientRect: () => ({ left: 420, top: 700, right: 600, bottom: 718, width: 180, height: 18 }) } },
    { nodeType: 3, nodeValue: 'Kepala Sekolah,', parentElement: { tagName: 'SPAN', getBoundingClientRect: () => ({ left: 420, top: 722, right: 560, bottom: 742, width: 140, height: 20 }) } }
  ];

  const nameBlock = new env.MiniElement('p');
  nameBlock.textContent = 'Dian Nurhamdani, S.Pd.';
  nameBlock._rect = { left: 420, top: 830, right: 610, bottom: 848, width: 190, height: 18 };
  nameBlock.childNodes = [
    { nodeType: 3, nodeValue: 'Dian Nurhamdani, S.Pd.', parentElement: nameBlock }
  ];

  page.appendChild(titleBlock);
  page.appendChild(nameBlock);

  const stage = new env.MiniElement('div');
  stage.className = 'floating-qr-stage';
  stage.dataset.qrPage = '0';
  stage.offsetWidth = 794;
  stage._rect = { left: 0, top: 0, right: 794, bottom: 1123, width: 794, height: 1123 };

  sheet.appendChild(page);
  sheet.appendChild(stage);

  const outPlacement = calibratePlacementFromDom([stage], { pageIndex: 0, sizePx: 94, customPositioned: false }, 94, {
    school: { principalName: 'Dian Nurhamdani, S.Pd.' }
  });
  const topPx = (outPlacement.yPct / 100) * 1123;
  // "Garut, 17 Desember 2026" berakhir di y=718; QR wajib dimulai di bawah baris tanggal (>= 730px)
  assert.ok(topPx >= 730, `QR harus berada di celah TTD di bawah Kepala Sekolah (topPx=${topPx.toFixed(1)}), bukan menimpa tanggal`);

  const outgoingSrc = fs.readFileSync(new URL('../js/ui/outgoingLettersView.js', import.meta.url), 'utf8');
  assert.match(outgoingSrc, /id="btn-modal-out-edit-qr"/);
  assert.match(outgoingSrc, /id="out-qr-edit-toolbar"/);
  assert.match(outgoingSrc, /id="btn-out-qr-expand-ttd"/);
  assert.match(outgoingSrc, /id="btn-out-layout-adjust"/);
  assert.match(outgoingSrc, /id="out-layout-block-bar"/);
  assert.match(outgoingSrc, /updateOutgoingQrPlacementCloud/);
  assert.match(outgoingSrc, /mountInteractiveFloatingQr/);
});

test('Popup Pengesahan Surat Keluar: scan placeholder [..], mode Draf vs QR Aktif, dropdown penandatangan & segmen 2,0/2,5/3,0 cm', () => {
  // 1. Scan placeholder /\[[^\]]+\]/g
  const scanRes = scanDocumentBracketPlaceholders({
    docModel: {
      blocks: [
        { type: 'paragraph', text: 'Yang bertanda tangan menerangkan bahwa [Nama], NISN [NISN], kelas [kelas] ([Nama]) telah melanggar tata tertib.' }
      ]
    }
  });
  assert.equal(scanRes.hasPlaceholders, true);
  assert.equal(scanRes.count, 3, 'Duplikat [Nama] harus dihitung sekali -> 3 item unik');
  assert.equal(scanRes.headingText, '3 data siswa belum diisi');
  assert.equal(scanRes.summaryText, 'Nama, NISN, dan kelas');

  const cleanScan = scanDocumentBracketPlaceholders({
    docModel: {
      blocks: [{ type: 'paragraph', text: 'Ahmad Rizky Pratama, NISN 0091234567, kelas X DPIB.' }]
    }
  });
  assert.equal(cleanScan.hasPlaceholders, false);
  assert.equal(cleanScan.count, 0);

  // 2. Render panel kanan: dropdown Penandatangan, segmen PDF terkunci / Word (.docx), segmen 2,0 / 2,5 / 3,0 cm (default 2,5 cm)
  const draftHtml = buildSignerRoleSelectorHtml({ showInlineToggle: false, existingVerification: null });
  assert.ok(draftHtml.includes('<select'), 'Penandatangan harus menggunakan dropdown <select>');
  assert.ok(draftHtml.includes('PDF terkunci') && draftHtml.includes('Word (.docx)'));
  assert.ok(draftHtml.includes('2,0 cm') && draftHtml.includes('2,5 cm') && draftHtml.includes('3,0 cm'));
  assert.ok(draftHtml.includes('value="94" aria-label="94 px • Pas &amp; Jelas" checked') || draftHtml.includes('value="94" aria-label="94 px • Pas & Jelas" checked'), 'Default QR harus 2,5 cm (94px)');
  assert.ok(!draftHtml.includes('Barcode QR SAH Sudah Aktif di Kanvas'), 'Status Draf tidak boleh menyebut QR aktif');

  const activeHtml = buildSignerRoleSelectorHtml({
    showInlineToggle: false,
    existingVerification: { isVerifiedSah: true, qrDataUrl: 'data:image/png;base64,AA==', verificationId: 'SMKIT-2027-PBR-WUGXDPVE', outgoingId: '' }
  });
  assert.ok(activeHtml.includes('Barcode QR SAH Sudah Aktif di Kanvas'));
  assert.ok(activeHtml.includes('SMKIT-2027-PBR-WUGXDPVE'));
});
