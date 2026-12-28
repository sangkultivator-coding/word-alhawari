import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';

import {
  CERTIFICATE_ASSET_LIBRARY,
  CERTIFICATE_BG_PATTERNS,
  CERTIFICATE_BG_PRESETS,
  CERTIFICATE_CATEGORIES,
  CERTIFICATE_FONTS,
  CERTIFICATE_FRAME_FINISHES,
  CERTIFICATE_FRAME_PRESETS,
  CERTIFICATE_FRAME_STYLES,
  CERTIFICATE_FRAME_TEXTURES,
  CERTIFICATE_TEMPLATES,
  CERTIFICATE_TEXT_EFFECTS,
  SAMPLE_CERTIFICATE_ROWS,
  buildBatchExportFilename,
  buildCertificateBatchItems,
  buildCertificateBatchRecapCsv,
  buildCertificateBatchRecapRows,
  buildCertificateVerificationRecord,
  buildConfigFromTemplate,
  buildHeuristicCertificateCopy,
  buildParticipantWhatsAppMessage,
  computeAutoFitFontSize,
  computeBackPageSummary,
  createDefaultBackPageConfig,
  createDefaultCertificateConfig,
  createDefaultCertificateElements,
  findLongestBatchParticipantIndex,
  formatCertificateNomor,
  getCertificateTemplateById,
  guessCertificateColumnMapping,
  migrateLegacyGroupedElements,
  parseCertProjectPayload,
  parseCertificateSpreadsheet,
  runCertificatePreflightChecks,
  sanitizeCertificateFilename,
  serializeCertProjectPayload
} from '../js/letters/certificates.js';
import { buildPdfFromJpegPages } from '../js/utils/pdfExport.js';
import { buildSampleXlsxBytes } from '../js/letters/mailMerge.js';
import { getJSZip } from '../js/utils/zip.js';
import {
  applyCertificateAiPlan,
  findMatchingAssetsForText,
  parsePastedParticipantsText,
  planCertificateAiHeuristic
} from '../js/letters/certAiCopilot.js';
import { getDefaultSchoolProfileForUnit } from '../js/letters/schoolProfile.js';
import { handleVerifyRequest } from '../netlify/functions/verify-letter.mjs';

test('createDefaultCertificateConfig, 200 template premium & artistik (ala Canva, batik, botani, seni, dll), 11 font & formatCertificateNomor resmi', () => {
  const smk = getDefaultSchoolProfileForUnit('smk');
  const smp = getDefaultSchoolProfileForUnit('smp');

  const cfgSmk = createDefaultCertificateConfig(smk, 12);
  assert.equal(cfgSmk.unitId, 'smk');
  assert.equal(cfgSmk.showQr, false, 'Barcode Cap Legal tidak boleh muncul default sebelum disahkan');
  assert.match(cfgSmk.nomorSertifikat, /SERT\.SMKITA/);
  assert.ok(CERTIFICATE_TEMPLATES.length >= 200, `Harus ada >= 200 template premium, saat ini ${CERTIFICATE_TEMPLATES.length}`);
  assert.ok(CERTIFICATE_FONTS.length >= 10);

  // Pastikan ID unik & semua kategori penting tersedia termasuk Seni & Budaya serta Alam & Botani
  const uniqueIds = new Set(CERTIFICATE_TEMPLATES.map(t => t.id));
  assert.equal(uniqueIds.size, CERTIFICATE_TEMPLATES.length, 'Semua ID template harus unik');
  for (const cat of ['Pendidikan', 'Peringkat', 'Keagamaan', 'Seni & Budaya', 'Alam & Botani', 'Penghargaan', 'Kompetisi', 'Pelatihan', 'Seminar', 'Kustom']) {
    assert.ok(CERTIFICATE_CATEGORIES.includes(cat), `Kategori ${cat} harus ada`);
    assert.ok(CERTIFICATE_TEMPLATES.some(t => t.category === cat), `Minimal 1 template pada kategori ${cat}`);
  }

  // Pastikan corak batik, botani/tanaman, & bingkai karya seni unik tersedia
  const styles = new Set(CERTIFICATE_FRAME_STYLES.map(s => s.id));
  const patterns = new Set(CERTIFICATE_BG_PATTERNS.map(p => p.id));
  for (const st of [
    'batik-border', 'mega-mendung-frame', 'botanical-vine', 'floral-corner', 'tropical-canopy',
    'watercolor-brush', 'manuscript-scroll', 'stained-glass-frame', 'islamic-mihrab', 'origami-corners',
    'diagonal-ribbon-gold', 'hex-corner-cluster', 'curved-wave-split', 'gold-arch-pillar',
    'vintage-corner-bracket', 'multi-pastel-blocks', 'geometric-triangle-mosaic', 'circular-mandala-corner'
  ]) {
    assert.ok(styles.has(st), `Frame style artistik ${st} harus terdaftar`);
  }
  for (const pt of ['batik-kawung', 'batik-parang', 'batik-mega-mendung', 'batik-truntum', 'botanical-leaves', 'sakura-floral', 'tropical-fern', 'watercolor-wash', 'stained-mosaic', 'constellation', 'origami-facets', 'arabesque-wave']) {
    assert.ok(patterns.has(pt), `Background pattern artistik ${pt} harus terdaftar`);
  }

  // Pastikan style/finish/texture/pattern yang dipakai template terdaftar di katalog engine
  const validStyles = new Set(CERTIFICATE_FRAME_STYLES.map(s => s.id));
  const validFinishes = new Set(CERTIFICATE_FRAME_FINISHES.map(f => f.id));
  const validTextures = new Set(CERTIFICATE_FRAME_TEXTURES.map(t => t.id));
  const validPatterns = new Set(CERTIFICATE_BG_PATTERNS.map(p => p.id));
  for (const tpl of CERTIFICATE_TEMPLATES) {
    if (tpl.frameStyle) assert.ok(validStyles.has(tpl.frameStyle), `Invalid frameStyle on ${tpl.id}: ${tpl.frameStyle}`);
    if (tpl.frameFinish) assert.ok(validFinishes.has(tpl.frameFinish), `Invalid frameFinish on ${tpl.id}: ${tpl.frameFinish}`);
    if (tpl.frameTexture) assert.ok(validTextures.has(tpl.frameTexture), `Invalid frameTexture on ${tpl.id}: ${tpl.frameTexture}`);
    if (tpl.bgPattern) assert.ok(validPatterns.has(tpl.bgPattern), `Invalid bgPattern on ${tpl.id}: ${tpl.bgPattern}`);
  }

  // Pastikan buildConfigFromTemplate menerapkan tema terang & gelap kontras tinggi
  const darkTpl = getCertificateTemplateById('bintang-kelas-vip');
  const darkCfg = buildConfigFromTemplate(cfgSmk, darkTpl, { applySampleCopy: true });
  assert.equal(darkCfg.isDark, true);
  assert.equal(darkCfg.frameStyle, 'bevel-3d');
  assert.equal(darkCfg.title, darkTpl.sampleTitle);
  assert.equal(darkCfg.elements.subtitle.color, darkTpl.mutedColor);
  assert.equal(darkCfg.elements.nomor.color, '#cbd5e1');

  assert.ok(cfgSmk.elements?.recipientName?.fontFamily?.includes('Great Vibes'));
  const els = createDefaultCertificateElements(CERTIFICATE_TEMPLATES[0]);
  assert.equal(els.logoLeft.visible, true);
  assert.equal(els.logoRight.visible, true);

  const nomorSmp = formatCertificateNomor({
    sequenceNumber: 5,
    schoolProfile: smp,
    date: new Date('2026-12-24')
  });
  assert.match(nomorSmp, /005\/SERT\.SMPITA\/XII\/2026/);
});

test('parseCertificateSpreadsheet & buildCertificateBatchItems menghasilkan sertifikat massal + QR unik tiap peserta', async () => {
  const smk = getDefaultSchoolProfileForUnit('smk');
  const xlsxBytes = await buildSampleXlsxBytes(SAMPLE_CERTIFICATE_ROWS, 'uint8array');
  const parsed = await parseCertificateSpreadsheet(xlsxBytes, 'peserta.xlsx');

  assert.equal(parsed.rows.length, SAMPLE_CERTIFICATE_ROWS.length);
  const mapping = guessCertificateColumnMapping(parsed.headers);
  assert.equal(mapping.nameCol, 'Nama');
  assert.equal(mapping.roleCol, 'Predikat');

  const cfg = {
    ...createDefaultCertificateConfig(smk, 1),
    eventName: 'Gebyar Prestasi Al-Hawari 2026',
    bodyText: 'Diberikan kepada {{NAMA}} sebagai {{PERAN}} dari {{KELAS}}.'
  };

  const items = buildCertificateBatchItems(cfg, parsed.rows, mapping, {
    startSequence: 10,
    schoolProfile: smk,
    authorizeQr: true,
    date: new Date('2026-12-24')
  });

  assert.equal(items.length, SAMPLE_CERTIFICATE_ROWS.length);
  assert.equal(items[0].recipientName, 'Ahmad Fauzi Ramadhan');
  assert.equal(items[0].roleBadge, 'JUARA I');
  assert.match(items[0].bodyText, /Ahmad Fauzi Ramadhan/);
  assert.match(items[0].bodyText, /JUARA I/);
  assert.match(items[0].bodyText, /XI TKJ 1/);
  assert.ok(items[0].qrDataUrl.startsWith('data:image/png;base64,'));
  assert.ok(items[0].verification?.verificationId);
  assert.notEqual(items[0].verification.verificationId, items[1].verification.verificationId);
  assert.notEqual(items[0].nomorSertifikat, items[1].nomorSertifikat);
});

test('buildCertificateVerificationRecord & buildHeuristicCertificateCopy menghasilkan payload valid', () => {
  const smp = getDefaultSchoolProfileForUnit('smp');
  const copyLomba = buildHeuristicCertificateCopy('Sertifikat Juara 1 Lomba Adzan tingkat SMP', smp);
  assert.equal(copyLomba.title, 'PIAGAM PENGHARGAAN');
  assert.equal(copyLomba.roleBadge, 'JUARA I');
  assert.equal(copyLomba.suggestedTemplateId, 'piagam-emas-klasik');

  const copyTahfidz = buildHeuristicCertificateCopy('Syahadah Tahfidz Al-Quran Juz 30', smp);
  assert.equal(copyTahfidz.title, 'SYAHADAH PENGHARGAAN');
  assert.equal(copyTahfidz.suggestedTemplateId, 'tahfidz-islami');

  const cfg = createDefaultCertificateConfig(smp, 3);
  const rec = buildCertificateVerificationRecord(cfg, {
    sequenceNumber: 3,
    recipientName: 'Nadia Putri',
    roleBadge: 'JUARA I',
    nomorSertifikat: cfg.nomorSertifikat
  }, smp);
  assert.equal(rec.payload.typeCode, 'SERT');
  assert.equal(rec.payload.recipientName, 'Nadia Putri');
  assert.equal(rec.payload.signerSignatureImage, '');
  assert.match(rec.payload.verificationStatement, /Cap Legal Digital/i);
  assert.ok(rec.qrDataUrl.startsWith('data:image/png;base64,'));
});

test('Cap Legal QR sertifikat: posisi pojok kanan bawah, >= 12 efek teks, & scan end-to-end asli via verify-letter', async () => {
  assert.ok(CERTIFICATE_TEXT_EFFECTS.length >= 12);
  const els = createDefaultCertificateElements(CERTIFICATE_TEMPLATES[0]);
  assert.ok(els.qrBlock.xPct >= 85 && els.qrBlock.yPct >= 80, 'QR Cap Legal harus berada di pojok kanan bawah');
  assert.ok(els.qrBlock.xPct - els.sigName.xPct >= 20, 'QR Cap Legal tidak boleh menumpuk blok TTD');

  // Seluruh elemen header yayasan & TTD harus terpisah (tidak digabung)
  assert.equal(els.headerOrg, undefined);
  assert.equal(els.signatureBlock, undefined);
  for (const id of ['headerFoundation', 'headerSchool', 'headerAddress', 'sigDate', 'sigTitle', 'sigImage', 'sigName', 'sigNip']) {
    assert.ok(els[id], `Elemen independen ${id} harus tersedia`);
  }

  // Migrasi proyek lama yang masih memiliki headerOrg / signatureBlock
  const legacyCfg = {
    templateId: 'piagam-emas-klasik',
    elements: {
      headerOrg: { id: 'headerOrg', xPct: 50, yPct: 16, fontSize: 28, visible: true },
      signatureBlock: { id: 'signatureBlock', xPct: 64, yPct: 78, fontSize: 21, visible: true }
    }
  };
  migrateLegacyGroupedElements(legacyCfg, getDefaultSchoolProfileForUnit('smk'));
  assert.equal(legacyCfg.elements.headerOrg, undefined);
  assert.equal(legacyCfg.elements.signatureBlock, undefined);
  assert.equal(legacyCfg.elements.headerSchool.xPct, 50);
  assert.equal(legacyCfg.elements.sigName.xPct, 64);
  assert.ok(legacyCfg.foundationText.length > 3);
  assert.ok(legacyCfg.schoolNameText.length > 3);

  const smk = getDefaultSchoolProfileForUnit('smk');
  const cfg = createDefaultCertificateConfig(smk, 9);
  const rec = buildCertificateVerificationRecord(cfg, {
    sequenceNumber: 9,
    recipientName: 'Ahmad Fauzi Ramadhan',
    roleBadge: 'JUARA I',
    nomorSertifikat: cfg.nomorSertifikat
  }, smk);

  const memStore = new Map();
  const mockStoreFactory = () => ({
    async get(key) { return memStore.has(key) ? JSON.parse(memStore.get(key)) : null; },
    async setJSON(key, value, opts = {}) {
      if (opts.onlyIfNew && memStore.has(key)) return { modified: false };
      memStore.set(key, JSON.stringify(value));
      return { modified: true };
    }
  });

  const postReq = new Request('https://copilot-dokumen-alhawari.netlify.app/verify-letter', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(rec.payload)
  });
  const postRes = await handleVerifyRequest(postReq, { hmacSecret: 'test-secret-key' }, mockStoreFactory);
  assert.equal(postRes.status, 201);

  const getReq = new Request(`https://copilot-dokumen-alhawari.netlify.app/verify-letter?v=${encodeURIComponent(rec.payload.verificationId)}`, {
    method: 'GET'
  });
  const getRes = await handleVerifyRequest(getReq, { hmacSecret: 'test-secret-key' }, mockStoreFactory);
  assert.equal(getRes.status, 200);
  const body = await getRes.json();
  assert.equal(body.ok, true);
  assert.equal(body.verification.status, 'sah');
  assert.equal(body.verification.typeCode, 'SERT');
  assert.equal(body.verification.recipientName, 'Ahmad Fauzi Ramadhan');
  assert.equal(body.verification.cryptoVerified, true);
  assert.equal(body.verification.signerSignatureImage, '');
  assert.match(body.verification.verificationStatement, /Cap Legal Digital/i);
});

test('127 aset vektor SVG elemen sertifikat, 32 preset latar, 30 pola latar, 52 preset bingkai, 60 model, 20 material & 18 serat', () => {
  assert.ok(CERTIFICATE_ASSET_LIBRARY.length >= 120, `Harus ada >= 120 elemen SVG, saat ini ${CERTIFICATE_ASSET_LIBRARY.length}`);
  assert.ok(CERTIFICATE_BG_PRESETS.length >= 30, `Harus ada >= 30 preset latar, saat ini ${CERTIFICATE_BG_PRESETS.length}`);
  assert.ok(CERTIFICATE_BG_PATTERNS.length >= 30, `Harus ada >= 30 pola latar, saat ini ${CERTIFICATE_BG_PATTERNS.length}`);
  assert.ok(CERTIFICATE_FRAME_STYLES.length >= 60, `Harus ada >= 60 model bingkai, saat ini ${CERTIFICATE_FRAME_STYLES.length}`);
  assert.ok(CERTIFICATE_FRAME_FINISHES.length >= 20, `Harus ada >= 20 material bingkai, saat ini ${CERTIFICATE_FRAME_FINISHES.length}`);
  assert.ok(CERTIFICATE_FRAME_TEXTURES.length >= 18, `Harus ada >= 18 serat bingkai, saat ini ${CERTIFICATE_FRAME_TEXTURES.length}`);
  assert.ok(CERTIFICATE_FRAME_PRESETS.length >= 50, `Harus ada >= 50 preset bingkai, saat ini ${CERTIFICATE_FRAME_PRESETS.length}`);
  const seenAssetIds = new Set();
  for (const asset of CERTIFICATE_ASSET_LIBRARY) {
    assert.ok(!seenAssetIds.has(asset.id), `Duplikat ID aset: ${asset.id}`);
    seenAssetIds.add(asset.id);
    const fullPath = path.resolve(asset.src);
    assert.ok(fs.existsSync(fullPath), `Aset tidak ditemukan: ${asset.src}`);
    const content = fs.readFileSync(fullPath, 'utf8');
    assert.ok(content.includes('<svg') && content.includes('</svg>'), `SVG tidak valid: ${asset.src}`);
  }
});

test('Paket A Massal Pro: nama file ZIP aman, auto-fit nama panjang, peserta terpanjang, rekap Excel/CSV + link QR & pesan WA', async () => {
  const smk = getDefaultSchoolProfileForUnit('smk');
  const cfg = {
    ...createDefaultCertificateConfig(smk, 1),
    showQr: true,
    eventName: 'Gebyar Prestasi 2026',
    bodyText: 'Diberikan kepada {{NAMA}} dari {{ASAL}} (No. {{NOMOR}}).'
  };
  assert.equal(cfg.autoFitLongName, true);

  // 1. Sanitasi nama file & penomoran ZIP unik
  assert.equal(sanitizeCertificateFilename('Dr. H. Ahmad/Fauzi:*?"<>|'), 'Dr._H._Ahmad_Fauzi');
  assert.equal(buildBatchExportFilename({ recipientName: 'Ahmad Fauzi Ramadhan' }, 0, 120, 'pdf'), '001_Ahmad_Fauzi_Ramadhan.pdf');
  assert.equal(buildBatchExportFilename({ recipientName: 'Siti Aisyah' }, 999, 1200, 'png'), '1000_Siti_Aisyah.png');

  // 2. Auto-fit ukuran font nama panjang (tanpa memperkecil nama pendek)
  const shortFit = computeAutoFitFontSize({
    text: 'Budi Santoso',
    baseFontSize: 78,
    maxWidthPx: 1400,
    measureWidthFn: (sz) => 12 * sz * 0.55
  });
  assert.equal(shortFit.fitted, false);
  assert.equal(shortFit.fontSize, 78);

  const longName = 'Muhammad Abdurrahman Al-Farisy Ramadhan, S.Pd.I., M.Pd.';
  const longFit = computeAutoFitFontSize({
    text: longName,
    baseFontSize: 78,
    maxWidthPx: 1400,
    minFontSize: 24,
    minScale: 0.42,
    measureWidthFn: (sz) => longName.length * sz * 0.55
  });
  assert.equal(longFit.fitted, true);
  assert.ok(longFit.fontSize < 78 && longFit.fontSize >= 24, `Fitted fontSize tidak valid: ${longFit.fontSize}`);
  assert.ok(longFit.measuredWidth <= 1400, `Lebar hasil auto-fit masih melampaui batas: ${longFit.measuredWidth}`);

  // 3. Batch items, peserta nama terpanjang, rekap Excel/CSV, pesan WA, & bundling JSZip
  const items = buildCertificateBatchItems(cfg, SAMPLE_CERTIFICATE_ROWS, guessCertificateColumnMapping(Object.keys(SAMPLE_CERTIFICATE_ROWS[0])), {
    startSequence: 1,
    schoolProfile: smk,
    authorizeQr: true,
    date: new Date('2026-12-27')
  });
  assert.match(items[0].bodyText, /XI TKJ 1/);
  assert.match(items[0].bodyText, /SERT\.SMKITA/);

  const longest = findLongestBatchParticipantIndex(items);
  assert.equal(longest.index, 5);
  assert.match(longest.recipientName, /Muhammad Abdurrahman/);

  const recapRows = buildCertificateBatchRecapRows(cfg, items);
  assert.equal(recapRows.length, items.length);
  assert.equal(recapRows[0].Status_QR, 'SAH (Cap Legal Aktif)');
  assert.match(recapRows[0].Link_Verifikasi_QR, /\?v=.*SERT-/);
  assert.match(recapRows[0].Pesan_WhatsApp, /Ahmad Fauzi Ramadhan/);

  const waMsg = buildParticipantWhatsAppMessage(cfg, items[0]);
  assert.match(waMsg, /Link Verifikasi Keaslian/);

  const csvStr = buildCertificateBatchRecapCsv(cfg, items);
  assert.ok(csvStr.startsWith('\uFEFF'), 'CSV harus memiliki UTF-8 BOM agar rapi dibuka di Excel');
  assert.match(csvStr, /Nama_Peserta,Predikat_Peran/);
  assert.match(csvStr, /Ahmad Fauzi Ramadhan/);

  // Round-trip rekap Excel .xlsx
  const recapXlsx = await buildSampleXlsxBytes(recapRows, 'uint8array');
  const parsedRecap = await parseCertificateSpreadsheet(recapXlsx, 'rekap.xlsx');
  assert.equal(parsedRecap.rows.length, items.length);

  // Verifikasi arsip ZIP dengan JSZip dapat menampung file per peserta + rekap CSV
  const JSZip = await getJSZip();
  const zip = new JSZip();
  items.forEach((it, idx) => {
    zip.file(`Sertifikat_PDF/${buildBatchExportFilename(it, idx, items.length, 'pdf')}`, new Uint8Array([0x25, 0x50, 0x44, 0x46]));
  });
  zip.file('00_Rekap_Peserta_dan_QR.csv', csvStr);
  const zipBytes = await zip.generateAsync({ type: 'uint8array' });
  const reloaded = await JSZip.loadAsync(zipBytes);
  assert.ok(reloaded.file('00_Rekap_Peserta_dan_QR.csv'));
  assert.ok(reloaded.file('Sertifikat_PDF/001_Ahmad_Fauzi_Ramadhan.pdf'));
});

test('Paket B Proyek Portable (.json): serialize & parse proyek menjaga desain utuh dan mereset status QR', () => {
  const smk = getDefaultSchoolProfileForUnit('smk');
  const cfg = { ...createDefaultCertificateConfig(smk, 7), showQr: true, title: 'PIAGAM JUARA OLIMPIADE' };
  const jsonStr = serializeCertProjectPayload({
    name: 'Olimpiade Sains 2026',
    templateId: cfg.templateId,
    config: cfg
  });
  const parsed = parseCertProjectPayload(jsonStr);
  assert.equal(parsed.name, 'Olimpiade Sains 2026');
  assert.equal(parsed.config.title, 'PIAGAM JUARA OLIMPIADE');
  assert.equal(parsed.config.showQr, false, 'Proyek yang diimpor tidak boleh membawa flag QR kadaluarsa');
  assert.ok(parsed.id.startsWith('proj-'));
  assert.throws(() => parseCertProjectPayload('{"invalid":true}'), /tidak berisi konfigurasi/i);
});

test('Paket C Cetak & Akademik: Transkrip Halaman Belakang, PDF A5/Portrait 2-Sisi, & Audit Preflight Pra-Cetak', () => {
  const smk = getDefaultSchoolProfileForUnit('smk');
  const cfg = createDefaultCertificateConfig(smk, 15);
  assert.equal(cfg.orientation, 'landscape');
  assert.ok(cfg.backPage && Array.isArray(cfg.backPage.rows) && cfg.backPage.rows.length >= 3);

  // 1. Ringkasan otomatis Transkrip Nilai Halaman Belakang
  const bpSum = computeBackPageSummary([
    { materi: 'Tajwid & Makhraj', jp: '10', nilai: '92', predikat: 'A' },
    { materi: 'Tahfidz Juz 30', jp: '14.5', nilai: '96', predikat: 'A' }
  ]);
  assert.equal(bpSum.rowCount, 2);
  assert.equal(bpSum.totalJp, 24.5);
  assert.equal(bpSum.avgScore, 94);
  assert.match(bpSum.overallGrade, /^A /);

  // 2. PDF 2 halaman (Depan + Belakang) ukuran A5 Portrait
  const dummyJpeg = new Uint8Array([0xff, 0xd8, 0xff, 0xd9]);
  const pdfBytes = buildPdfFromJpegPages([
    { jpegBytes: dummyJpeg, widthPx: 874, heightPx: 1240, paperSize: 'a5', orientation: 'portrait' },
    { jpegBytes: dummyJpeg, widthPx: 874, heightPx: 1240, paperSize: 'a5', orientation: 'portrait' }
  ], 'uint8array');
  const pdfTxt = new TextDecoder('latin1').decode(pdfBytes);
  assert.match(pdfTxt, /\/Count 2/);
  assert.match(pdfTxt, /419\.53 595\.28/);

  // 3. Audit Preflight Pra-Cetak: mendeteksi placeholder, margin overflow, gambar buram, & halaman belakang kosong
  const badCfg = {
    ...cfg,
    recipientName: '[Nama Peserta]',
    showQr: false,
    backPage: { ...createDefaultBackPageConfig(), enabled: true, rows: [] },
    customImages: [{ id: 'img1', label: 'Logo Buram', visible: true, naturalWidth: 100, naturalHeight: 100, wPx: 300, hPx: 300 }]
  };
  const badHits = [{ id: 'title', x: 5, y: 10, w: 500, h: 60 }]; // keluar safe margin
  const badRes = runCertificatePreflightChecks(badCfg, badHits, 1754, 1240);
  assert.equal(badRes.ok, false);
  const codes = new Set(badRes.issues.map(i => i.code));
  assert.ok(codes.has('unresolved_placeholder'));
  assert.ok(codes.has('safe_margin_overflow'));
  assert.ok(codes.has('low_res_image'));
  assert.ok(codes.has('empty_back_page'));
  assert.ok(codes.has('qr_not_authorized'));

  // Kondisi bersih siap cetak
  const cleanCfg = { ...cfg, showQr: true, recipientName: 'Ahmad Fauzi Ramadhan' };
  const cleanHits = [{ id: 'title', x: 300, y: 200, w: 800, h: 60 }];
  const cleanRes = runCertificatePreflightChecks(cleanCfg, cleanHits, 1754, 1240);
  assert.equal(cleanRes.ok, true);
  assert.equal(cleanRes.errorCount, 0);
  assert.equal(cleanRes.warnCount, 0);
});

test('1.800 template unik (tepat 200 per kategori desain + 1 Kustom = 1.801) termasuk Koleksi Pro Hangat tanpa pengulangan bentuk bingkai', () => {
  const designCategories = [
    'Pendidikan', 'Peringkat', 'Keagamaan', 'Seni & Budaya', 'Alam & Botani',
    'Penghargaan', 'Kompetisi', 'Pelatihan', 'Seminar'
  ];
  assert.equal(CERTIFICATE_TEMPLATES.length, 1801);
  assert.ok(CERTIFICATE_FRAME_STYLES.length >= 60, `Harus ada >= 60 gaya bingkai, saat ini ${CERTIFICATE_FRAME_STYLES.length}`);
  assert.ok(CERTIFICATE_BG_PATTERNS.length >= 24, `Harus ada >= 24 pola latar, saat ini ${CERTIFICATE_BG_PATTERNS.length}`);

  const countByCat = {};
  const proWarmByCat = {};
  const ids = new Set();
  const names = new Set();
  const shapeSigs = new Set();
  for (const t of CERTIFICATE_TEMPLATES) {
    countByCat[t.category] = (countByCat[t.category] || 0) + 1;
    if (t.edition === 'pro-warm') proWarmByCat[t.category] = (proWarmByCat[t.category] || 0) + 1;
    ids.add(t.id);
    names.add(t.name.toLowerCase());
    if (t.category !== 'Kustom') {
      assert.ok(t.shapeSignature, `Template ${t.id} harus memiliki shapeSignature`);
      shapeSigs.add(t.shapeSignature);
    }
  }

  for (const cat of designCategories) {
    assert.equal(countByCat[cat], 200, `Kategori ${cat} harus tepat 200 template, saat ini ${countByCat[cat]}`);
    assert.equal(proWarmByCat[cat], 100, `Kategori ${cat} harus memiliki tepat 100 Koleksi Pro Hangat, saat ini ${proWarmByCat[cat]}`);
  }
  assert.equal(countByCat.Kustom, 1);
  assert.equal(ids.size, 1801, 'Semua ID template harus unik');
  assert.equal(names.size, 1801, 'Semua nama template harus unik');
  assert.equal(shapeSigs.size, 1800, 'Semua 1.800 template desain wajib memiliki bentuk bingkai (shapeSignature) 100% unik tanpa pengulangan');
});

test('Mode AI Paste-to-Mail-Merge mem-parse daftar bernomor, TSV Excel, dan kalimat inline tanpa upload file', () => {
  // 1. Daftar bernomor ala WhatsApp + instruksi desain sekaligus
  const waPaste = `Buatkan sertifikat lomba tahfidz tema hijau emas dari 0 untuk peserta berikut:
1. Ahmad Fauzi Ramadhan - Juara 1 - XI TKJ 1
2. Siti Aisyah Putri (Juara 2)
3. Budi Santoso | Juara 3 | X RPL 2 | 421.4/003/SERT/2026`;
  const r1 = parsePastedParticipantsText(waPaste);
  assert.equal(r1.detected, true);
  assert.equal(r1.count, 3);
  assert.equal(r1.rows[0].Nama, 'Ahmad Fauzi Ramadhan');
  assert.equal(r1.rows[0].Predikat, 'Juara 1');
  assert.equal(r1.rows[0]['Kelas / Asal'], 'XI TKJ 1');
  assert.equal(r1.rows[1].Nama, 'Siti Aisyah Putri');
  assert.equal(r1.rows[1].Predikat, 'Juara 2');
  assert.equal(r1.rows[2]['Nomor Sertifikat'], '421.4/003/SERT/2026');
  assert.match(r1.promptWithoutList, /tahfidz/i);

  // 2. Copy-paste langsung dari Excel / Google Sheets (Tab-separated dengan header)
  const tsvPaste = `Nama\tPredikat\tKelas\nDewi Lestari\tPeserta Terbaik\tXII AKL 1\nHendra Wijaya\tPeserta Aktif\tXI TKJ 2`;
  const r2 = parsePastedParticipantsText(tsvPaste);
  assert.equal(r2.detected, true);
  assert.equal(r2.count, 2);
  assert.equal(r2.mapping.nameCol, 'Nama');
  assert.equal(r2.mapping.roleCol, 'Predikat');
  assert.equal(r2.mapping.extraCol, 'Kelas');
  assert.equal(r2.rows[1].Nama, 'Hendra Wijaya');

  // 3. Kalimat inline dalam satu baris
  const inlinePaste = 'Buatkan massal untuk Rina Putri (Juara 1), Dimas Pratama (Juara 2), dan Fajar Nugroho (Juara 3)';
  const r3 = parsePastedParticipantsText(inlinePaste);
  assert.equal(r3.detected, true);
  assert.equal(r3.count, 3);
  assert.equal(r3.rows[0].Nama, 'Rina Putri');
  assert.equal(r3.rows[2].Nama, 'Fajar Nugroho');
  assert.equal(r3.rows[2].Predikat, 'Juara 3');
});

test('Mode AI Copilot membuat sertifikat dari 0 dan melakukan edit bahasa santai + transkrip halaman belakang secara atomik', () => {
  const baseCfg = createDefaultCertificateConfig();

  // 1. Buat dari 0 + paste peserta sekaligus
  const scratchPrompt = `Buat dari 0 sertifikat lomba tahfidz nuansa hijau emas hangat portrait dengan gambar masjid dan piala untuk:
1. Ahmad Fauzi - Juara 1
2. Siti Aisyah - Juara 2`;
  const plan1 = planCertificateAiHeuristic(scratchPrompt, { config: baseCfg, selectedIds: [] });
  assert.equal(plan1.mode, 'mixed');
  assert.ok(plan1.scratchRecipe);
  assert.equal(plan1.scratchRecipe.orientation, 'portrait');
  assert.ok(plan1.batchData?.detected && plan1.batchData.count === 2);

  const applied1 = applyCertificateAiPlan(baseCfg, plan1);
  assert.equal(applied1.nextConfig.orientation, 'portrait');
  assert.equal(applied1.nextConfig.recipientName, 'Ahmad Fauzi');
  assert.equal(applied1.nextConfig.roleBadge, 'Juara 1');
  assert.ok(applied1.nextConfig.customImages.length >= 1, 'Harus otomatis memasang aset SVG masjid/piala');

  // 2. Edit bahasa awam (geser naik, perbesar, efek emas, aktifkan transkrip belakang)
  const prevY = applied1.nextConfig.elements.recipientName.yPct;
  const prevSize = applied1.nextConfig.elements.recipientName.fontSize;
  const editPrompt = 'Geser namanya naik dikit, gedein hurufnya, kasih efek emas, dan aktifkan halaman belakang materi Tajwid 8 JP nilai 95, Tahfidz 12 JP nilai 92';
  const plan2 = planCertificateAiHeuristic(editPrompt, { config: applied1.nextConfig, selectedIds: ['recipientName'] });
  assert.equal(plan2.mode, 'edit');
  const applied2 = applyCertificateAiPlan(applied1.nextConfig, plan2);
  assert.ok(applied2.nextConfig.elements.recipientName.yPct < prevY, 'Posisi Y nama harus bergeser ke atas');
  assert.ok(applied2.nextConfig.elements.recipientName.fontSize > prevSize, 'Ukuran font nama harus membesar');
  assert.equal(applied2.nextConfig.elements.recipientName.textEffect, 'gold-foil');
  assert.equal(applied2.nextConfig.backPage.enabled, true);
  assert.equal(applied2.nextConfig.backPage.rows.length, 2);
  assert.equal(applied2.nextConfig.backPage.rows[0].materi, 'Tajwid');

  // 3. Pencarian aset dengan sinonim awam
  const trophyHits = findMatchingAssetsForText('tambahin gambar piala emas dan pita', 2);
  assert.ok(trophyHits.length >= 2);
});
