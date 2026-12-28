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
  auditAndFixCertificateLayout,
  buildRankMedalSvgDataUrl,
  describeCanvasScene,
  detectSurgicalPromptScope,
  sanitizeSurgicalEditPlan,
  extractStructuredBriefSpecs,
  findBestTemplatesForPrompt,
  findMatchingAssetsForText,
  inspectRenderedHitBoxes,
  parsePastedParticipantsText,
  planCertificateAiHeuristic,
  sanitizeAndEncodeAiSvg,
  synthesizeBespokeSvgArt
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

test('Mode AI Benchmark: Brief lengkap Peringkat Akademik SMK IT AL-HAWARI (Orange-Putih Geometris + 3 Kelas / 9 Siswa) & Auto-Template Terbaik', () => {
  const benchmarkPrompt = `Buat desain dan sistem pembuatan **SERTIFIKAT PERINGKAT AKADEMIK SISWA** untuk sekolah **SMK IT AL-HAWARI**, mencakup 3 kelas:

1. X DPIB
2. X DKV
3. X ATPH

### 1. KONSEP DESAIN
Buat sertifikat dengan gaya modern, elegan, minimalis, dan profesional.

Tema warna:
- Orange sebagai warna utama.
- Putih sebagai warna dasar.
- Abu-abu muda sebagai warna pendukung.
- Sedikit aksen orange tua untuk memperkuat kesan premium.

Karakter desain:
- Bersih, tidak terlalu ramai.
- Memiliki ornamen geometris tipis berwarna orange.
- Tambahkan corak transparan yang artistik di bagian tengah sertifikat.
- Gunakan garis tepi atau frame elegan.
- Tambahkan elemen visual medali atau simbol penghargaan.
- Tipografi tegas, formal, dan mudah dibaca.

### 2. FORMAT SERTIFIKAT
Ukuran kertas A4 Landscape.
- Logo sekolah di bagian atas.
- Nama sekolah: SMK IT AL-HAWARI.
- Judul utama: SERTIFIKAT PENGHARGAAN.
- Subjudul: PERINGKAT PRESTASI AKADEMIK.
- Peringkat yang diperoleh dengan angka besar dan menonjol.
- Tahun pelajaran 2026/2027.

### 3. CONTOH DATA SISWA
**KELAS X DPIB**
- Peringkat 1: Ahmad Rizky Pratama
- Peringkat 2: Siti Nur Aisyah
- Peringkat 3: Muhammad Fajar Ramadhan

**KELAS X DKV**
- Peringkat 1: Nabila Putri Amelia
- Peringkat 2: Dimas Aditya Saputra
- Peringkat 3: Zahra Aulia Rahman

**KELAS X ATPH**
- Peringkat 1: Rafi Alfarizi
- Peringkat 2: Intan Permatasari
- Peringkat 3: Bagas Setiawan

### 4. KALIMAT PENGHARGAAN
"Atas prestasi dan pencapaian akademik yang telah diraih sebagai bentuk apresiasi atas semangat belajar, kedisiplinan, serta dedikasi dalam menuntut ilmu."`;

  // 1. Cek ekstraksi spesifikasi brief
  const specs = extractStructuredBriefSpecs(benchmarkPrompt);
  assert.equal(specs.schoolName, 'SMK IT AL-HAWARI');
  assert.equal(specs.explicitTitle, 'SERTIFIKAT PENGHARGAAN');
  assert.equal(specs.explicitSubtitle, 'PERINGKAT PRESTASI AKADEMIK');
  assert.equal(specs.academicYear, 'Tahun Pelajaran 2026/2027');
  assert.equal(specs.primaryColor?.hex, '#ea580c');
  assert.equal(specs.baseColor?.hex, '#ffffff');
  assert.equal(specs.darkAccentColor?.hex, '#9a3412');
  assert.match(specs.explicitBody, /semangat belajar, kedisiplinan, serta dedikasi/);

  // 2. Cek parsing tepat 9 siswa terkelompok per kelas (X DPIB, X DKV, X ATPH)
  const parsedBatch = parsePastedParticipantsText(benchmarkPrompt);
  assert.equal(parsedBatch.detected, true);
  assert.equal(parsedBatch.count, 9, `Harus tepat 9 siswa, ditemukan ${parsedBatch.count}`);
  assert.equal(parsedBatch.rows[0].Nama, 'Ahmad Rizky Pratama');
  assert.equal(parsedBatch.rows[0].Predikat, 'PERINGKAT 1');
  assert.equal(parsedBatch.rows[0]['Kelas / Asal'], 'Kelas X DPIB');
  assert.equal(parsedBatch.rows[3].Nama, 'Nabila Putri Amelia');
  assert.equal(parsedBatch.rows[3]['Kelas / Asal'], 'Kelas X DKV');
  assert.equal(parsedBatch.rows[8].Nama, 'Bagas Setiawan');
  assert.equal(parsedBatch.rows[8]['Kelas / Asal'], 'Kelas X ATPH');

  // 3. Cek komposisi desain & Mail Merge utuh pada kanvas
  const baseCfg = createDefaultCertificateConfig();
  const plan = planCertificateAiHeuristic(benchmarkPrompt, { config: baseCfg, selectedIds: [] });
  assert.equal(plan.mode, 'mixed');
  assert.equal(plan.batchData.count, 9);
  const applied = applyCertificateAiPlan(baseCfg, plan);
  assert.equal(applied.nextConfig.paperSize, 'A4');
  assert.equal(applied.nextConfig.orientation, 'landscape');
  assert.equal(applied.nextConfig.schoolNameText, 'SMK IT AL-HAWARI');
  assert.equal(applied.nextConfig.title, 'SERTIFIKAT PENGHARGAAN');
  assert.equal(applied.nextConfig.subtitle, 'PERINGKAT PRESTASI AKADEMIK');
  assert.equal(applied.nextConfig.accentColor, '#ea580c');
  assert.equal(applied.nextConfig.bgColor1, '#ffffff');
  assert.equal(applied.nextConfig.bgPattern, 'honeycomb-hex');
  assert.equal(applied.nextConfig.bgPatternColor, '#ea580c');
  assert.equal(applied.nextConfig.frameStyle, 'modern-minimal');
  assert.match(applied.nextConfig.bodyText, /semangat belajar, kedisiplinan, serta dedikasi/);
  assert.ok(applied.nextConfig.customShapes.length >= 1, 'Harus menyusun elemen aksen vektor bersih');
  assert.ok(applied.nextConfig.customImages.length >= 3, 'Harus mensintesis grafis SVG kustom (watermark tengah, sudut geometris, medali serasi oranye)');
  assert.ok(applied.nextConfig.customImages.some(im => im.behindText === true && im.src.startsWith('data:image/svg+xml')), 'Watermark & sudut SVG AI harus di belakang teks (behindText: true)');
  assert.ok(applied.nextConfig.customTexts.some(ct => /\{\{\s*kelas\s*\}\}/.test(ct.text)), 'Harus menempatkan blok dinamis {{kelas}} bebas untuk Mail Merge');
  assert.ok(applied.presetName, 'AI harus menamai preset kustom ciptaannya sendiri');
  // Anti tabrak warna: tidak boleh ada aset navy/biru/hijau pada tema oranye-putih
  for (const img of applied.nextConfig.customImages) {
    assert.doesNotMatch(`${img.label} ${img.src}`, /navy|blue|biru|green|hijau|emerald/i, 'Aset harus harmonis dengan tema oranye-putih');
  }
  assert.equal(applied.nextConfig.elements.logoLeft.xPct, 50, 'Logo sekolah di posisi atas tengah sesuai brief');
  // Anti label undefined
  for (const note of applied.changesSummary) {
    assert.doesNotMatch(note, /undefined/i);
  }
  // Verifikasi ketat: urutan vertikal strictly increasing (nol tumpang tindih dari logo sampai NIP!)
  const el = applied.nextConfig.elements;
  const givenTo = applied.nextConfig.customTexts.find(ct => /diberikan/i.test(ct.text));
  assert.ok(givenTo, 'Harus ada teks pengantar "Diberikan dengan hormat kepada:" di atas nama siswa');
  const yOrder = [
    el.logoLeft.yPct,
    el.headerFoundation.yPct,
    el.headerSchool.yPct,
    el.headerAddress.yPct,
    el.title.yPct,
    el.subtitle.yPct,
    el.nomor.yPct,
    givenTo.yPct,
    el.recipientName.yPct,
    el.preRole.yPct,
    el.roleBadge.yPct,
    el.bodyText.yPct,
    el.sigDate.yPct,
    el.sigTitle.yPct,
    el.sigName.yPct,
    el.sigNip.yPct
  ];
  for (let i = 1; i < yOrder.length; i += 1) {
    assert.ok(yOrder[i] > yOrder[i - 1], `Elemen urutan ${i} (${yOrder[i]}%) harus di bawah elemen sebelumnya (${yOrder[i - 1]}%) tanpa tumpang tindih`);
  }
  assert.ok(el.sigNip.yPct <= 90.5, 'Area tanda tangan wajib berada di dalam area aman bingkai bawah');
  assert.ok(applied.recommendedTemplates.length === 3, 'Harus menyertakan 3 rekomendasi template terbaik');

  // Uji Collision Solver: paksa judul menimpa nama sekolah -> harus diperbaiki otomatis
  const brokenCfg = JSON.parse(JSON.stringify(applied.nextConfig));
  brokenCfg.elements.title.yPct = brokenCfg.elements.headerSchool.yPct;
  const fixRes = auditAndFixCertificateLayout(brokenCfg);
  assert.ok(fixRes.fixedCollisions >= 1, 'Collision solver harus mendeteksi & memperbaiki tabrakan');
  assert.ok(brokenCfg.elements.title.yPct > brokenCfg.elements.headerSchool.yPct + 2, 'Judul tidak boleh menimpa nama sekolah');

  // 4. Cek pembuatan 9 sertifikat individual siap cetak PDF
  const batchItems = buildCertificateBatchItems(applied.nextConfig, plan.batchData.rows, plan.batchData.mapping);
  assert.equal(batchItems.length, 9);
  assert.equal(batchItems[0].recipientName, 'Ahmad Rizky Pratama');
  assert.match(batchItems[0].extraInfo, /Kelas X DPIB/);
  assert.match(batchItems[0].extraInfo, /2026\/2027/);
  assert.equal(batchItems[8].recipientName, 'Bagas Setiawan');
  assert.match(batchItems[8].extraInfo, /Kelas X ATPH/);

  // 5. Cek perintah "pake template yang paling bagus" mencari dari 1.801 katalog
  const bestTpls = findBestTemplatesForPrompt('Pake template yang paling bagus untuk sertifikat tahfidz hijau emas mewah', 3);
  assert.equal(bestTpls.length, 3);
  assert.equal(bestTpls[0].category, 'Keagamaan');
  const tplPlan = planCertificateAiHeuristic('Pake template yang paling bagus untuk sertifikat tahfidz hijau emas mewah', { config: baseCfg });
  assert.equal(tplPlan.scratchRecipe.useMatchedTemplateDesign, true);
  assert.equal(tplPlan.recommendedTemplates.length, 3);

  // 6. Cek Sanitasi SVG AI, Sintesis SVG Kustom, Editorial Asimetris Bebas, & Pixel HitBox Inspector
  const dirtySvg = `<svg viewBox="0 0 100 100" onclick="alert(1)"><script>alert(1)</script><circle cx="50" cy="50" r="40" fill="#ea580c"/></svg>`;
  const cleanDataUrl = sanitizeAndEncodeAiSvg(dirtySvg);
  assert.ok(cleanDataUrl.startsWith('data:image/svg+xml;charset=utf-8,'));
  assert.doesNotMatch(decodeURIComponent(cleanDataUrl), /<script|onclick=/i);

  const bespoke = synthesizeBespokeSvgArt({ primaryColor: '#ea580c', darkAccent: '#9a3412' });
  assert.equal(bespoke.length, 4, 'Harus mensintesis watermark tengah + 2 sudut geometris + medali serasi oranye');
  assert.equal(bespoke[0].behindText, true);

  const asymPlan = planCertificateAiHeuristic('Buat desain bebas editorial asimetris rata kiri tanpa yayasan tanpa nomor tema toska untuk Sertifikat Bootcamp UI/UX', { config: baseCfg });
  const asymApplied = applyCertificateAiPlan(baseCfg, asymPlan);
  assert.equal(asymApplied.nextConfig.elements.headerFoundation.visible, false, 'AI bebas menyembunyikan Yayasan bila diminta');
  assert.equal(asymApplied.nextConfig.elements.nomor.visible, false, 'AI bebas menyembunyikan Nomor bila diminta');
  assert.equal(asymApplied.nextConfig.elements.title.align, 'left', 'AI bebas merancang layout rata kiri asimetris');

  const hitAudit = inspectRenderedHitBoxes([
    { id: 'headerSchool', x: 500, y: 200, w: 600, h: 40 },
    { id: 'title', x: 450, y: 215, w: 700, h: 60 }
  ], 1754, 1240, applied.nextConfig);
  assert.equal(hitAudit.collisions.length, 1, 'Pixel HitBox Inspector harus mendeteksi tabrakan nyata');
  const sceneDesc = describeCanvasScene(applied.nextConfig, []);
  assert.ok(sceneDesc.visibleElements.length >= 8);
});

test('Mode AI Regresi Ketat: Brief Marun-Oranye-Putih Premium Award + Gold Metallic + 9 Siswa Tanpa Bocor Teks Perintah', () => {
  const maroonBrief = `Lakukan desain ulang sertifikat penghargaan peringkat akademik siswa SMK IT AL-HAWARI dengan konsep PREMIUM SCHOOL AWARD CERTIFICATE.

Desain harus memiliki karakter elegan, megah, formal, dan berkelas seperti sertifikat penghargaan institusi pendidikan profesional.

### 1. KONSEP WARNA UTAMA
Gunakan hanya tiga warna utama untuk keseluruhan template:
- MERAH MARUN: sebagai warna dasar ornamen, aksen sudut, dan elemen dekoratif.
- ORANYE: sebagai warna transisi, garis pemisah, serta aksen geometris.
- PUTIH: sebagai warna dasar utama bidang sertifikat.

### 2. DESAIN BACKGROUND
Detail background:
- Dasar putih bersih dengan tekstur kertas premium yang sangat halus.
- Tambahkan ornamen watermark geometris transparan pada bagian tengah.

### 3. BINGKAI SERTIFIKAT
Ketentuan bingkai:
- Gunakan kombinasi merah marun, oranye, dan putih.
- Buat bingkai berlapis (double atau triple border).
- Berikan detail garis lengkung dan aksen dekoratif di sisi kiri dan kanan.

### 4. TIPOGRAFI DAN NAMA JUARA
Terapkan:
- Nama siswa menggunakan efek GOLD METALLIC.
- Gunakan tipografi serif elegan atau font premium yang mudah dibaca.

Judul:
SERTIFIKAT PENGHARGAAN

Subjudul:
PRESTASI PERINGKAT AKADEMIK SISWA

### 5. DESAIN PERINGKAT
- PERINGKAT 1: simbol medali emas.
- PERINGKAT 2: simbol medali perak.
- PERINGKAT 3: simbol medali perunggu.

### 6. FORMAT SERTIFIKAT
- Ukuran A4 Landscape.
- Logo sekolah di bagian atas.
- Nama sekolah: SMK IT AL-HAWARI.
- Tahun pelajaran 2026/2027.

### 7. DATA CONTOH SISWA

Kelas X DPIB:
1. Ahmad Rizky Pratama
2. Siti Nur Aisyah
3. Muhammad Fajar Ramadhan

Kelas X DKV:
1. Nabila Putri Amelia
2. Dimas Aditya Saputra
3. Zahra Aulia Rahman

Kelas X ATPH:
1. Rafi Alfarizi
2. Intan Permatasari
3. Bagas Setiawan

Setiap nama sesuai dengan urutan peringkat 1, 2, dan 3 pada masing-masing kelas.

### 8. KETENTUAN HASIL AKHIR
- Buat 9 sertifikat individual.

PRIORITAS UTAMA:
Bingkai merah-oranye-putih yang mewah, background artistik transparan, dan nama juara dengan efek emas metallic yang menonjol.`;

  // 1. Parser wajib HANYA menangkap 9 siswa nyata (NOL teks instruksi seperti "Desain harus memiliki...")
  const parsed = parsePastedParticipantsText(maroonBrief);
  assert.equal(parsed.detected, true);
  assert.equal(parsed.count, 9, `Harus tepat 9 siswa, bukan ${parsed.count}`);
  assert.equal(parsed.rows[0].Nama, 'Ahmad Rizky Pratama');
  assert.equal(parsed.rows[0].Predikat, 'PERINGKAT 1');
  assert.equal(parsed.rows[0]['Kelas / Asal'], 'Kelas X DPIB');
  assert.equal(parsed.rows[1].Predikat, 'PERINGKAT 2');
  assert.equal(parsed.rows[2].Predikat, 'PERINGKAT 3');
  assert.equal(parsed.rows[8].Nama, 'Bagas Setiawan');
  assert.equal(parsed.rows[8]['Kelas / Asal'], 'Kelas X ATPH');
  for (const r of parsed.rows) {
    assert.doesNotMatch(r.Nama, /desain|background|bingkai|prioritas|terapkan|ketentuan/i);
  }

  // 2. Ekstraksi judul/subjudul multiline & 3 warna & Gold Metallic
  const specs = extractStructuredBriefSpecs(maroonBrief);
  assert.equal(specs.explicitTitle, 'SERTIFIKAT PENGHARGAAN');
  assert.equal(specs.explicitSubtitle, 'PRESTASI PERINGKAT AKADEMIK SISWA');
  assert.equal(specs.primaryColor?.hex, '#881337');
  assert.equal(specs.secondaryAccentColor?.hex, '#ea580c');
  assert.equal(specs.baseColor?.hex, '#ffffff');
  assert.equal(specs.wantsGoldMetallicName, true);
  assert.equal(specs.wantsDynamicRankMedal, true);

  // 3. Terapkan rencana (bahkan bila config sebelumnya sempat berisi halusinasi Sukabumi/Ahmad Zaelani!)
  const dirtyPrevCfg = { ...createDefaultCertificateConfig(), signerName: 'Ustadz H. Ahmad Zaelani', eventDatePlace: 'Sukabumi, 15 Juni 2027' };
  const realSchool = { schoolName: 'SMK IT Al-Hawari', city: 'Garut', principalName: 'Dian Nurhamdani, S.Pd.', principalTitle: 'Kepala Sekolah', principalNip: '-' };
  const plan = planCertificateAiHeuristic(maroonBrief, { config: dirtyPrevCfg, schoolProfile: realSchool });
  const applied = applyCertificateAiPlan(dirtyPrevCfg, plan, realSchool);

  assert.equal(applied.nextConfig.accentColor, '#881337');
  assert.equal(applied.nextConfig.secondaryColor, '#ea580c');
  assert.equal(applied.nextConfig.bgColor1, '#ffffff');
  assert.equal(applied.nextConfig.frameStyle, 'double-3d');
  assert.equal(applied.nextConfig.elements.recipientName.textEffect, 'gold-foil');
  assert.match(applied.nextConfig.elements.recipientName.fontFamily, /Playfair Display/);
  assert.equal(applied.nextConfig.signerName, 'Dian Nurhamdani, S.Pd.', 'Harus memulihkan nama kepala sekolah asli dari profil');
  assert.match(applied.nextConfig.eventDatePlace, /Garut/, 'Harus memakai kota asli sekolah, bukan halusinasi');
  assert.doesNotMatch(applied.nextConfig.bodyText, /desain harus|detail background|ketentuan bingkai|prioritas utama/i);
  assert.ok(applied.nextConfig.customImages.some(im => im.rankDynamicMedal === true), 'Harus memasang medali dinamis Emas/Perak/Perunggu');

  // 4. Medali SVG dinamis Emas/Perak/Perunggu menghasilkan 3 SVG valid berbeda
  const m1 = buildRankMedalSvgDataUrl({ tier: 'gold', rankNumber: '1' });
  const m2 = buildRankMedalSvgDataUrl({ tier: 'silver', rankNumber: '2' });
  const m3 = buildRankMedalSvgDataUrl({ tier: 'bronze', rankNumber: '3' });
  assert.notEqual(m1, m2);
  assert.notEqual(m2, m3);
});

test('Surgical Focus Mode: AI hanya mengubah bagian yang diminta & Chat AI tidak menampilkan daftar template', () => {
  const baseCfg = createDefaultCertificateConfig();
  baseCfg.accentColor = '#881337';
  baseCfg.secondaryColor = '#ea580c';
  baseCfg.bgColor1 = '#fffdf7';
  baseCfg.frameStyle = 'double-3d';
  baseCfg.title = 'SERTIFIKAT PENGHARGAAN';
  baseCfg.recipientName = 'Ahmad Rizky Pratama';
  const origNameY = baseCfg.elements.recipientName.yPct;
  const origTitleFont = baseCfg.elements.title.fontSize;

  // 1. Simulasikan respons LLM yang terlalu melebar saat pengguna HANYA minta ubah ukuran font nama
  const prompt = 'ubah ukuran font nama penerima jadi 72';
  const scope = detectSurgicalPromptScope(prompt, []);
  assert.equal(scope.asksSize, true);
  assert.equal(scope.asksBg, false);
  assert.equal(scope.asksFrame, false);
  assert.equal(scope.asksMove, false);
  assert.equal(scope.asksStyleOnly, true);

  const overEagerLlmPlan = {
    mode: 'scratch',
    source: 'llm',
    presetName: 'Preset Nyasar',
    scratchRecipe: { baseTemplateId: 'tpl-classic-gold' },
    recommendedTemplates: [{ id: 'tpl-1', name: 'Template Nyasar', category: 'Pendidikan' }],
    configPatch: {
      bgColor1: '#000000',
      frameStyle: 'batik-border',
      accentColor: '#123456',
      title: 'JUDUL NYASAR',
      recipientName: 'NAMA NYASAR'
    },
    elementOps: [
      { id: 'recipientName', fontSize: 72, yPct: 33, color: '#00ff00', fontFamily: "'Montserrat', sans-serif" },
      { id: 'title', fontSize: 99, color: '#ff0000' }
    ],
    customShapeAdds: [{ kind: 'rect', xPct: 50, yPct: 50, wPx: 100, hPx: 20 }],
    customSvgAdds: [{ label: 'Nyasar', src: 'data:image/svg+xml;utf8,<svg/>' }],
    assetAdds: [{ assetId: 'gold-ribbon', slot: 'ribbon' }],
    customTextAdds: [{ text: 'Teks Nyasar', xPct: 50, yPct: 80 }]
  };

  const cleanPlan = sanitizeSurgicalEditPlan(prompt, overEagerLlmPlan, { selectedIds: [], allowScratch: false });
  assert.equal(cleanPlan.mode, 'edit', 'Edit fokus tidak boleh dinaikkan ke scratch');
  assert.equal(cleanPlan.scratchRecipe, null);
  assert.equal(cleanPlan.needsVisualReview, false, 'Edit fokus tidak boleh memicu Pass-2 Vision overwrite');
  assert.equal(cleanPlan.recommendedTemplates.length, 0);
  assert.equal(cleanPlan.configPatch, null, 'Background, frame, warna tema & judul harus diblokir');
  assert.equal(cleanPlan.elementOps.length, 1, 'Hanya recipientName yang boleh disentuh');
  assert.deepEqual(cleanPlan.elementOps[0], { id: 'recipientName', fontSize: 72 }, 'Hanya fontSize yang boleh diubah (posisi/warna/font tidak boleh ikut berubah)');
  assert.equal(cleanPlan.customShapeAdds.length, 0);
  assert.equal(cleanPlan.customSvgAdds.length, 0);
  assert.equal(cleanPlan.assetAdds.length, 0);
  assert.equal(cleanPlan.customTextAdds.length, 0);

  const applied = applyCertificateAiPlan(baseCfg, cleanPlan);
  assert.equal(applied.nextConfig.elements.recipientName.fontSize, 72);
  assert.equal(applied.nextConfig.elements.recipientName.yPct, origNameY, 'Posisi Y nama harus tetap sama');
  assert.equal(applied.nextConfig.elements.title.fontSize, origTitleFont, 'Ukuran judul tidak boleh berubah');
  assert.equal(applied.nextConfig.title, 'SERTIFIKAT PENGHARGAAN', 'Teks judul tidak boleh berubah');
  assert.equal(applied.nextConfig.bgColor1, '#fffdf7', 'Background tidak boleh berubah');
  assert.equal(applied.nextConfig.frameStyle, 'double-3d', 'Bingkai tidak boleh berubah');
  assert.equal(applied.nextConfig.accentColor, '#881337', 'Warna aksen tidak boleh berubah');

  // 2. Uji parser lokal untuk perintah ukuran font langsung
  const localSizePlan = planCertificateAiHeuristic('ubah ukuran font nama penerima jadi 72', { config: baseCfg, selectedIds: [] });
  assert.equal(localSizePlan.mode, 'edit');
  assert.equal(localSizePlan.needsVisualReview, false);
  assert.equal(localSizePlan.elementOps[0]?.id, 'recipientName');
  assert.equal(localSizePlan.elementOps[0]?.fontSize, 72);

  // 3. Uji perintah ubah teks fokus: hanya mengubah teks judul tanpa mengubah desain lainnya
  const textPrompt = 'ubah judul jadi PIAGAM PRESTASI AKADEMIK';
  const textPlan = sanitizeSurgicalEditPlan(textPrompt, {
    mode: 'edit',
    configPatch: { title: 'PIAGAM PRESTASI AKADEMIK', bgColor1: '#111111', frameStyle: 'none' },
    elementOps: [{ id: 'title', yPct: 10, fontSize: 80 }]
  }, { selectedIds: [], allowScratch: false });
  assert.deepEqual(textPlan.configPatch, { title: 'PIAGAM PRESTASI AKADEMIK' });
  assert.equal(textPlan.elementOps.length, 0);

  // 4. Pastikan panel Chat AI tidak lagi merender strip "Pilihan Template Terbaik"
  const viewSrc = fs.readFileSync(path.resolve(process.cwd(), 'js/ui/certificatesView.js'), 'utf8');
  assert.equal(viewSrc.includes('Pilihan Template Terbaik (1.801 Katalog)'), false, 'Daftar template tidak boleh tampil di bubble chat AI');
  assert.equal(viewSrc.includes('cpro-ai-tpl-strip'), false, 'Markup cpro-ai-tpl-strip harus dihapus dari chat AI');
  assert.equal(viewSrc.includes('if (didMutateDesign && plan.needsVisualReview)'), true, 'Pass-2 visual review wajib digerbang oleh plan.needsVisualReview');
});
