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
  buildCertificateBatchItems,
  buildCertificateVerificationRecord,
  buildConfigFromTemplate,
  buildHeuristicCertificateCopy,
  createDefaultCertificateConfig,
  createDefaultCertificateElements,
  formatCertificateNomor,
  getCertificateTemplateById,
  guessCertificateColumnMapping,
  parseCertificateSpreadsheet
} from '../js/letters/certificates.js';
import { buildSampleXlsxBytes } from '../js/letters/mailMerge.js';
import { getDefaultSchoolProfileForUnit } from '../js/letters/schoolProfile.js';
import { handleVerifyRequest } from '../netlify/functions/verify-letter.mjs';

test('createDefaultCertificateConfig, 37 template premium, 11 font sertifikat & formatCertificateNomor resmi', () => {
  const smk = getDefaultSchoolProfileForUnit('smk');
  const smp = getDefaultSchoolProfileForUnit('smp');

  const cfgSmk = createDefaultCertificateConfig(smk, 12);
  assert.equal(cfgSmk.unitId, 'smk');
  assert.equal(cfgSmk.showQr, false, 'Barcode Cap Legal tidak boleh muncul default sebelum disahkan');
  assert.match(cfgSmk.nomorSertifikat, /SERT\.SMKITA/);
  assert.ok(CERTIFICATE_TEMPLATES.length >= 36, `Harus ada >= 36 template premium, saat ini ${CERTIFICATE_TEMPLATES.length}`);
  assert.ok(CERTIFICATE_FONTS.length >= 10);

  // Pastikan ID unik & semua kategori penting tersedia
  const uniqueIds = new Set(CERTIFICATE_TEMPLATES.map(t => t.id));
  assert.equal(uniqueIds.size, CERTIFICATE_TEMPLATES.length, 'Semua ID template harus unik');
  for (const cat of ['Pendidikan', 'Peringkat', 'Keagamaan', 'Penghargaan', 'Kompetisi', 'Pelatihan', 'Seminar', 'Kustom']) {
    assert.ok(CERTIFICATE_CATEGORIES.includes(cat), `Kategori ${cat} harus ada`);
    assert.ok(CERTIFICATE_TEMPLATES.some(t => t.category === cat), `Minimal 1 template pada kategori ${cat}`);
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
  assert.ok(els.qrBlock.xPct - els.signatureBlock.xPct >= 20, 'QR Cap Legal tidak boleh menumpuk blok TTD');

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

test('20 aset vektor SVG sertifikat tersedia di img/cert-assets & katalog preset background lengkap', () => {
  assert.ok(CERTIFICATE_ASSET_LIBRARY.length >= 20);
  assert.ok(CERTIFICATE_BG_PRESETS.length >= 8);
  assert.ok(CERTIFICATE_BG_PATTERNS.length >= 7);
  assert.ok(CERTIFICATE_FRAME_STYLES.length >= 18);
  assert.ok(CERTIFICATE_FRAME_FINISHES.length >= 14);
  assert.ok(CERTIFICATE_FRAME_TEXTURES.length >= 12);
  assert.ok(CERTIFICATE_FRAME_PRESETS.length >= 30);
  for (const asset of CERTIFICATE_ASSET_LIBRARY) {
    const fullPath = path.resolve(asset.src);
    assert.ok(fs.existsSync(fullPath), `Aset tidak ditemukan: ${asset.src}`);
    const content = fs.readFileSync(fullPath, 'utf8');
    assert.ok(content.includes('<svg') && content.includes('</svg>'), `SVG tidak valid: ${asset.src}`);
  }
});
