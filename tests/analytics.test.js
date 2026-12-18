import test from 'node:test';
import assert from 'node:assert/strict';

import {
  computeCorrespondenceAnalytics,
  buildRecapReportDocModel,
  buildRecapSpreadsheetCsv,
  buildPrintableRecapHtml,
  inferRecordUnit,
  formatDurationCompact
} from '../js/letters/analytics.js';
import { validateDocument } from '../js/model/schema.js';

const SAMPLE_OUTGOING = [
  {
    id: 'out-1',
    sequenceNumber: 1,
    typeCode: 'UND',
    nomorSurat: '005/001/UND.SMKITA/XI/2026',
    title: 'Undangan Rapat Wali Murid',
    perihal: 'Pembagian Rapor',
    recipientName: 'Orang Tua Siswa',
    tanggalSurat: 'Garut, 10 November 2026',
    signerRole: 'kepala_sekolah',
    verificationStatus: 'sah',
    isVerifiedSah: true,
    cloudSynced: true,
    unitId: 'smk',
    accRequestedAt: '2026-11-10T01:00:00.000Z',
    authorizedAt: '2026-11-10T03:00:00.000Z'
  },
  {
    id: 'out-2',
    sequenceNumber: 2,
    typeCode: 'PIP',
    nomorSurat: '421.2/002/PIP.SMPITA/XI/2026',
    title: 'Surat Keterangan PIP',
    perihal: 'Aktivasi PIP',
    recipientName: 'Siti Aisyah',
    tanggalSurat: 'Garut, 12 November 2026',
    signerRole: 'tata_usaha',
    verificationStatus: 'pending_acc',
    accStatus: 'pending',
    isVerifiedSah: false,
    unitId: 'smp',
    accRequestedAt: '2026-12-18T00:00:00.000Z'
  },
  {
    id: 'out-3',
    sequenceNumber: 3,
    typeCode: 'KET',
    nomorSurat: '421.3/003/KET.SMKITA/XII/2026',
    title: 'Keterangan Siswa Aktif',
    perihal: 'Administrasi Beasiswa',
    recipientName: 'Budi Santoso',
    tanggalSurat: 'Garut, 5 Desember 2026',
    signerRole: 'kepsek_dan_tu',
    verificationStatus: 'rejected',
    accStatus: 'rejected',
    isVerifiedSah: false,
    unitId: 'smk'
  }
];

const SAMPLE_INCOMING = [
  {
    id: 'in-1',
    kodeSurat: 'SM-001/XI/2026',
    nomorSuratAsli: '420/12/DISDIK/2026',
    namaSurat: 'Edaran Persiapan ASAS',
    pengirim: 'Dinas Pendidikan Garut',
    kategori: 'Surat Edaran',
    tanggalSurat: '2026-11-08',
    driveFileId: 'drv-1'
  },
  {
    id: 'in-2',
    kodeSurat: 'SM-002/XII/2026',
    nomorSuratAsli: '005/99/SMPITA/2026',
    namaSurat: 'Undangan Koordinasi SMP',
    pengirim: 'Komite SMP IT Al-Hawari',
    kategori: 'Undangan',
    tanggalSurat: '2026-12-03',
    unitId: 'smp'
  }
];

test('inferRecordUnit dan formatDurationCompact menangani berbagai format input', () => {
  assert.equal(inferRecordUnit({ unitId: 'smp' }), 'smp');
  assert.equal(inferRecordUnit({ nomorSurat: '421.2/001/KET.SMPITA/XII/2026' }), 'smp');
  assert.equal(inferRecordUnit({ nomorSurat: '421.3/001/KET.SMKITA/XII/2026' }), 'smk');
  assert.equal(formatDurationCompact(30 * 60000), '30 mnt');
  assert.equal(formatDurationCompact(2 * 3600 * 1000), '2 jam');
  assert.equal(formatDurationCompact(36 * 3600 * 1000), '1.5 hari');
});

test('computeCorrespondenceAnalytics menghitung KPI, SLA ACC, dan tren bulanan dengan akurat', () => {
  const analytics = computeCorrespondenceAnalytics({
    outgoingLetters: SAMPLE_OUTGOING,
    incomingLetters: SAMPLE_INCOMING,
    vaultTemplates: [
      { id: 'v1', unitId: 'smk', isLockedMaster: true },
      { id: 'v2', unitId: 'smp', isLockedMaster: false }
    ],
    generalDocs: [
      { id: 'g1', fileKind: 'pdf', fileSizeBytes: 1024 * 1024, driveFileId: 'drv-g1' },
      { id: 'g2', fileKind: 'image', fileSizeBytes: 512 * 1024 }
    ],
    year: '2026',
    unitFilter: 'all',
    now: new Date('2026-12-19T00:00:00.000Z')
  });

  assert.equal(analytics.kpi.totalOutgoing, 3);
  assert.equal(analytics.kpi.sahCount, 1);
  assert.equal(analytics.kpi.pendingAccCount, 1);
  assert.equal(analytics.kpi.rejectedCount, 1);
  assert.equal(analytics.kpi.totalIncoming, 2);
  assert.equal(analytics.kpi.driveSyncedIncomingCount, 1);
  assert.equal(analytics.kpi.totalVaultTemplates, 2);
  assert.equal(analytics.kpi.lockedMasterCount, 1);
  assert.equal(analytics.kpi.totalGeneralDocs, 2);
  assert.equal(analytics.sla.avgAccLabel, '2 jam');
  assert.equal(analytics.sla.approveRatePct, 50);
  assert.equal(analytics.sla.pendingBottlenecks.length, 1);
  assert.equal(analytics.sla.pendingBottlenecks[0].waitLabel, '1 hari');
  assert.equal(analytics.monthlySeries[10].outgoing, 2); // November
  assert.equal(analytics.monthlySeries[10].incoming, 1);
  assert.equal(analytics.monthlySeries[11].outgoing, 1); // Desember
  assert.equal(analytics.byUnit.smkOutgoing, 2);
  assert.equal(analytics.byUnit.smpOutgoing, 1);
});

test('computeCorrespondenceAnalytics filter bulan dan unit memfilter KPI tepat', () => {
  const onlySmpNov = computeCorrespondenceAnalytics({
    outgoingLetters: SAMPLE_OUTGOING,
    incomingLetters: SAMPLE_INCOMING,
    unitFilter: 'smp',
    month: '11',
    year: '2026',
    now: new Date('2026-12-19T00:00:00.000Z')
  });
  assert.equal(onlySmpNov.kpi.totalOutgoing, 1);
  assert.equal(onlySmpNov.byTypeCode[0].code, 'PIP');
});

test('buildRecapReportDocModel menghasilkan Document Model valid sesuai schema Word Pro', () => {
  const analytics = computeCorrespondenceAnalytics({
    outgoingLetters: SAMPLE_OUTGOING,
    incomingLetters: SAMPLE_INCOMING,
    year: '2026'
  });
  const docModel = buildRecapReportDocModel(analytics, {
    schoolProfile: {
      unitId: 'smk',
      schoolName: 'SMK IT Al-Hawari',
      city: 'Garut',
      principalTitle: 'Kepala Sekolah',
      principalName: 'Dian Nurhamdani, S.Pd.'
    },
    aiNarrative: 'Aktivitas persuratan berjalan tertib sepanjang triwulan IV 2026.'
  });

  const validation = validateDocument(docModel);
  assert.equal(validation.valid, true, `Schema errors: ${validation.errors.join('; ')}`);
  assert.ok(docModel.blocks.some(b => b.type === 'table' && b.id === 'tab_bulanan_rekap'));
  assert.ok(docModel.blocks.some(b => b.type === 'letterSignature'));
});

test('buildRecapSpreadsheetCsv & buildPrintableRecapHtml aman dan terformat rapi', () => {
  const analytics = computeCorrespondenceAnalytics({
    outgoingLetters: SAMPLE_OUTGOING,
    incomingLetters: [
      ...SAMPLE_INCOMING,
      {
        id: 'in-xss',
        kodeSurat: 'SM-003/XII/2026',
        namaSurat: '<script>alert(1)</script>',
        pengirim: 'Penguji',
        tanggalSurat: '2026-12-10'
      }
    ],
    year: '2026'
  });

  const csv = buildRecapSpreadsheetCsv(analytics, { schoolName: 'SMK IT Al-Hawari' });
  assert.ok(csv.startsWith('\uFEFF'));
  assert.match(csv, /Undangan Rapat Wali Murid/);
  assert.match(csv, /RINGKASAN INDIKATOR KINERJA/);

  const html = buildPrintableRecapHtml(analytics, {
    schoolProfile: { schoolName: 'SMK IT Al-Hawari' },
    aiNarrative: 'Catatan evaluasi <aman> & terukur.'
  });
  assert.ok(!html.includes('<script>alert(1)</script>'));
  assert.ok(html.includes('&lt;script&gt;alert(1)&lt;/script&gt;'));
  assert.ok(html.includes('LAPORAN REKAPITULASI'));
});
