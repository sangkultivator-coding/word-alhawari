/**
 * js/letters/analytics.js - Mesin Statistik, Analitik Persuratan & Pembuat Laporan Rekapitulasi Otomatis
 * Fungsi murni tanpa dependensi DOM agar akurat di browser maupun unit test Node.
 */

import {
  AGENDA_MONTH_LABELS,
  collectAvailableAgendaYears,
  extractDateYearMonth,
  filterLettersByPeriod,
  formatPeriodLabel
} from './agenda.js';
import { formatGeneralDocSize } from './generalDocs.js';
import { LETTER_TYPE_CODES, detectLetterTypeCode } from './numbering.js';

const SHORT_MONTH_LABELS = Object.freeze([
  'Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun',
  'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des'
]);

/**
 * Mengidentifikasi unit sekolah ('smp' | 'smk') secara konsisten dari entri surat/template.
 */
export function inferRecordUnit(item = {}) {
  if (!item || typeof item !== 'object') return 'smk';
  const explicit = String(item.unitId || item.schoolProfile?.unitId || '').trim().toLowerCase();
  if (explicit === 'smp' || explicit === 'smk') return explicit;

  const combinedText = [
    item.schoolProfile?.schoolName || '',
    item.nomorSurat || '',
    item.kodeSurat || '',
    item.title || '',
    item.namaSurat || '',
    item.perihal || ''
  ].join(' ');

  if (/\bsmp(?:it|ita)?\b/i.test(combinedText) && !/\bsmk(?:it|ita)?\b/i.test(combinedText)) {
    return 'smp';
  }
  if (/\.smp/i.test(combinedText)) return 'smp';
  return 'smk';
}

function getOutgoingEffectiveDateValue(item = {}) {
  return item.tanggalSurat || item.authorizedAt || item.recordedAt || item.createdAt || '';
}

function getIncomingEffectiveDateValue(item = {}) {
  return item.tanggalSurat || item.receivedAt || item.recordedAt || item.createdAt || '';
}

function parseTimestampMs(raw) {
  if (!raw) return NaN;
  const t = Date.parse(String(raw));
  return Number.isFinite(t) ? t : NaN;
}

export function formatDurationCompact(ms = 0) {
  const safeMs = Math.max(0, Number(ms) || 0);
  if (safeMs <= 0) return '-';
  const totalMinutes = Math.round(safeMs / 60000);
  if (totalMinutes < 60) return `${Math.max(1, totalMinutes)} mnt`;
  const totalHours = totalMinutes / 60;
  if (totalHours < 24) return `${totalHours.toFixed(1).replace(/\.0$/, '')} jam`;
  const days = totalHours / 24;
  return `${days.toFixed(1).replace(/\.0$/, '')} hari`;
}

function getOutgoingStatusKind(item = {}) {
  if (!item || typeof item !== 'object') return 'unverified';
  if (item.verificationStatus === 'revoked') return 'revoked';
  if (item.verificationStatus === 'pending_acc' || item.accStatus === 'pending') return 'pending_acc';
  if (item.verificationStatus === 'rejected' || item.accStatus === 'rejected') return 'rejected';
  if (item.isVerifiedSah || item.verificationStatus === 'sah' || item.accStatus === 'approved') return 'sah';
  return 'unverified';
}

function getStatusLabelId(statusKind = '') {
  switch (statusKind) {
    case 'sah': return 'Sah (QR Aktif)';
    case 'pending_acc': return 'Menunggu ACC';
    case 'rejected': return 'Ditolak / Revisi';
    case 'revoked': return 'Dicabut';
    default: return 'Belum QR';
  }
}

function cleanCsvCell(val) {
  if (val === null || val === undefined) return '""';
  return `"${String(val).replace(/"/g, '""')}"`;
}

function escapeHtml(str = '') {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/**
 * Menghitung statistik lengkap, analitik tren bulanan, performa SLA ACC,
 * distribusi jenis surat, unit sekolah, kategori surat masuk, & insight otomatis.
 */
export function computeCorrespondenceAnalytics({
  outgoingLetters = [],
  incomingLetters = [],
  vaultTemplates = [],
  generalDocs = [],
  month = 'all',
  year = 'all',
  unitFilter = 'all',
  now = new Date()
} = {}) {
  const safeOutgoing = Array.isArray(outgoingLetters) ? outgoingLetters.filter(Boolean) : [];
  const safeIncoming = Array.isArray(incomingLetters) ? incomingLetters.filter(Boolean) : [];
  const safeVault = Array.isArray(vaultTemplates) ? vaultTemplates.filter(Boolean) : [];
  const safeGeneral = Array.isArray(generalDocs) ? generalDocs.filter(Boolean) : [];

  const normalizedUnit = ['smp', 'smk'].includes(String(unitFilter || '').toLowerCase())
    ? String(unitFilter).toLowerCase()
    : 'all';
  const normalizedYear = String(year || 'all').trim() || 'all';
  const normalizedMonth = month && month !== 'all'
    ? String(Number(month)).padStart(2, '0')
    : 'all';

  const unitOutgoing = normalizedUnit === 'all'
    ? safeOutgoing
    : safeOutgoing.filter(item => inferRecordUnit(item) === normalizedUnit);
  const unitIncoming = normalizedUnit === 'all'
    ? safeIncoming
    : safeIncoming.filter(item => {
        if (!item.unitId && !/\b(smp|smk)\b/i.test(`${item.namaSurat || ''} ${item.pengirim || ''}`)) {
          return true;
        }
        return inferRecordUnit(item) === normalizedUnit;
      });
  const unitVault = normalizedUnit === 'all'
    ? safeVault
    : safeVault.filter(item => inferRecordUnit(item) === normalizedUnit);

  const availableYears = collectAvailableAgendaYears(
    [...unitOutgoing, ...unitIncoming],
    (item) => item.tanggalSurat || item.authorizedAt || item.receivedAt || item.recordedAt || item.createdAt
  );
  const chartYear = normalizedYear !== 'all'
    ? normalizedYear
    : (availableYears[0] || String(now.getFullYear()));

  const filteredOutgoing = filterLettersByPeriod(unitOutgoing, {
    month: normalizedMonth,
    year: normalizedYear,
    getDateValue: getOutgoingEffectiveDateValue
  });
  const filteredIncoming = filterLettersByPeriod(unitIncoming, {
    month: normalizedMonth,
    year: normalizedYear,
    getDateValue: getIncomingEffectiveDateValue
  });

  // 1. KPI & Status Surat Keluar
  let sahCount = 0;
  let pendingAccCount = 0;
  let rejectedCount = 0;
  let revokedCount = 0;
  let unverifiedCount = 0;
  let driveSyncedOutgoingCount = 0;
  let mailMergeCount = 0;

  const accDurationsMs = [];
  const pendingBottlenecks = [];
  const typeCountMap = new Map();
  const signerCountMap = new Map([
    ['kepala_sekolah', 0],
    ['tata_usaha', 0],
    ['kepsek_dan_tu', 0]
  ]);
  const recipientCountMap = new Map();

  let smpOutgoing = 0;
  let smkOutgoing = 0;

  for (const item of filteredOutgoing) {
    const statusKind = getOutgoingStatusKind(item);
    if (statusKind === 'sah') sahCount += 1;
    else if (statusKind === 'pending_acc') pendingAccCount += 1;
    else if (statusKind === 'rejected') rejectedCount += 1;
    else if (statusKind === 'revoked') revokedCount += 1;
    else unverifiedCount += 1;

    if (item.driveSynced || item.driveDocxFileId || item.driveDocxUrl || item.cloudSynced || item.driveFileId || item.driveUrl) {
      driveSyncedOutgoingCount += 1;
    }
    if (item.isCombinedMailMerge || item.sourceMode === 'mail_merge') mailMergeCount += 1;

    const unit = inferRecordUnit(item);
    if (unit === 'smp') smpOutgoing += 1;
    else smkOutgoing += 1;

    const code = String(
      item.typeCode || detectLetterTypeCode(`${item.title || ''} ${item.perihal || ''} ${item.nomorSurat || ''}`) || 'TU'
    ).toUpperCase();
    const typeStat = typeCountMap.get(code) || {
      code,
      label: LETTER_TYPE_CODES[code]?.label || `Surat ${code}`,
      group: LETTER_TYPE_CODES[code]?.group || 'Lainnya',
      count: 0,
      sahCount: 0,
      smpCount: 0,
      smkCount: 0
    };
    typeStat.count += 1;
    if (statusKind === 'sah') typeStat.sahCount += 1;
    if (unit === 'smp') typeStat.smpCount += 1;
    else typeStat.smkCount += 1;
    typeCountMap.set(code, typeStat);

    const roleKey = ['kepala_sekolah', 'tata_usaha', 'kepsek_dan_tu'].includes(item.signerRole)
      ? item.signerRole
      : 'kepala_sekolah';
    signerCountMap.set(roleKey, (signerCountMap.get(roleKey) || 0) + 1);

    const recName = String(item.recipientName || '').trim();
    if (recName && recName !== '-') {
      recipientCountMap.set(recName, (recipientCountMap.get(recName) || 0) + 1);
    }

    // SLA ACC (durasi pengajuan -> pengesahan)
    const startMs = parseTimestampMs(item.accRequestedAt || item.recordedAt || item.createdAt);
    const endMs = parseTimestampMs(item.approvedAt || item.authorizedAt);
    if (statusKind === 'sah' && Number.isFinite(startMs) && Number.isFinite(endMs) && endMs >= startMs) {
      accDurationsMs.push(endMs - startMs);
    }
    if (statusKind === 'pending_acc') {
      const refStart = Number.isFinite(startMs) ? startMs : now.getTime();
      const waitMs = Math.max(0, now.getTime() - refStart);
      pendingBottlenecks.push({
        id: item.id,
        nomorSurat: item.nomorSurat || '-',
        title: item.title || 'Surat Dinas',
        recipientName: item.recipientName || '-',
        requestedAt: item.accRequestedAt || item.recordedAt || '',
        waitMs,
        waitLabel: formatDurationCompact(waitMs),
        unitId: unit
      });
    }
  }

  pendingBottlenecks.sort((a, b) => b.waitMs - a.waitMs);

  const avgAccMs = accDurationsMs.length > 0
    ? accDurationsMs.reduce((s, v) => s + v, 0) / accDurationsMs.length
    : 0;
  const fastestAccMs = accDurationsMs.length > 0 ? Math.min(...accDurationsMs) : 0;
  const slowestAccMs = accDurationsMs.length > 0 ? Math.max(...accDurationsMs) : 0;
  const reviewedTotal = sahCount + rejectedCount;
  const approveRatePct = reviewedTotal > 0 ? Math.round((sahCount / reviewedTotal) * 100) : 100;

  // 2. KPI & Kategori Surat Masuk
  let driveSyncedIncomingCount = 0;
  const incomingCatMap = new Map();
  const senderCountMap = new Map();

  for (const item of filteredIncoming) {
    if (item.driveFileId || item.driveUrl || item.cloudSynced) driveSyncedIncomingCount += 1;
    const cat = String(item.kategori || 'Lainnya').trim() || 'Lainnya';
    incomingCatMap.set(cat, (incomingCatMap.get(cat) || 0) + 1);
    const sender = String(item.pengirim || '').trim();
    if (sender && sender !== '-') {
      senderCountMap.set(sender, (senderCountMap.get(sender) || 0) + 1);
    }
  }

  // 3. Tren 12 Bulan pada chartYear
  const monthlySeries = AGENDA_MONTH_LABELS.map((fullLabel, idx) => ({
    monthIndex: idx,
    monthNumber: String(idx + 1).padStart(2, '0'),
    label: SHORT_MONTH_LABELS[idx],
    fullLabel,
    outgoing: 0,
    incoming: 0,
    sah: 0,
    total: 0
  }));

  for (const item of unitOutgoing) {
    const ym = extractDateYearMonth(getOutgoingEffectiveDateValue(item))
      || extractDateYearMonth(item.recordedAt || item.createdAt);
    if (!ym || ym.year !== chartYear) continue;
    const idx = Number(ym.month) - 1;
    if (idx < 0 || idx > 11) continue;
    monthlySeries[idx].outgoing += 1;
    monthlySeries[idx].total += 1;
    if (getOutgoingStatusKind(item) === 'sah') monthlySeries[idx].sah += 1;
  }

  for (const item of unitIncoming) {
    const ym = extractDateYearMonth(getIncomingEffectiveDateValue(item))
      || extractDateYearMonth(item.recordedAt || item.createdAt);
    if (!ym || ym.year !== chartYear) continue;
    const idx = Number(ym.month) - 1;
    if (idx < 0 || idx > 11) continue;
    monthlySeries[idx].incoming += 1;
    monthlySeries[idx].total += 1;
  }

  const maxMonthlyValue = Math.max(
    1,
    ...monthlySeries.map(m => Math.max(m.outgoing, m.incoming))
  );
  const busiestMonth = [...monthlySeries].sort((a, b) => b.total - a.total)[0] || monthlySeries[0];

  // 4. Gudang Surat & Gudang File
  const lockedMasterCount = unitVault.filter(v => Boolean(v.isLockedMaster)).length;
  let totalGeneralBytes = 0;
  let driveSyncedGeneralCount = 0;
  const generalKindCounts = { document: 0, image: 0, media: 0, archive: 0 };

  for (const doc of safeGeneral) {
    totalGeneralBytes += Number(doc.fileSizeBytes) || 0;
    if (doc.driveFileId || doc.driveUrl || doc.cloudSynced) driveSyncedGeneralCount += 1;
    const k = doc.fileKind === 'image'
      ? 'image'
      : (doc.fileKind === 'video' || doc.fileKind === 'audio' ? 'media' : (doc.fileKind === 'archive' ? 'archive' : 'document'));
    generalKindCounts[k] += 1;
  }

  const totalOutgoing = filteredOutgoing.length;
  const totalIncoming = filteredIncoming.length;
  const byTypeCode = [...typeCountMap.values()]
    .sort((a, b) => b.count - a.count)
    .map(entry => ({
      ...entry,
      pct: totalOutgoing > 0 ? Math.round((entry.count / totalOutgoing) * 100) : 0
    }));

  const incomingByCategory = [...incomingCatMap.entries()]
    .map(([category, count]) => ({
      category,
      count,
      pct: totalIncoming > 0 ? Math.round((count / totalIncoming) * 100) : 0
    }))
    .sort((a, b) => b.count - a.count);

  const totalUnitOutgoing = smpOutgoing + smkOutgoing;
  const byUnit = {
    smpOutgoing,
    smkOutgoing,
    smpPct: totalUnitOutgoing > 0 ? Math.round((smpOutgoing / totalUnitOutgoing) * 100) : 0,
    smkPct: totalUnitOutgoing > 0 ? Math.round((smkOutgoing / totalUnitOutgoing) * 100) : 0
  };

  const insights = buildAnalyticsInsights({
    totalOutgoing,
    totalIncoming,
    sahCount,
    pendingAccCount,
    rejectedCount,
    driveSyncedOutgoingCount,
    driveSyncedIncomingCount,
    byTypeCode,
    busiestMonth,
    chartYear,
    avgAccMs,
    pendingBottlenecks,
    smpOutgoing,
    smkOutgoing,
    totalGeneralDocs: safeGeneral.length,
    totalGeneralBytes
  });

  return {
    filters: {
      month: normalizedMonth,
      year: normalizedYear,
      unitFilter: normalizedUnit,
      periodLabel: formatPeriodLabel(normalizedMonth, normalizedYear),
      chartYear,
      availableYears
    },
    kpi: {
      totalLetters: totalOutgoing + totalIncoming,
      totalOutgoing,
      totalIncoming,
      sahCount,
      pendingAccCount,
      rejectedCount,
      revokedCount,
      unverifiedCount,
      mailMergeCount,
      driveSyncedOutgoingCount,
      driveSyncedIncomingCount,
      totalVaultTemplates: unitVault.length,
      lockedMasterCount,
      totalGeneralDocs: safeGeneral.length,
      totalGeneralBytes,
      totalGeneralSizeLabel: formatGeneralDocSize(totalGeneralBytes),
      driveSyncedGeneralCount,
      generalKindCounts
    },
    sla: {
      measuredCount: accDurationsMs.length,
      avgAccMs,
      avgAccLabel: formatDurationCompact(avgAccMs),
      fastestAccLabel: formatDurationCompact(fastestAccMs),
      slowestAccLabel: formatDurationCompact(slowestAccMs),
      approveRatePct,
      pendingBottlenecks
    },
    monthlySeries,
    maxMonthlyValue,
    busiestMonth,
    byTypeCode,
    byUnit,
    bySignerRole: {
      kepala_sekolah: signerCountMap.get('kepala_sekolah') || 0,
      tata_usaha: signerCountMap.get('tata_usaha') || 0,
      kepsek_dan_tu: signerCountMap.get('kepsek_dan_tu') || 0
    },
    incomingByCategory,
    topRecipients: [...recipientCountMap.entries()]
      .map(([name, count]) => ({ name, count }))
      .sort((a, b) => b.count - a.count)
      .slice(0, 6),
    topSenders: [...senderCountMap.entries()]
      .map(([name, count]) => ({ name, count }))
      .sort((a, b) => b.count - a.count)
      .slice(0, 6),
    filteredOutgoing,
    filteredIncoming,
    insights
  };
}

function buildAnalyticsInsights(metrics) {
  const list = [];
  const totalOut = metrics.totalOutgoing || 0;
  const totalIn = metrics.totalIncoming || 0;

  if (totalOut === 0 && totalIn === 0) {
    list.push({
      level: 'info',
      title: 'Belum Ada Aktivitas Surat pada Periode Ini',
      detail: 'Belum ditemukan catatan Surat Keluar maupun Surat Masuk sesuai filter periode/unit yang dipilih. Ubah filter ke Semua Tahun atau mulai buat surat baru di Word Pro.'
    });
    return list;
  }

  if (metrics.pendingAccCount > 0) {
    const oldest = metrics.pendingBottlenecks?.[0];
    list.push({
      level: 'warning',
      title: `${metrics.pendingAccCount} Surat Menunggu Pengesahan (ACC)`,
      detail: oldest
        ? `Antrean terlama "${oldest.title}" (${oldest.nomorSurat}) telah menunggu ${oldest.waitLabel}. Disarankan segera ditinjau Kepala Sekolah.`
        : 'Terdapat surat pada Antrean ACC yang perlu segera ditandatangani.'
    });
  } else if (totalOut > 0) {
    list.push({
      level: 'success',
      title: 'Antrean ACC Nol (Semua Pengajuan Tertangani)',
      detail: `${metrics.sahCount} dari ${totalOut} surat keluar telah berstatus SAH dengan rata-rata waktu pengesahan ${metrics.avgAccMs > 0 ? formatDurationCompact(metrics.avgAccMs) : 'instan'}.`
    });
  }

  if (metrics.byTypeCode.length > 0) {
    const topType = metrics.byTypeCode[0];
    list.push({
      level: 'info',
      title: `Jenis Surat Terbanyak: ${topType.label}`,
      detail: `Mencapai ${topType.count} surat (${topType.pct}% dari total surat keluar periode terpilih).`
    });
  }

  if (metrics.busiestMonth && metrics.busiestMonth.total > 0) {
    list.push({
      level: 'info',
      title: `Puncak Aktivitas ${metrics.chartYear}: Bulan ${metrics.busiestMonth.fullLabel}`,
      detail: `Tercatat ${metrics.busiestMonth.total} surat (${metrics.busiestMonth.outgoing} keluar, ${metrics.busiestMonth.incoming} masuk) pada bulan tersebut.`
    });
  }

  const totalLetters = totalOut + totalIn;
  const syncedLetters = (metrics.driveSyncedOutgoingCount || 0) + (metrics.driveSyncedIncomingCount || 0);
  if (totalLetters > 0) {
    const drivePct = Math.round((syncedLetters / totalLetters) * 100);
    list.push({
      level: drivePct >= 80 ? 'success' : 'warning',
      title: `Cakupan Arsip Cloud / Google Drive: ${drivePct}%`,
      detail: `${syncedLetters} dari ${totalLetters} surat periode ini telah tersinkron aman, ditambah ${metrics.totalGeneralDocs || 0} berkas di Gudang File (${formatGeneralDocSize(metrics.totalGeneralBytes)}).`
    });
  }

  if (metrics.smpOutgoing > 0 && metrics.smkOutgoing > 0) {
    list.push({
      level: 'info',
      title: `Distribusi Lintas Unit: SMK (${metrics.smkOutgoing}) vs SMP (${metrics.smpOutgoing})`,
      detail: 'Kedua unit pendidikan aktif menerbitkan surat dinas resmi pada ruang kerja terpadu.'
    });
  }

  return list;
}

/**
 * Menghasilkan Document Model resmi Word Pro untuk Laporan Rekapitulasi Otomatis.
 * Dapat langsung dibuka di Word Pro, disahkan QR, atau diunduh sebagai DOCX/PDF.
 */
export function buildRecapReportDocModel(analytics, {
  schoolProfile = {},
  reportTitle = 'LAPORAN REKAPITULASI ADMINISTRASI PERSURATAN',
  periodLabel = '',
  unitLabel = 'SMP & SMK IT Al-Hawari',
  nomorSurat = '',
  includeOutgoingTable = true,
  includeIncomingTable = true,
  maxListRows = 25,
  aiNarrative = '',
  reportDate = ''
} = {}) {
  const safeAnalytics = analytics || computeCorrespondenceAnalytics();
  const resolvedPeriod = periodLabel || safeAnalytics.filters?.periodLabel || 'Semua Periode';
  const todayLabel = reportDate || new Date().toLocaleDateString('id-ID', {
    day: 'numeric',
    month: 'long',
    year: 'numeric'
  });
  const schoolName = schoolProfile.schoolName || 'SMK IT Al-Hawari';
  const resolvedNomor = nomorSurat || `421/LAP/${String(new Date().getMonth() + 1).padStart(2, '0')}/${new Date().getFullYear()}`;

  const { kpi, sla, monthlySeries, byTypeCode, incomingByCategory, insights, filteredOutgoing, filteredIncoming } = safeAnalytics;

  const blocks = [
    {
      type: 'letterKop',
      school: schoolProfile
    },
    {
      type: 'letterTitle',
      title: reportTitle,
      nomor: `Nomor: ${resolvedNomor}`
    },
    {
      type: 'paragraph',
      style: 'letterBody',
      runs: [
        { text: `Laporan ini disusun secara otomatis berdasarkan data arsip digital ${schoolName} (${unitLabel}) untuk periode ${resolvedPeriod}. Dokumen ini menyajikan ringkasan kinerja penerbitan surat keluar, pencatatan surat masuk, efisiensi persetujuan Kepala Sekolah (ACC), serta pemetaan jenis arsip digital.` }
      ]
    }
  ];

  if (String(aiNarrative || '').trim()) {
    blocks.push({
      type: 'heading',
      level: 2,
      text: 'A. Ringkasan Eksekutif Analisis'
    });
    const paragraphs = String(aiNarrative).trim().split(/\n{2,}/).filter(Boolean);
    for (const para of paragraphs.slice(0, 6)) {
      blocks.push({
        type: 'paragraph',
        style: 'letterBody',
        text: para.replace(/\s+/g, ' ').trim()
      });
    }
  }

  // Bagian KPI Ringkasan
  blocks.push({
    type: 'heading',
    level: 2,
    text: `${String(aiNarrative || '').trim() ? 'B' : 'A'}. Ringkasan Indikator Kinerja Persuratan`
  });
  blocks.push({
    type: 'table',
    id: 'tab_kpi_rekap',
    caption: `Ringkasan Statistik Persuratan (${resolvedPeriod})`,
    headerRow: true,
    rows: [
      ['Indikator Administrasi', 'Jumlah / Nilai', 'Keterangan'],
      ['Total Surat Keluar', `${kpi.totalOutgoing} surat`, `${kpi.sahCount} SAH QR, ${kpi.pendingAccCount} Menunggu ACC, ${kpi.rejectedCount} Ditolak, ${kpi.unverifiedCount} Belum QR`],
      ['Total Surat Masuk', `${kpi.totalIncoming} surat`, `${kpi.driveSyncedIncomingCount} surat masuk tersinkron ke Google Drive`],
      ['Total Lalu Lintas Surat', `${kpi.totalLetters} surat`, `Gabungan surat keluar & surat masuk periode ${resolvedPeriod}`],
      ['Kecepatan Rata-rata ACC', sla.avgAccLabel, `Tingkat persetujuan ${sla.approveRatePct}% (Tercepat: ${sla.fastestAccLabel}, Terlama: ${sla.slowestAccLabel})`],
      ['Gudang Template & File', `${kpi.totalVaultTemplates} template / ${kpi.totalGeneralDocs} berkas`, `${kpi.lockedMasterCount} Master Terkunci AI; total Gudang File ${kpi.totalGeneralSizeLabel}`]
    ]
  });

  // Bagian Tren Bulanan
  const secMonthlyChar = String(aiNarrative || '').trim() ? 'C' : 'B';
  blocks.push({
    type: 'heading',
    level: 2,
    text: `${secMonthlyChar}. Rekapitulasi Bulanan Tahun ${safeAnalytics.filters?.chartYear || new Date().getFullYear()}`
  });
  blocks.push({
    type: 'table',
    id: 'tab_bulanan_rekap',
    caption: `Rekapitulasi Volume Surat Bulanan Tahun ${safeAnalytics.filters?.chartYear || new Date().getFullYear()}`,
    headerRow: true,
    rows: [
      ['Bulan', 'Surat Keluar', 'Berstatus SAH', 'Surat Masuk', 'Total Aktivitas'],
      ...monthlySeries.map(m => [
        m.fullLabel,
        String(m.outgoing),
        String(m.sah),
        String(m.incoming),
        String(m.total)
      ])
    ]
  });

  // Bagian Distribusi Kode Surat
  const nextChar = (offset) => String.fromCharCode(secMonthlyChar.charCodeAt(0) + offset);
  let charOffset = 1;

  if (byTypeCode.length > 0) {
    blocks.push({
      type: 'heading',
      level: 2,
      text: `${nextChar(charOffset++)}. Distribusi Jenis & Kode Klasifikasi Surat Keluar`
    });
    blocks.push({
      type: 'table',
      id: 'tab_jenis_rekap',
      caption: 'Klasifikasi Surat Keluar Berdasarkan Kode Jenis',
      headerRow: true,
      rows: [
        ['Kode', 'Jenis Surat', 'Jumlah', 'Sah (QR)', 'Porsi (%)'],
        ...byTypeCode.slice(0, 15).map(t => [
          t.code,
          t.label,
          String(t.count),
          String(t.sahCount),
          `${t.pct}%`
        ])
      ]
    });
  }

  if (incomingByCategory.length > 0) {
    blocks.push({
      type: 'heading',
      level: 2,
      text: `${nextChar(charOffset++)}. Klasifikasi Surat Masuk Berdasarkan Kategori`
    });
    blocks.push({
      type: 'table',
      id: 'tab_masuk_cat_rekap',
      caption: 'Kategori Surat Masuk',
      headerRow: true,
      rows: [
        ['Kategori Surat Masuk', 'Jumlah', 'Persentase'],
        ...incomingByCategory.map(c => [c.category, String(c.count), `${c.pct}%`])
      ]
    });
  }

  if (includeOutgoingTable && filteredOutgoing.length > 0) {
    const sliced = filteredOutgoing.slice(0, Math.max(1, maxListRows));
    blocks.push({
      type: 'heading',
      level: 2,
      text: `${nextChar(charOffset++)}. Lampiran Daftar Surat Keluar (${sliced.length}${filteredOutgoing.length > sliced.length ? ` dari ${filteredOutgoing.length}` : ''} Entri)`
    });
    blocks.push({
      type: 'table',
      id: 'tab_daftar_keluar',
      caption: 'Rekapitulasi Surat Keluar Resmi',
      headerRow: true,
      rows: [
        ['No', 'Nomor Surat', 'Tanggal', 'Judul / Perihal', 'Penerima', 'Status'],
        ...sliced.map((item, idx) => [
          String(item.sequenceNumber || (idx + 1)),
          item.nomorSurat || '-',
          item.tanggalSurat || '-',
          item.title || item.perihal || '-',
          item.recipientName || '-',
          getStatusLabelId(getOutgoingStatusKind(item))
        ])
      ]
    });
  }

  if (includeIncomingTable && filteredIncoming.length > 0) {
    const slicedIn = filteredIncoming.slice(0, Math.max(1, maxListRows));
    blocks.push({
      type: 'heading',
      level: 2,
      text: `${nextChar(charOffset++)}. Lampiran Daftar Surat Masuk (${slicedIn.length}${filteredIncoming.length > slicedIn.length ? ` dari ${filteredIncoming.length}` : ''} Entri)`
    });
    blocks.push({
      type: 'table',
      id: 'tab_daftar_masuk',
      caption: 'Rekapitulasi Arsip Surat Masuk',
      headerRow: true,
      rows: [
        ['No', 'Kode Agenda', 'Tanggal', 'Nama / Perihal', 'Pengirim', 'Kategori'],
        ...slicedIn.map((item, idx) => [
          String(idx + 1),
          item.kodeSurat || '-',
          item.tanggalSurat || '-',
          item.namaSurat || '-',
          item.pengirim || '-',
          item.kategori || '-'
        ])
      ]
    });
  }

  blocks.push({
    type: 'heading',
    level: 2,
    text: `${nextChar(charOffset++)}. Catatan Analitis & Rekomendasi`
  });
  blocks.push({
    type: 'list',
    ordered: false,
    items: insights.map(ins => `${ins.title}: ${ins.detail}`)
  });

  blocks.push({
    type: 'paragraph',
    style: 'letterBody',
    text: 'Demikian laporan rekapitulasi administrasi persuratan ini dibuat dengan data aktual sistem sebagai bahan evaluasi dan arsip pertanggungjawaban pimpinan.'
  });

  blocks.push({
    type: 'letterSignature',
    city: schoolProfile.city || 'Garut',
    date: todayLabel,
    title: schoolProfile.principalTitle || 'Kepala Sekolah',
    name: schoolProfile.principalName || 'Dian Nurhamdani, S.Pd.',
    nip: schoolProfile.principalNip || '-',
    rank: schoolProfile.principalRank || ''
  });

  return {
    profile: 'suratdinas',
    meta: {
      title: `${reportTitle} (${resolvedPeriod})`,
      author: schoolName,
      nomorSurat: resolvedNomor
    },
    targetUnitId: schoolProfile.unitId || 'smk',
    blocks
  };
}

/**
 * Mengekspor hasil analisis & daftar surat ke file CSV UTF-8 BOM (siap buka di Microsoft Excel).
 */
export function buildRecapSpreadsheetCsv(analytics, {
  schoolName = 'SMP & SMK IT Al-Hawari',
  periodLabel = '',
  unitLabel = 'Semua Unit'
} = {}) {
  const safe = analytics || computeCorrespondenceAnalytics();
  const resolvedPeriod = periodLabel || safe.filters?.periodLabel || 'Semua Periode';
  const { kpi, sla, monthlySeries, byTypeCode, filteredOutgoing, filteredIncoming } = safe;

  const lines = [
    `"LAPORAN REKAPITULASI & ANALITIK PERSURATAN - ${String(schoolName).toUpperCase()}"`,
    `"Unit: ${unitLabel} | Periode: ${resolvedPeriod} | Dicetak: ${new Date().toLocaleString('id-ID')}"`,
    '',
    '"I. RINGKASAN INDIKATOR KINERJA (KPI)"',
    ['"Indikator"', '"Nilai"', '"Keterangan"'].join(','),
    [cleanCsvCell('Total Surat Keluar'), cleanCsvCell(kpi.totalOutgoing), cleanCsvCell(`${kpi.sahCount} SAH, ${kpi.pendingAccCount} Pending ACC, ${kpi.rejectedCount} Ditolak`)].join(','),
    [cleanCsvCell('Total Surat Masuk'), cleanCsvCell(kpi.totalIncoming), cleanCsvCell(`${kpi.driveSyncedIncomingCount} tersinkron Drive`)].join(','),
    [cleanCsvCell('Rata-rata Kecepatan ACC'), cleanCsvCell(sla.avgAccLabel), cleanCsvCell(`Approve Rate ${sla.approveRatePct}%`)].join(','),
    [cleanCsvCell('Template Gudang Surat'), cleanCsvCell(kpi.totalVaultTemplates), cleanCsvCell(`${kpi.lockedMasterCount} Master Terkunci AI`)].join(','),
    [cleanCsvCell('Berkas Gudang File'), cleanCsvCell(kpi.totalGeneralDocs), cleanCsvCell(`Total ukuran ${kpi.totalGeneralSizeLabel}`)].join(','),
    '',
    `"II. TREN BULANAN TAHUN ${safe.filters?.chartYear || new Date().getFullYear()}"`,
    ['"Bulan"', '"Surat Keluar"', '"Berstatus SAH"', '"Surat Masuk"', '"Total Aktivitas"'].join(','),
    ...monthlySeries.map(m => [
      cleanCsvCell(m.fullLabel),
      m.outgoing,
      m.sah,
      m.incoming,
      m.total
    ].join(',')),
    '',
    '"III. DISTRIBUSI JENIS & KODE SURAT KELUAR"',
    ['"Kode"', '"Jenis Surat"', '"Jumlah"', '"Sah QR"', '"Porsi (%)"'].join(','),
    ...byTypeCode.map(t => [
      cleanCsvCell(t.code),
      cleanCsvCell(t.label),
      t.count,
      t.sahCount,
      `${t.pct}%`
    ].join(',')),
    '',
    '"IV. DAFTAR SURAT KELUAR PERIODE TERPILIH"',
    ['"No. Urut"', '"Nomor Surat"', '"Kode"', '"Tanggal"', '"Judul / Perihal"', '"Penerima"', '"Penandatangan"', '"Status"'].join(','),
    ...filteredOutgoing.map((item, idx) => [
      item.sequenceNumber || (idx + 1),
      cleanCsvCell(item.nomorSurat || '-'),
      cleanCsvCell(item.typeCode || '-'),
      cleanCsvCell(item.tanggalSurat || '-'),
      cleanCsvCell(item.title || item.perihal || '-'),
      cleanCsvCell(item.recipientName || '-'),
      cleanCsvCell(item.signerName || '-'),
      cleanCsvCell(getStatusLabelId(getOutgoingStatusKind(item)))
    ].join(',')),
    '',
    '"V. DAFTAR SURAT MASUK PERIODE TERPILIH"',
    ['"No"', '"Kode Agenda"', '"Nomor Asli"', '"Tanggal"', '"Nama / Perihal"', '"Pengirim"', '"Kategori"', '"Catatan / Disposisi"'].join(','),
    ...filteredIncoming.map((item, idx) => [
      idx + 1,
      cleanCsvCell(item.kodeSurat || '-'),
      cleanCsvCell(item.nomorSuratAsli || '-'),
      cleanCsvCell(item.tanggalSurat || '-'),
      cleanCsvCell(item.namaSurat || '-'),
      cleanCsvCell(item.pengirim || '-'),
      cleanCsvCell(item.kategori || '-'),
      cleanCsvCell(item.catatan || '-')
    ].join(','))
  ];

  return '\uFEFF' + lines.join('\r\n');
}

/**
 * Menyusun HTML Laporan Rekapitulasi A4 siap cetak / Print-to-PDF dari halaman Statistik.
 */
export function buildPrintableRecapHtml(analytics, {
  schoolProfile = {},
  periodLabel = '',
  unitLabel = 'SMP & SMK IT Al-Hawari',
  aiNarrative = ''
} = {}) {
  const safe = analytics || computeCorrespondenceAnalytics();
  const resolvedPeriod = periodLabel || safe.filters?.periodLabel || 'Semua Periode';
  const schoolName = schoolProfile.schoolName || 'SMK IT Al-Hawari';
  const address = schoolProfile.address || 'Kp. Curug RT/RW 002/006 Desa Cipareuan Kec. Cibiuk Kab. Garut';
  const principalTitle = schoolProfile.principalTitle || 'Kepala Sekolah';
  const principalName = schoolProfile.principalName || 'Dian Nurhamdani, S.Pd.';
  const todayStr = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });

  const { kpi, sla, monthlySeries, byTypeCode, insights, filteredOutgoing, filteredIncoming } = safe;

  return `<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8">
  <title>Laporan Rekapitulasi Persuratan - ${escapeHtml(schoolName)}</title>
  <style>
    @page { size: A4 portrait; margin: 1.4cm 1.5cm; }
    body { font-family: "Times New Roman", Georgia, serif; color: #0f172a; margin: 0; font-size: 10.5pt; line-height: 1.45; }
    .kop { text-align: center; border-bottom: 3px double #0f172a; padding-bottom: 8px; margin-bottom: 14px; }
    .kop h1 { margin: 0; font-size: 14pt; text-transform: uppercase; letter-spacing: 0.4px; }
    .kop p { margin: 2px 0 0; font-size: 9.5pt; color: #334155; }
    .title-box { text-align: center; margin-bottom: 14px; }
    .title-box h2 { margin: 0; font-size: 12.5pt; text-decoration: underline; }
    .title-box div { margin-top: 3px; font-size: 10pt; color: #334155; }
    .kpi-grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 8px; margin: 12px 0; }
    .kpi-box { border: 1px solid #cbd5e1; border-radius: 6px; padding: 8px; background: #f8fafc; }
    .kpi-box small { display: block; font-size: 8.5pt; color: #475569; font-family: Arial, sans-serif; }
    .kpi-box strong { display: block; font-size: 13pt; margin-top: 2px; font-family: Arial, sans-serif; }
    h3 { font-size: 11pt; margin: 14px 0 6px; font-family: Arial, sans-serif; color: #1e293b; border-bottom: 1px solid #e2e8f0; padding-bottom: 3px; }
    table { width: 100%; border-collapse: collapse; margin-top: 6px; font-size: 9.5pt; }
    th, td { border: 1px solid #475569; padding: 5px 6px; vertical-align: top; text-align: left; }
    th { background: #e2e8f0; font-weight: 700; text-align: center; }
    .num { text-align: right; font-variant-numeric: tabular-nums; }
    .center { text-align: center; }
    ul { margin: 6px 0 10px 18px; padding: 0; }
    li { margin-bottom: 4px; }
    .narrative { background: #f8fafc; border-left: 3px solid #2563eb; padding: 8px 10px; margin: 10px 0; font-size: 10pt; }
    .sig-row { margin-top: 24px; display: flex; justify-content: flex-end; page-break-inside: avoid; }
    .sig-box { width: 250px; font-size: 10pt; }
  </style>
</head>
<body>
  <div class="kop">
    <h1>${escapeHtml(schoolName)}</h1>
    <p>${escapeHtml(address)}</p>
  </div>
  <div class="title-box">
    <h2>LAPORAN REKAPITULASI &amp; ANALITIK PERSURATAN</h2>
    <div>Unit: ${escapeHtml(unitLabel)} &middot; Periode: ${escapeHtml(resolvedPeriod)}</div>
  </div>

  <div class="kpi-grid">
    <div class="kpi-box"><small>Surat Keluar</small><strong>${kpi.totalOutgoing}</strong><small>${kpi.sahCount} SAH QR</small></div>
    <div class="kpi-box"><small>Surat Masuk</small><strong>${kpi.totalIncoming}</strong><small>${kpi.driveSyncedIncomingCount} di Drive</small></div>
    <div class="kpi-box"><small>Rata-rata ACC</small><strong>${escapeHtml(sla.avgAccLabel)}</strong><small>Approve ${sla.approveRatePct}%</small></div>
    <div class="kpi-box"><small>Gudang Arsip</small><strong>${kpi.totalVaultTemplates + kpi.totalGeneralDocs}</strong><small>${escapeHtml(kpi.totalGeneralSizeLabel)}</small></div>
  </div>

  ${String(aiNarrative || '').trim() ? `
    <div class="narrative">
      <strong>Ringkasan Eksekutif:</strong><br>
      ${escapeHtml(aiNarrative).replace(/\n/g, '<br>')}
    </div>
  ` : ''}

  <h3>1. Rekapitulasi Bulanan Tahun ${escapeHtml(safe.filters?.chartYear)}</h3>
  <table>
    <thead>
      <tr><th>Bulan</th><th>Surat Keluar</th><th>Berstatus SAH</th><th>Surat Masuk</th><th>Total Aktivitas</th></tr>
    </thead>
    <tbody>
      ${monthlySeries.map(m => `
        <tr>
          <td>${escapeHtml(m.fullLabel)}</td>
          <td class="num">${m.outgoing}</td>
          <td class="num">${m.sah}</td>
          <td class="num">${m.incoming}</td>
          <td class="num"><strong>${m.total}</strong></td>
        </tr>
      `).join('')}
    </tbody>
  </table>

  <h3>2. Distribusi Kode Jenis Surat Keluar</h3>
  <table>
    <thead>
      <tr><th>Kode</th><th>Jenis Surat</th><th>Jumlah</th><th>Sah QR</th><th>Porsi</th></tr>
    </thead>
    <tbody>
      ${byTypeCode.length === 0
        ? '<tr><td colspan="5" class="center">Belum ada surat keluar pada periode ini.</td></tr>'
        : byTypeCode.slice(0, 15).map(t => `
          <tr>
            <td class="center"><strong>${escapeHtml(t.code)}</strong></td>
            <td>${escapeHtml(t.label)}</td>
            <td class="num">${t.count}</td>
            <td class="num">${t.sahCount}</td>
            <td class="num">${t.pct}%</td>
          </tr>
        `).join('')}
    </tbody>
  </table>

  ${filteredOutgoing.length > 0 ? `
    <h3>3. Daftar Surat Keluar (${Math.min(20, filteredOutgoing.length)} dari ${filteredOutgoing.length} entri)</h3>
    <table>
      <thead>
        <tr><th>No</th><th>Nomor Surat</th><th>Tanggal</th><th>Perihal / Judul</th><th>Penerima</th><th>Status</th></tr>
      </thead>
      <tbody>
        ${filteredOutgoing.slice(0, 20).map((item, idx) => `
          <tr>
            <td class="center">${item.sequenceNumber || (idx + 1)}</td>
            <td><strong>${escapeHtml(item.nomorSurat || '-')}</strong></td>
            <td>${escapeHtml(item.tanggalSurat || '-')}</td>
            <td>${escapeHtml(item.title || item.perihal || '-')}</td>
            <td>${escapeHtml(item.recipientName || '-')}</td>
            <td class="center">${escapeHtml(getStatusLabelId(getOutgoingStatusKind(item)))}</td>
          </tr>
        `).join('')}
      </tbody>
    </table>
  ` : ''}

  ${filteredIncoming.length > 0 ? `
    <h3>4. Daftar Surat Masuk (${Math.min(20, filteredIncoming.length)} dari ${filteredIncoming.length} entri)</h3>
    <table>
      <thead>
        <tr><th>No</th><th>Kode Agenda</th><th>Tanggal</th><th>Nama / Perihal</th><th>Pengirim</th><th>Kategori</th></tr>
      </thead>
      <tbody>
        ${filteredIncoming.slice(0, 20).map((item, idx) => `
          <tr>
            <td class="center">${idx + 1}</td>
            <td><strong>${escapeHtml(item.kodeSurat || '-')}</strong></td>
            <td>${escapeHtml(item.tanggalSurat || '-')}</td>
            <td>${escapeHtml(item.namaSurat || '-')}</td>
            <td>${escapeHtml(item.pengirim || '-')}</td>
            <td>${escapeHtml(item.kategori || '-')}</td>
          </tr>
        `).join('')}
      </tbody>
    </table>
  ` : ''}

  <h3>Catatan Analitis Otomatis</h3>
  <ul>
    ${insights.map(ins => `<li><strong>${escapeHtml(ins.title)}:</strong> ${escapeHtml(ins.detail)}</li>`).join('')}
  </ul>

  <div class="sig-row">
    <div class="sig-box">
      ${escapeHtml(schoolProfile.city || 'Garut')}, ${escapeHtml(todayStr)}<br>
      ${escapeHtml(principalTitle)},<br><br><br><br>
      <strong><u>${escapeHtml(principalName)}</u></strong>
    </div>
  </div>
</body>
</html>`;
}
