/**
 * js/letters/studentCases.js - Mesin Domain Pencatatan Kasus Siswa, Kronologi Pembinaan,
 * Pembuatan Surat Tindak Lanjut (Sesuai Ketentuan Kepsek/Kesiswaan), & Laporan Bulanan Wali Kelas.
 * Fungsi murni tanpa dependensi DOM.
 */

import { AGENDA_MONTH_LABELS, extractDateYearMonth } from './agenda.js';
import { buildOrderedNomorSurat } from './numbering.js';
import { scoreSmartRecord } from '../utils/smartSearch.js';

export const CASE_SEVERITY_LEVELS = Object.freeze([
  { id: 'ringan', label: 'Ringan', desc: 'Pembinaan lisan / teguran edukatif oleh Wali Kelas' },
  { id: 'sedang', label: 'Sedang', desc: 'Peringatan tertulis, konseling BK, atau pemanggilan orang tua' },
  { id: 'berat', label: 'Berat', desc: 'Surat Peringatan (SP), perjanjian bermeterai, atau keputusan pimpinan' }
]);

export const CASE_CATEGORIES = Object.freeze([
  'Kedisiplinan / Tata Tertib',
  'Absensi / Terlambat / Bolos',
  'Akademik & Tugas',
  'Sosial / Konflik / Bullying',
  'Konseling Pribadi & Pembinaan',
  'Pelanggaran Berat / Khusus'
]);

export const CASE_STATUSES = Object.freeze([
  { id: 'baru', label: 'Dilaporkan' },
  { id: 'pembinaan', label: 'Pembinaan' },
  { id: 'surat_tindak_lanjut', label: 'Tindak Lanjut Surat' },
  { id: 'pemantauan', label: 'Pemantauan' },
  { id: 'selesai', label: 'Selesai' }
]);

export const CASE_LETTER_PRESETS = Object.freeze([
  {
    id: 'PGL',
    typeCode: 'PGL',
    label: 'Surat Panggilan Orang Tua / Wali',
    docTitle: 'SURAT PANGGILAN ORANG TUA / WALI SISWA',
    defaultPerihal: 'Panggilan Orang Tua / Wali Peserta Didik'
  },
  {
    id: 'SP1',
    typeCode: 'SP',
    label: 'Surat Peringatan Pertama (SP-1)',
    docTitle: 'SURAT PERINGATAN PERTAMA (SP-1)',
    defaultPerihal: 'Surat Peringatan I (SP-1) Pembinaan Peserta Didik'
  },
  {
    id: 'SP2',
    typeCode: 'SP',
    label: 'Surat Peringatan Kedua (SP-2)',
    docTitle: 'SURAT PERINGATAN KEDUA (SP-2)',
    defaultPerihal: 'Surat Peringatan II (SP-2) Pembinaan Peserta Didik'
  },
  {
    id: 'SP3',
    typeCode: 'SP',
    label: 'Surat Peringatan Terakhir (SP-3)',
    docTitle: 'SURAT PERINGATAN TERAKHIR (SP-3)',
    defaultPerihal: 'Surat Peringatan III (SP-3) / Terakhir Peserta Didik'
  },
  {
    id: 'PERJANJIAN',
    typeCode: 'KES',
    label: 'Surat Perjanjian Pembinaan Siswa & Orang Tua',
    docTitle: 'SURAT PERNYATAAN & PERJANJIAN PEMBINAAN SISWA',
    defaultPerihal: 'Perjanjian Pembinaan Disiplin Peserta Didik'
  },
  {
    id: 'BA',
    typeCode: 'BA',
    label: 'Berita Acara Penanganan / Mediasi Kasus',
    docTitle: 'BERITA ACARA PENANGANAN & MEDIASI KASUS SISWA',
    defaultPerihal: 'Berita Acara Penanganan Kasus Peserta Didik'
  },
  {
    id: 'MUT',
    typeCode: 'MUT',
    label: 'Surat Pengembalian / Mutasi Siswa ke Orang Tua',
    docTitle: 'SURAT KETERANGAN PENGEMBALIAN PESERTA DIDIK',
    defaultPerihal: 'Pengembalian Pembinaan / Mutasi Peserta Didik'
  },
  {
    id: 'CUSTOM',
    typeCode: 'KES',
    label: 'Surat Ketentuan Khusus Kepala Sekolah / Kesiswaan',
    docTitle: 'SURAT PEMBERITAHUAN TINDAK LANJUT PEMBINAAN SISWA',
    defaultPerihal: 'Tindak Lanjut Pembinaan & Ketentuan Sekolah'
  }
]);

export function getSeverityMeta(severity = 'ringan') {
  const key = String(severity || '').toLowerCase();
  return CASE_SEVERITY_LEVELS.find(s => s.id === key) || CASE_SEVERITY_LEVELS[0];
}

export function getCaseStatusMeta(status = 'baru') {
  const key = String(status || '').toLowerCase();
  return CASE_STATUSES.find(s => s.id === key) || CASE_STATUSES[0];
}

export function getCaseLetterPreset(presetId = 'PGL') {
  const key = String(presetId || 'PGL').toUpperCase();
  return CASE_LETTER_PRESETS.find(p => p.id === key) || CASE_LETTER_PRESETS[0];
}

export function filterAndSortStudentCases(cases = [], {
  query = '',
  unitFilter = 'all',
  severity = 'all',
  status = 'all',
  category = 'all',
  classFilter = 'all',
  month = 'all',
  year = 'all',
  sortBy = 'newest'
} = {}) {
  const list = Array.isArray(cases) ? cases.filter(Boolean) : [];
  const normUnit = ['smp', 'smk'].includes(String(unitFilter || '').toLowerCase()) ? String(unitFilter).toLowerCase() : 'all';
  const normSev = ['ringan', 'sedang', 'berat'].includes(String(severity || '').toLowerCase()) ? String(severity).toLowerCase() : 'all';
  const normStatus = String(status || 'all').toLowerCase();
  const normCat = String(category || 'all').trim();
  const normClass = String(classFilter || 'all').trim().toLowerCase();
  const normYear = String(year || 'all').trim();
  const normMonth = month && month !== 'all' ? String(Number(month)).padStart(2, '0') : 'all';
  const cleanQuery = String(query || '').trim();

  const filtered = list.filter((item) => {
    if (normUnit !== 'all' && String(item.unitId || 'smk').toLowerCase() !== normUnit) return false;
    if (normSev !== 'all' && String(item.severity || 'ringan').toLowerCase() !== normSev) return false;
    if (normStatus !== 'all' && String(item.status || 'baru').toLowerCase() !== normStatus) return false;
    if (normCat !== 'all' && String(item.category || '') !== normCat) return false;
    if (normClass !== 'all' && !String(item.studentClass || '').toLowerCase().includes(normClass)) return false;

    if (normYear !== 'all' || normMonth !== 'all') {
      const ym = extractDateYearMonth(item.incidentDate || item.createdAt || item.updatedAt);
      if (!ym) return false;
      if (normYear !== 'all' && ym.year !== normYear) return false;
      if (normMonth !== 'all' && ym.month !== normMonth) return false;
    }
    return true;
  });

  if (cleanQuery) {
    return filtered
      .map(item => ({
        item,
        score: scoreSmartRecord(item, cleanQuery, c => [
          { value: c.studentName || '', weight: 4.5, isPrimary: true },
          { value: c.studentClass || '', weight: 3.4, isPrimary: true },
          { value: c.studentNis || '', weight: 3.2 },
          { value: c.caseCode || '', weight: 3.0 },
          { value: c.title || '', weight: 3.2, isPrimary: true },
          { value: c.category || '', weight: 2.2 },
          { value: c.chronology || '', weight: 1.8 },
          { value: c.leadershipDirective || '', weight: 1.8 },
          { value: c.parentName || '', weight: 2.0 }
        ])
      }))
      .filter(hit => hit.score > 0)
      .sort((a, b) => b.score - a.score)
      .map(hit => hit.item);
  }

  return [...filtered].sort((a, b) => {
    const tA = Date.parse(a.incidentDate || a.createdAt || 0) || 0;
    const tB = Date.parse(b.incidentDate || b.createdAt || 0) || 0;
    if (sortBy === 'oldest') return tA - tB;
    if (sortBy === 'severity') {
      const rank = { berat: 3, sedang: 2, ringan: 1 };
      const diff = (rank[b.severity] || 0) - (rank[a.severity] || 0);
      if (diff !== 0) return diff;
    }
    return tB - tA;
  });
}

/**
 * Mengelompokkan daftar kasus menjadi profil rekam jejak terpadu per siswa.
 */
export function groupCasesByStudent(cases = []) {
  const map = new Map();
  for (const c of Array.isArray(cases) ? cases : []) {
    if (!c || !c.studentName) continue;
    const key = (c.studentId || c.studentNis || `${c.studentName}::${c.studentClass || ''}`).toLowerCase();
    const existing = map.get(key) || {
      key,
      studentId: c.studentId || '',
      studentName: c.studentName,
      studentNis: c.studentNis || '-',
      studentClass: c.studentClass || '-',
      unitId: c.unitId || 'smk',
      parentName: c.parentName || '-',
      parentPhone: c.parentPhone || '',
      homeroomTeacher: c.homeroomTeacher || '-',
      totalCases: 0,
      openCases: 0,
      beratCount: 0,
      sedangCount: 0,
      ringanCount: 0,
      linkedLettersCount: 0,
      latestDate: c.incidentDate || c.createdAt || '',
      cases: []
    };
    existing.totalCases += 1;
    if (c.status !== 'selesai') existing.openCases += 1;
    if (c.severity === 'berat') existing.beratCount += 1;
    else if (c.severity === 'sedang') existing.sedangCount += 1;
    else existing.ringanCount += 1;
    existing.linkedLettersCount += Array.isArray(c.linkedLetters) ? c.linkedLetters.length : 0;
    if ((c.incidentDate || '') > (existing.latestDate || '')) existing.latestDate = c.incidentDate;
    existing.cases.push(c);
    map.set(key, existing);
  }
  return [...map.values()].sort((a, b) => (b.beratCount - a.beratCount) || (b.openCases - a.openCases) || (b.totalCases - a.totalCases));
}

export function computeStudentCaseStats(cases = []) {
  const list = Array.isArray(cases) ? cases.filter(Boolean) : [];
  let ringan = 0;
  let sedang = 0;
  let berat = 0;
  let active = 0;
  let selesai = 0;
  let withLetters = 0;

  for (const c of list) {
    if (c.severity === 'berat') berat += 1;
    else if (c.severity === 'sedang') sedang += 1;
    else ringan += 1;
    if (c.status === 'selesai') selesai += 1;
    else active += 1;
    if (Array.isArray(c.linkedLetters) && c.linkedLetters.length > 0) withLetters += 1;
  }

  return {
    total: list.length,
    ringan,
    sedang,
    berat,
    active,
    selesai,
    withLetters
  };
}

function formatDateIdReadable(raw = '') {
  if (!raw) {
    return new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
  }
  const s = String(raw).trim();
  const d = new Date(/^\d{4}-\d{2}-\d{2}$/.test(s) ? `${s}T00:00:00` : s);
  if (Number.isNaN(d.getTime())) return s;
  return d.toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
}

/**
 * Menyusun Document Model Surat Tindak Lanjut Kasus Siswa sesuai ketentuan Kepala Sekolah / Kesiswaan.
 * Hasilnya kompatibel 100% dengan validator schema & Word Pro kanvas.
 */
export function buildCaseFollowUpDocModel(caseItem = {}, {
  schoolProfile = {},
  presetId = 'PGL',
  nomorSurat = '',
  sequenceNumber = 1,
  tanggalSurat = '',
  directiveSource = 'Kepala Sekolah & Bidang Kesiswaan',
  directiveText = '',
  meetingSchedule = '',
  meetingPlace = '',
  meetingWith = 'Kepala Sekolah / Waka Kesiswaan',
  sanctionOrProvision = '',
  customTitle = '',
  customAiParagraphs = []
} = {}) {
  const preset = getCaseLetterPreset(presetId);
  const schoolName = schoolProfile.schoolName || (caseItem.unitId === 'smp' ? 'SMP IT Al-Hawari' : 'SMK IT Al-Hawari');
  const schoolCode = schoolProfile.schoolCode || (caseItem.unitId === 'smp' ? 'SMPITA' : 'SMKITA');
  const dateLabel = tanggalSurat || formatDateIdReadable(new Date().toISOString().slice(0, 10));
  const resolvedNomor = nomorSurat || buildOrderedNomorSurat({
    typeCode: preset.typeCode,
    sequenceNumber,
    schoolCode,
    unitId: caseItem.unitId || schoolProfile.unitId || 'smk'
  });

  const studentName = caseItem.studentName || 'Peserta Didik';
  const studentClass = caseItem.studentClass || '-';
  const nisNisn = [caseItem.studentNis, caseItem.studentNisn].filter(Boolean).join(' / ') || '-';
  const parentName = caseItem.parentName || 'Orang Tua / Wali Peserta Didik';
  const incidentDateStr = formatDateIdReadable(caseItem.incidentDate);
  const cleanDirective = String(directiveText || caseItem.leadershipDirective || '').trim();
  const cleanSanction = String(sanctionOrProvision || caseItem.handlingPlan || '').trim();
  const docTitle = String(customTitle || preset.docTitle).trim().toUpperCase();

  const blocks = [
    {
      type: 'letterKop',
      school: schoolProfile
    },
    {
      type: 'letterTitle',
      title: docTitle,
      nomor: `Nomor: ${resolvedNomor}`
    }
  ];

  // Pembuka & Kepada Yth (kecuali Berita Acara / Perjanjian yang memakai format pernyataan)
  if (preset.id === 'BA') {
    blocks.push({
      type: 'paragraph',
      style: 'letterBody',
      text: `Pada hari ini tanggal ${dateLabel}, bertempat di ${meetingPlace || schoolName}, telah dilaksanakan penanganan, klarifikasi, dan pembinaan peserta didik berdasarkan catatan kasus ${caseItem.caseCode || '-'} dengan data sebagai berikut:`
    });
  } else if (preset.id === 'PERJANJIAN') {
    blocks.push({
      type: 'paragraph',
      style: 'letterBody',
      text: `Yang bertanda tangan di bawah ini menerangkan serta menyatakan kesepakatan pembinaan disiplin dan perilaku peserta didik ${schoolName} dengan identitas sebagai berikut:`
    });
  } else {
    const sifatVal = caseItem.severity === 'berat' ? 'Penting & Segera' : 'Penting';
    blocks.push({
      type: 'letterMetaRecipient',
      sifat: sifatVal,
      lampiran: '-',
      perihal: preset.defaultPerihal,
      metaRows: [
        { label: 'Sifat', value: sifatVal },
        { label: 'Lampiran', value: '-' },
        { label: 'Perihal', value: preset.defaultPerihal }
      ],
      recipientLines: [
        'Yth. Bapak/Ibu Orang Tua / Wali dari:',
        `${studentName} (Kelas ${studentClass})`,
        ...(parentName && parentName !== '-' ? [`u.p. Bapak/Ibu ${parentName}`] : []),
        caseItem.studentAddress ? caseItem.studentAddress : 'Di Tempat'
      ]
    });
    blocks.push({
      type: 'paragraph',
      style: 'letterBody',
      text: 'Assalamu’alaikum Warahmatullahi Wabarakatuh.'
    });
    blocks.push({
      type: 'paragraph',
      style: 'letterBody',
      text: `Dengan hormat, semoga Bapak/Ibu senantiasa dalam lindungan Allah SWT dan lancar dalam menjalankan aktivitas sehari-hari. Melalui surat ini kami sampaikan tindak lanjut pembinaan dari ${directiveSource} atas peserta didik berikut:`
    });
  }

  // Tabel Identitas Siswa & Kasus
  blocks.push({
    type: 'identityTable',
    rows: [
      { label: 'Nama Peserta Didik', value: `: ${studentName}` },
      { label: 'NIS / NISN', value: `: ${nisNisn}` },
      { label: 'Kelas / Rombel', value: `: ${studentClass}` },
      { label: 'Wali Kelas', value: `: ${caseItem.homeroomTeacher || '-'}` },
      { label: 'Orang Tua / Wali', value: `: ${parentName}${caseItem.parentPhone ? ` (HP: ${caseItem.parentPhone})` : ''}` },
      { label: 'Kode & Kategori Kasus', value: `: ${caseItem.caseCode || '-'} (${caseItem.category || 'Pembinaan'}) — Tingkat ${getSeverityMeta(caseItem.severity).label}` }
    ]
  });

  // Paragraf Kronologi + Ketentuan Pimpinan (atau narasi AI bila tersedia)
  if (Array.isArray(customAiParagraphs) && customAiParagraphs.length > 0) {
    for (const p of customAiParagraphs) {
      if (String(p || '').trim()) {
        blocks.push({ type: 'paragraph', style: 'letterBody', text: String(p).trim() });
      }
    }
  } else {
    blocks.push({
      type: 'paragraph',
      style: 'letterBody',
      runs: [
        { text: `Berdasarkan catatan kronologi kejadian pada tanggal ${incidentDateStr}: ` },
        { text: caseItem.chronology || 'Diperlukan koordinasi pembinaan disiplin bersama pihak sekolah dan orang tua.' }
      ]
    });

    if (preset.id === 'PGL') {
      blocks.push({
        type: 'paragraph',
        style: 'letterBody',
        text: `Sehubungan dengan hal tersebut serta arahan ${directiveSource}, kami mengharapkan kehadiran Bapak/Ibu Orang Tua/Wali peserta didik pada:`
      });
      blocks.push({
        type: 'identityTable',
        rows: [
          { label: 'Hari / Tanggal / Waktu', value: `: ${meetingSchedule || 'Menyesuaikan jadwal koordinasi sekolah'}` },
          { label: 'Tempat', value: `: ${meetingPlace || `Ruang BK / Kesiswaan ${schoolName}`}` },
          { label: 'Menghadap', value: `: ${meetingWith || 'Kepala Sekolah / Waka Kesiswaan & Wali Kelas'}` },
          { label: 'Keperluan', value: `: ${cleanDirective || 'Koordinasi pembinaan dan penyelesaian permasalahan peserta didik'}` }
        ]
      });
    } else if (preset.id === 'SP1' || preset.id === 'SP2' || preset.id === 'SP3') {
      blocks.push({
        type: 'paragraph',
        style: 'letterBody',
        runs: [
          { text: `Menindaklanjuti ketentuan ${directiveSource}, dengan ini sekolah memberikan `, bold: false },
          { text: docTitle, bold: true },
          { text: ` kepada peserta didik yang bersangkutan dengan ketentuan pembinaan sebagai berikut:`, bold: false }
        ]
      });
    } else if (preset.id === 'PERJANJIAN') {
      blocks.push({
        type: 'paragraph',
        style: 'letterBody',
        text: `Berdasarkan hasil pembinaan bersama ${directiveSource}, peserta didik dan orang tua/wali menyatakan sanggup mematuhi ketentuan berikut:`
      });
    } else if (preset.id === 'MUT') {
      blocks.push({
        type: 'paragraph',
        style: 'letterBody',
        text: `Memperhatikan hasil evaluasi, pembinaan bertahap, serta keputusan ${directiveSource}, pihak sekolah mengembalikan pembinaan pendidikan peserta didik tersebut kepada Orang Tua/Wali untuk diproses mutasi/perpindahan sesuai ketentuan sekolah.`
      });
    }

    if (cleanDirective) {
      blocks.push({
        type: 'paragraph',
        style: 'letterBody',
        runs: [
          { text: `Ketentuan ${directiveSource}: `, bold: true },
          { text: cleanDirective }
        ]
      });
    }
    if (cleanSanction) {
      blocks.push({
        type: 'paragraph',
        style: 'letterBody',
        runs: [
          { text: 'Langkah Pembinaan / Kesepakatan: ', bold: true },
          { text: cleanSanction }
        ]
      });
    }
  }

  // Penutup
  if (preset.id === 'PERJANJIAN') {
    blocks.push({
      type: 'paragraph',
      style: 'letterBody',
      text: 'Apabila di kemudian hari peserta didik kembali melanggar ketentuan tata tertib sekolah yang telah disepakati, maka peserta didik bersedia menerima sanksi sesuai peraturan sekolah termasuk pengembalian kepada orang tua/wali.'
    });
  } else if (preset.id === 'BA') {
    blocks.push({
      type: 'paragraph',
      style: 'letterBody',
      text: 'Demikian Berita Acara penanganan kasus ini dibuat dengan sebenarnya sebagai dokumentasi resmi pembinaan peserta didik.'
    });
  } else {
    blocks.push({
      type: 'paragraph',
      style: 'letterBody',
      text: 'Demikian surat ini kami sampaikan. Atas perhatian dan kerja sama Bapak/Ibu dalam mendampingi pembinaan peserta didik, kami ucapkan terima kasih.'
    });
    blocks.push({
      type: 'paragraph',
      style: 'letterBody',
      text: 'Wassalamu’alaikum Warahmatullahi Wabarakatuh.'
    });
  }

  blocks.push({
    type: 'letterSignature',
    city: schoolProfile.city || 'Garut',
    date: dateLabel,
    title: schoolProfile.principalTitle || 'Kepala Sekolah',
    name: schoolProfile.principalName || 'Dian Nurhamdani, S.Pd.',
    nip: schoolProfile.principalNip || '-',
    rank: schoolProfile.principalRank || ''
  });

  return {
    profile: 'suratdinas',
    meta: {
      title: `${docTitle} - ${studentName}`,
      author: schoolName,
      nomorSurat: resolvedNomor
    },
    targetUnitId: caseItem.unitId || schoolProfile.unitId || 'smk',
    blocks
  };
}

/**
 * Menyusun Document Model Laporan Bulanan Wali Kelas / Kasus Siswa untuk diedit/ekspor di Word Pro atau .docx.
 */
export function buildMonthlyCaseReportDocModel(cases = [], {
  schoolProfile = {},
  month = 'all',
  year = String(new Date().getFullYear()),
  classLabel = 'Semua Kelas',
  reporterName = 'Wali Kelas',
  reporterTitle = 'Wali Kelas',
  reporterNip = '-',
  periodLabel = '',
  unitLabel = 'SMK IT Al-Hawari',
  notes = ''
} = {}) {
  const filtered = filterAndSortStudentCases(cases, { month, year, sortBy: 'oldest' });
  const stats = computeStudentCaseStats(filtered);
  const mIdx = month && month !== 'all' ? Number(month) - 1 : -1;
  const resolvedPeriod = periodLabel || (
    `${mIdx >= 0 && mIdx < 12 ? AGENDA_MONTH_LABELS[mIdx] : 'Semua Bulan'} ${year && year !== 'all' ? `Tahun ${year}` : ''}`.trim()
  );
  const schoolName = schoolProfile.schoolName || unitLabel;
  const dateNow = formatDateIdReadable(new Date().toISOString().slice(0, 10));
  const nomorLaporan = `421.3/LAP-BK/${String(new Date().getMonth() + 1).padStart(2, '0')}/${new Date().getFullYear()}`;

  const blocks = [
    { type: 'letterKop', school: schoolProfile },
    {
      type: 'letterTitle',
      title: 'LAPORAN BULANAN KASUS & PEMBINAAN PESERTA DIDIK',
      nomor: `Nomor: ${nomorLaporan}`
    },
    {
      type: 'identityTable',
      rows: [
        { label: 'Unit Sekolah', value: `: ${schoolName}` },
        { label: 'Kelas / Lingkup Binaan', value: `: ${classLabel || 'Semua Kelas'}` },
        { label: 'Periode Pelaporan', value: `: ${resolvedPeriod}` },
        { label: 'Pelapor / Penanggung Jawab', value: `: ${reporterName} (${reporterTitle})` }
      ]
    },
    {
      type: 'heading',
      level: 2,
      text: 'A. Ringkasan Rekapitulasi Kasus & Pembinaan'
    },
    {
      type: 'table',
      id: 'tab_rekap_kasus_ringkas',
      caption: `Rekapitulasi Tingkat & Status Kasus (${resolvedPeriod})`,
      headerRow: true,
      rows: [
        ['Total Kasus', 'Tingkat Ringan', 'Tingkat Sedang', 'Tingkat Berat', 'Dalam Penanganan', 'Selesai', 'Ditindaklanjuti Surat'],
        [
          String(stats.total),
          String(stats.ringan),
          String(stats.sedang),
          String(stats.berat),
          String(stats.active),
          String(stats.selesai),
          String(stats.withLetters)
        ]
      ]
    },
    {
      type: 'heading',
      level: 2,
      text: 'B. Rincian Kronologi Kasus & Tindak Lanjut Siswa'
    },
    {
      type: 'table',
      id: 'tab_rincian_kasus',
      caption: `Daftar Kronologi Kasus Siswa (${resolvedPeriod})`,
      headerRow: true,
      rows: [
        ['No', 'Tanggal & Kode', 'Nama & Kelas Siswa', 'Kategori & Tingkat', 'Kronologi & Pembinaan', 'Status & Surat'],
        ...(filtered.length === 0
          ? [['-', '-', 'Tidak ada catatan kasus pada periode ini', '-', 'Kondusif / nihil pelanggaran', 'Nihil']]
          : filtered.map((c, idx) => {
              const sev = getSeverityMeta(c.severity).label;
              const st = getCaseStatusMeta(c.status).label;
              const lettersStr = Array.isArray(c.linkedLetters) && c.linkedLetters.length > 0
                ? c.linkedLetters.map(l => l.nomorSurat || l.title).join('; ')
                : '-';
              const krono = [c.chronology, c.handlingPlan ? `Pembinaan: ${c.handlingPlan}` : '', c.leadershipDirective ? `Ketentuan Pimpinan: ${c.leadershipDirective}` : '']
                .filter(Boolean)
                .join(' | ');
              return [
                String(idx + 1),
                `${formatDateIdReadable(c.incidentDate)} (${c.caseCode || '-'})`,
                `${c.studentName} (${c.studentClass || '-'})`,
                `${c.category || '-'} [${sev}]`,
                krono || '-',
                `${st}${lettersStr !== '-' ? ` · Surat: ${lettersStr}` : ''}`
              ];
            }))
      ]
    }
  ];

  if (String(notes || '').trim()) {
    blocks.push({
      type: 'heading',
      level: 2,
      text: 'C. Catatan Evaluasi & Rekomendasi Wali Kelas'
    });
    blocks.push({
      type: 'paragraph',
      style: 'letterBody',
      text: String(notes).trim()
    });
  }

  blocks.push({
    type: 'paragraph',
    style: 'letterBody',
    text: 'Demikian laporan bulanan catatan kasus dan pembinaan peserta didik ini disampaikan sebagai bahan koordinasi dengan Kepala Sekolah dan Bidang Kesiswaan/BK.'
  });

  blocks.push({
    type: 'letterSignature',
    city: schoolProfile.city || 'Garut',
    date: dateNow,
    title: `${reporterTitle} / Mengetahui ${schoolProfile.principalTitle || 'Kepala Sekolah'}`,
    name: `${reporterName}  |  ${schoolProfile.principalName || 'Dian Nurhamdani, S.Pd.'}`,
    nip: reporterNip && reporterNip !== '-' ? `NIP. ${reporterNip}` : '-'
  });

  return {
    profile: 'suratdinas',
    meta: {
      title: `Laporan Bulanan Kasus Siswa - ${classLabel} (${resolvedPeriod})`,
      author: reporterName,
      nomorSurat: nomorLaporan
    },
    targetUnitId: schoolProfile.unitId || 'smk',
    blocks
  };
}

function cleanCsvCell(v) {
  if (v === null || v === undefined) return '""';
  return `"${String(v).replace(/"/g, '""')}"`;
}

export function buildMonthlyCaseReportCsv(cases = [], { periodLabel = 'Semua Periode', classLabel = 'Semua Kelas', schoolName = 'Al-Hawari' } = {}) {
  const rows = (Array.isArray(cases) ? cases : []).map((c, idx) => [
    idx + 1,
    cleanCsvCell(c.caseCode || '-'),
    cleanCsvCell(c.incidentDate || '-'),
    cleanCsvCell(c.studentName || '-'),
    cleanCsvCell(c.studentNis || '-'),
    cleanCsvCell(c.studentClass || '-'),
    cleanCsvCell(c.unitId === 'smp' ? 'SMP' : 'SMK'),
    cleanCsvCell(c.category || '-'),
    cleanCsvCell(getSeverityMeta(c.severity).label),
    cleanCsvCell(getCaseStatusMeta(c.status).label),
    cleanCsvCell(c.chronology || '-'),
    cleanCsvCell(c.leadershipDirective || '-'),
    cleanCsvCell((c.linkedLetters || []).map(l => l.nomorSurat || l.title).join('; ') || '-')
  ].join(','));

  return '\uFEFF' + [
    `"LAPORAN KASUS & PEMBINAAN SISWA - ${String(schoolName).toUpperCase()}"`,
    `"Kelas: ${classLabel} | Periode: ${periodLabel} | Dicetak: ${new Date().toLocaleString('id-ID')}"`,
    '',
    ['"No"', '"Kode Kasus"', '"Tanggal"', '"Nama Siswa"', '"NIS"', '"Kelas"', '"Unit"', '"Kategori"', '"Tingkat"', '"Status"', '"Kronologi"', '"Ketentuan Pimpinan"', '"Surat Terkait"'].join(','),
    ...rows
  ].join('\r\n');
}

function escHtml(str = '') {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export function buildPrintableMonthlyCaseHtml(cases = [], {
  schoolProfile = {},
  periodLabel = 'Semua Periode',
  classLabel = 'Semua Kelas',
  reporterName = 'Wali Kelas',
  notes = ''
} = {}) {
  const list = Array.isArray(cases) ? cases : [];
  const stats = computeStudentCaseStats(list);
  const schoolName = schoolProfile.schoolName || 'SMK IT Al-Hawari';
  const address = schoolProfile.address || 'Kp. Curug RT/RW 002/006 Desa Cipareuan Kec. Cibiuk Kab. Garut';
  const todayStr = formatDateIdReadable(new Date().toISOString().slice(0, 10));

  return `<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8">
  <title>Laporan Kasus Siswa - ${escHtml(schoolName)}</title>
  <style>
    @page { size: A4 landscape; margin: 1.3cm; }
    body { font-family: "Times New Roman", Georgia, serif; color: #0f172a; margin: 0; font-size: 10pt; line-height: 1.4; }
    .kop { text-align: center; border-bottom: 3px double #0f172a; padding-bottom: 8px; margin-bottom: 12px; }
    .kop h1 { margin: 0; font-size: 14pt; text-transform: uppercase; }
    .kop p { margin: 2px 0 0; font-size: 9.5pt; color: #334155; }
    .title { text-align: center; margin-bottom: 12px; }
    .title h2 { margin: 0; font-size: 12pt; text-decoration: underline; }
    .meta { margin-bottom: 10px; font-size: 9.5pt; }
    table { width: 100%; border-collapse: collapse; margin-top: 6px; font-size: 9pt; }
    th, td { border: 1px solid #475569; padding: 5px 6px; vertical-align: top; text-align: left; }
    th { background: #e2e8f0; text-align: center; font-weight: 700; }
    .sig-wrap { margin-top: 22px; display: flex; justify-content: space-between; page-break-inside: avoid; font-size: 9.5pt; }
    .sig-box { width: 240px; }
  </style>
</head>
<body>
  <div class="kop">
    <h1>${escHtml(schoolName)}</h1>
    <p>${escHtml(address)}</p>
  </div>
  <div class="title">
    <h2>LAPORAN BULANAN KASUS &amp; PEMBINAAN PESERTA DIDIK</h2>
    <div>Lingkup: ${escHtml(classLabel)} &middot; Periode: ${escHtml(periodLabel)}</div>
  </div>
  <div class="meta">
    Total: <strong>${stats.total}</strong> kasus (Ringan: ${stats.ringan}, Sedang: ${stats.sedang}, Berat: ${stats.berat}) &middot;
    Dalam Penanganan: <strong>${stats.active}</strong> &middot; Selesai: <strong>${stats.selesai}</strong>
  </div>
  <table>
    <thead>
      <tr>
        <th style="width:4%">No</th>
        <th style="width:12%">Tanggal / Kode</th>
        <th style="width:16%">Siswa &amp; Kelas</th>
        <th style="width:13%">Kategori &amp; Tingkat</th>
        <th style="width:33%">Kronologi &amp; Pembinaan</th>
        <th style="width:12%">Ketentuan Pimpinan</th>
        <th style="width:10%">Status</th>
      </tr>
    </thead>
    <tbody>
      ${list.length === 0
        ? '<tr><td colspan="7" style="text-align:center; padding:14px;">Tidak ada catatan kasus pada periode ini.</td></tr>'
        : list.map((c, idx) => `
          <tr>
            <td style="text-align:center">${idx + 1}</td>
            <td><strong>${escHtml(c.caseCode || '-')}</strong><br>${escHtml(formatDateIdReadable(c.incidentDate))}</td>
            <td><strong>${escHtml(c.studentName)}</strong><br>${escHtml(c.studentClass || '-')}</td>
            <td>${escHtml(c.category || '-')}<br><strong>[${escHtml(getSeverityMeta(c.severity).label)}]</strong></td>
            <td>${escHtml(c.chronology || '-')}${c.handlingPlan ? `<br><em>Pembinaan: ${escHtml(c.handlingPlan)}</em>` : ''}</td>
            <td>${escHtml(c.leadershipDirective || '-')}</td>
            <td>${escHtml(getCaseStatusMeta(c.status).label)}</td>
          </tr>
        `).join('')}
    </tbody>
  </table>
  ${String(notes || '').trim() ? `<p style="margin-top:10px;"><strong>Catatan Wali Kelas:</strong> ${escHtml(notes)}</p>` : ''}
  <div class="sig-wrap">
    <div class="sig-box">
      Mengetahui,<br>
      ${escHtml(schoolProfile.principalTitle || 'Kepala Sekolah')},<br><br><br><br>
      <strong><u>${escHtml(schoolProfile.principalName || 'Dian Nurhamdani, S.Pd.')}</u></strong>
    </div>
    <div class="sig-box">
      ${escHtml(schoolProfile.city || 'Garut')}, ${escHtml(todayStr)}<br>
      Wali Kelas / Pelapor,<br><br><br><br>
      <strong><u>${escHtml(reporterName)}</u></strong>
    </div>
  </div>
</body>
</html>`;
}
