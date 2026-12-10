/**
 * numbering.js - Sistem Penomoran Surat Otomatis Administrasi Sekolah
 * Mendukung pola penomoran dinamis, konversi bulan Romawi, dan counter per tahun.
 */

// Konversi angka bulan (1-12) ke angka Romawi baku surat dinas
const ROMAN_MONTHS = ['', 'I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'];

/**
 * Mengonversi bulan menjadi angka Romawi
 * @param {number|string} month 1 - 12
 * @returns {string} Contoh: 'XI'
 */
export function toRomanMonth(month) {
  const m = parseInt(month, 10);
  return ROMAN_MONTHS[m] || 'I';
}

/**
 * Format angka urut dengan padding nol di depan
 * @param {number} num 
 * @param {number} padLength Default 3 (contoh: 1 -> "001", 85 -> "085")
 * @returns {string}
 */
export function formatSequenceNumber(num, padLength = 3) {
  return String(num).padStart(padLength, '0');
}

/**
 * Kode Klasifikasi Baku Arsip Surat Dinas Pendidikan (Permendagri / Kemendikbudristek)
 */
export const LETTER_CLASSIFICATION_CODES = {
  surat_keterangan: '421.3', // Kesiswaan (421.2 SMP / 421.3 SMK)
  surat_undangan: '005',     // Undangan Dinas
  surat_tugas: '421.3',      // Penugasan Dinas (421.2 SMP / 421.3 SMK)
  surat_dispensasi: '421.3', // Kesiswaan
  surat_pemberitahuan: '421',// Umum Pendidikan
  surat_permohonan: '028',   // Permohonan
  berita_acara: '000.5',     // Berita Acara
  notulen_rapat: '005.1',    // Notulen
  daftar_hadir: '005.2',     // Daftar Hadir
  sertifikat: '421.4',       // Piagam / Sertifikat
  surat_pip: '421.3',        // Keterangan / Rekomendasi PIP & KIP
  surat_beasiswa: '421.3',   // Beasiswa & Bantuan Siswa
  surat_mutasi: '421.3',     // Mutasi / Pindah Siswa
  surat_ppdb: '421.3',       // SPMB / PPDB
  surat_skl: '421.3',        // Surat Keterangan Lulus
  surat_skkb: '421.3',       // Surat Keterangan Kelakuan Baik
  surat_izin: '421.3',       // Surat Izin Kegiatan / Orang Tua
  surat_peringatan: '421.3', // Surat Peringatan / Pembinaan Siswa
  surat_keputusan: '421',    // Keputusan Kepala Sekolah (SK)
  surat_rekomendasi: '421.3',// Rekomendasi / Pengantar
  surat_pkl: '421.5',        // Prakerin / PKL / Hubin
  surat_kurikulum: '421.1',  // Kurikulum & Akademik
  surat_kesiswaan: '421.3',  // Bidang Kesiswaan / OSIS
  surat_sppd: '090',         // Perjalanan Dinas (SPPD)
  surat_kepegawaian: '800',  // Kepegawaian / GTK / PTK
  surat_bos: '900',          // Keuangan Dana BOS / BOP
  surat_keuangan: '900',     // Keuangan / Tagihan / SPP
  surat_kwitansi: '900',     // Kwitansi / Bukti Pembayaran
  surat_sarpras: '020',      // Sarana & Prasarana / Inventaris
  surat_mou: '421',          // Kerja Sama / MoU
  surat_humas: '421',        // Hubungan Masyarakat / Mitra
  surat_yayasan: '421',      // Yayasan / Komite Sekolah
  surat_laporan: '421',      // Laporan Kegiatan / LPJ
  surat_proposal: '421',     // Proposal Kegiatan / Bantuan
  surat_sop: '060'           // SOP / Pedoman Operasional
};

export const LETTER_TYPE_GROUPS = [
  'Kesiswaan & Beasiswa',
  'Kurikulum & Akademik',
  'Kepegawaian & Dinas',
  'Keuangan & Sarpras',
  'Pimpinan & Yayasan',
  'Tata Usaha & Umum',
  'Humas & Dokumen Resmi'
];

/**
 * Kode Jenis & Unit Surat Sekolah Lengkap (Format baku: "{kode}/{urut}/{jenis}.{schoolCode}/{bulanRomawi}/{tahun}")
 */
export const LETTER_TYPE_CODES = {
  // === 14 KODE UTAMA (TERJAGA KOMPATIBILITAS) ===
  UND:  { code: 'UND',  prefix: '005',   group: 'Tata Usaha & Umum',     label: 'Surat Undangan (UND)',                     defaultPerihal: 'Undangan Rapat' },
  TU:   { code: 'TU',   prefix: '421',   group: 'Tata Usaha & Umum',     label: 'Surat Tata Usaha / Administrasi (TU)',      defaultPerihal: 'Administrasi Tata Usaha' },
  KEP:  { code: 'KEP',  prefix: '421',   group: 'Pimpinan & Yayasan',    label: 'Surat Kepala Sekolah / SK (KEP)',           defaultPerihal: 'Keputusan Kepala Sekolah' },
  KET:  { code: 'KET',  prefix: '421.3', group: 'Kesiswaan & Beasiswa',  label: 'Surat Keterangan Siswa/Guru (KET)',         defaultPerihal: 'Keterangan Siswa Aktif' },
  ST:   { code: 'ST',   prefix: '421.3', group: 'Kepegawaian & Dinas',   label: 'Surat Tugas / Penugasan (ST)',              defaultPerihal: 'Penugasan Dinas' },
  PGL:  { code: 'PGL',  prefix: '421.3', group: 'Kesiswaan & Beasiswa',  label: 'Surat Panggilan Ortu / Siswa (PGL)',        defaultPerihal: 'Panggilan Orang Tua / Wali Siswa' },
  PBR:  { code: 'PBR',  prefix: '421',   group: 'Tata Usaha & Umum',     label: 'Surat Pemberitahuan / Edaran (PBR)',        defaultPerihal: 'Pemberitahuan Kegiatan Sekolah' },
  PRM:  { code: 'PRM',  prefix: '028',   group: 'Tata Usaha & Umum',     label: 'Surat Permohonan (PRM)',                    defaultPerihal: 'Permohonan Kerjasama / Izin' },
  DISP: { code: 'DISP', prefix: '421.3', group: 'Kesiswaan & Beasiswa',  label: 'Surat Dispensasi (DISP)',                   defaultPerihal: 'Dispensasi Kegiatan Siswa' },
  BA:   { code: 'BA',   prefix: '000.5', group: 'Tata Usaha & Umum',     label: 'Berita Acara (BA)',                         defaultPerihal: 'Berita Acara' },
  REK:  { code: 'REK',  prefix: '421.3', group: 'Kesiswaan & Beasiswa',  label: 'Surat Rekomendasi / Pengantar (REK)',       defaultPerihal: 'Rekomendasi' },
  PKL:  { code: 'PKL',  prefix: '421.5', group: 'Kurikulum & Akademik',  label: 'Surat Prakerin / PKL / Hubin (PKL)',        defaultPerihal: 'Praktik Kerja Lapangan (PKL)' },
  KUR:  { code: 'KUR',  prefix: '421.1', group: 'Kurikulum & Akademik',  label: 'Surat Bidang Kurikulum (KUR)',              defaultPerihal: 'Kegiatan Akademik & Kurikulum' },
  KES:  { code: 'KES',  prefix: '421.3', group: 'Kesiswaan & Beasiswa',  label: 'Surat Bidang Kesiswaan / OSIS (KES)',       defaultPerihal: 'Kegiatan Kesiswaan' },

  // === 23 KODE LENGKAP ADMINISTRASI SEKOLAH (PIP, MUTASI, PPDB, KEUANGAN, GTK, DLL) ===
  PIP:  { code: 'PIP',  prefix: '421.3', group: 'Kesiswaan & Beasiswa',  label: 'Surat Keterangan PIP / KIP (PIP)',          defaultPerihal: 'Keterangan Penerima / Aktivasi PIP' },
  BEAS: { code: 'BEAS', prefix: '421.3', group: 'Kesiswaan & Beasiswa',  label: 'Surat Beasiswa / Bantuan Siswa (BEAS)',     defaultPerihal: 'Rekomendasi / Keterangan Beasiswa' },
  MUT:  { code: 'MUT',  prefix: '421.3', group: 'Kesiswaan & Beasiswa',  label: 'Surat Pindah / Mutasi Siswa (MUT)',         defaultPerihal: 'Keterangan Pindah / Mutasi Siswa' },
  PPDB: { code: 'PPDB', prefix: '421.3', group: 'Kesiswaan & Beasiswa',  label: 'Surat PPDB / SPMB (PPDB)',                  defaultPerihal: 'Penerimaan Peserta Didik Baru (SPMB/PPDB)' },
  SKL:  { code: 'SKL',  prefix: '421.3', group: 'Kurikulum & Akademik',  label: 'Surat Keterangan Lulus (SKL)',              defaultPerihal: 'Keterangan Lulus Peserta Didik' },
  SKKB: { code: 'SKKB', prefix: '421.3', group: 'Kesiswaan & Beasiswa',  label: 'Surat Keterangan Kelakuan Baik (SKKB)',     defaultPerihal: 'Keterangan Berkelakuan Baik' },
  IZIN: { code: 'IZIN', prefix: '421.3', group: 'Kesiswaan & Beasiswa',  label: 'Surat Izin Kegiatan / Orang Tua (IZIN)',    defaultPerihal: 'Izin Kegiatan / Perizinan' },
  SP:   { code: 'SP',   prefix: '421.3', group: 'Kesiswaan & Beasiswa',  label: 'Surat Peringatan / Pembinaan (SP)',         defaultPerihal: 'Peringatan / Pembinaan Disiplin' },
  SPPD: { code: 'SPPD', prefix: '090',   group: 'Kepegawaian & Dinas',   label: 'Surat Perintah Perjalanan Dinas (SPPD)',    defaultPerihal: 'Perjalanan Dinas' },
  GTK:  { code: 'GTK',  prefix: '800',   group: 'Kepegawaian & Dinas',   label: 'Surat Kepegawaian / GTK (GTK)',             defaultPerihal: 'Administrasi Guru & Tenaga Kependidikan' },
  BOS:  { code: 'BOS',  prefix: '900',   group: 'Keuangan & Sarpras',    label: 'Surat Keuangan / Dana BOS & BOP (BOS)',     defaultPerihal: 'Pengelolaan & Pelaporan Dana BOS' },
  KEU:  { code: 'KEU',  prefix: '900',   group: 'Keuangan & Sarpras',    label: 'Surat Keuangan / Tagihan / SPP (KEU)',      defaultPerihal: 'Pemberitahuan / Administrasi Keuangan' },
  KWT:  { code: 'KWT',  prefix: '900',   group: 'Keuangan & Sarpras',    label: 'Kwitansi / Bukti Pembayaran (KWT)',         defaultPerihal: 'Bukti Pembayaran / Kwitansi' },
  SAR:  { code: 'SAR',  prefix: '020',   group: 'Keuangan & Sarpras',    label: 'Surat Sarana & Prasarana (SAR)',            defaultPerihal: 'Inventaris & Sarana Prasarana' },
  MOU:  { code: 'MOU',  prefix: '421',   group: 'Humas & Dokumen Resmi', label: 'Surat Perjanjian / MoU Kerja Sama (MOU)',   defaultPerihal: 'Nota Kesepahaman / Kerja Sama' },
  HUM:  { code: 'HUM',  prefix: '421',   group: 'Humas & Dokumen Resmi', label: 'Surat Hubungan Masyarakat / Mitra (HUM)',   defaultPerihal: 'Hubungan Masyarakat & Mitra' },
  YYS:  { code: 'YYS',  prefix: '421',   group: 'Pimpinan & Yayasan',    label: 'Surat Yayasan / Komite Sekolah (YYS)',      defaultPerihal: 'Koordinasi Yayasan & Komite' },
  NOT:  { code: 'NOT',  prefix: '005.1', group: 'Tata Usaha & Umum',     label: 'Notulen Rapat (NOT)',                       defaultPerihal: 'Notulen Rapat Dinas' },
  DH:   { code: 'DH',   prefix: '005.2', group: 'Tata Usaha & Umum',     label: 'Daftar Hadir Rapat / Kegiatan (DH)',        defaultPerihal: 'Daftar Hadir Kegiatan' },
  SERT: { code: 'SERT', prefix: '421.4', group: 'Kurikulum & Akademik',  label: 'Sertifikat / Piagam Penghargaan (SERT)',    defaultPerihal: 'Piagam / Sertifikat Penghargaan' },
  LAP:  { code: 'LAP',  prefix: '421',   group: 'Humas & Dokumen Resmi', label: 'Laporan Kegiatan / LPJ (LAP)',              defaultPerihal: 'Laporan Pertanggungjawaban Kegiatan' },
  PROP: { code: 'PROP', prefix: '421',   group: 'Humas & Dokumen Resmi', label: 'Proposal Kegiatan / Bantuan (PROP)',        defaultPerihal: 'Proposal Kegiatan Sekolah' },
  SOP:  { code: 'SOP',  prefix: '060',   group: 'Humas & Dokumen Resmi', label: 'SOP / Pedoman Operasional (SOP)',           defaultPerihal: 'Standar Operasional Prosedur' }
};

/**
 * Daftar preset pola penomoran surat siap pakai untuk Profil Sekolah
 */
export function getNumberingPatternPresets(schoolCode = 'SMKITA') {
  const cleanCode = String(schoolCode || 'SMKITA').toUpperCase();
  return [
    {
      id: 'resmi-lengkap',
      label: 'Resmi Lengkap (Klasifikasi + Jenis)',
      pattern: `{kode}/{urut}/{jenis}.${cleanCode}/{bulanRomawi}/{tahun}`,
      description: 'Menyertakan kode klasifikasi dinas + jenis surat (disarankan).'
    },
    {
      id: 'standar-dinas',
      label: 'Standar Dinas (Klasifikasi + Unit)',
      pattern: `{kode}/{urut}/${cleanCode}/{bulanRomawi}/{tahun}`,
      description: 'Format ringkas klasik tanpa sub-kode jenis surat.'
    },
    {
      id: 'ringkas-internal',
      label: 'Ringkas Internal (Urut + Jenis)',
      pattern: `{urut}/{jenis}.${cleanCode}/{bulanRomawi}/{tahun}`,
      description: 'Cocok untuk surat internal harian tanpa awalan klasifikasi.'
    },
    {
      id: 'numerik-bulan',
      label: 'Numerik Bulan (Bulan 2 Digit)',
      pattern: `{kode}/{urut}/{jenis}.${cleanCode}/{bulan}/{tahun}`,
      description: 'Memakai angka bulan (01-12) alih-alih angka Romawi.'
    }
  ];
}

const UNIT_AWARE_421_CODES = new Set([
  'KET', 'ST', 'PIP', 'BEAS', 'MUT', 'PPDB', 'SKL', 'SKKB', 'DISP', 'PGL', 'KES', 'IZIN', 'SP', 'REK'
]);

/**
 * Mendeteksi kode jenis surat (PIP, MUT, PPDB, SKL, SKKB, BOS, KEU, ST, KET, UND, dll.)
 * secara otomatis dari teks perintah, judul surat, atau perihal.
 * Urutan pengecekan disusun dari kode paling spesifik sebelum kode umum (seperti KET/KEP).
 * @param {string} text
 * @returns {string} Kode jenis surat (contoh: 'PIP', 'UND', 'TU', 'KEP', dll.)
 */
export function detectLetterTypeCode(text = '') {
  const s = String(text || '').replace(/_/g, ' ').toLowerCase();

  // Beasiswa / PIP / KIP (harus dicek sebelum KET agar "Surat Keterangan Siswa Aktif PIP" -> PIP)
  if (/\bpip\b|program\s+indonesia\s+pintar|\bkip\b|kartu\s+indonesia\s+pintar|pencairan\s+pip|aktivasi\s+pip|rekening\s+pip|\bkode\s+pip\b/i.test(s)) {
    return 'PIP';
  }
  if (/\bbeasiswa\b|\bbantuan\s+pendidikan\b|\bsiswa\s+kurang\s+mampu\b|\bketerangan\s+tidak\s+mampu\b|\bsktm\b/i.test(s)) {
    return 'BEAS';
  }
  if (/\bmutasi\b|\bpindah\s+sekolah\b|\bpindah\s+siswa\b|\bkeluar\s+sekolah\b|\bmasuk\s+mutasi\b/i.test(s)) {
    return 'MUT';
  }
  if (/\bppdb\b|\bspmb\b|penerimaan\s+peserta\s+didik|daftar\s+ulang\s+siswa\s+baru|pendaftaran\s+siswa\s+baru/i.test(s)) {
    return 'PPDB';
  }
  if (/\bskl\b|keterangan\s+lulus|surat\s+kelulusan/i.test(s)) {
    return 'SKL';
  }
  if (/\bskkb\b|kelakuan\s+baik|berkelakuan\s+baik/i.test(s)) {
    return 'SKKB';
  }

  // Surat Tugas (ST) dicek sebelum SPPD agar "Surat Tugas + SPPD" tetap berkode ST
  if (/\bsurat\s+tugas\b|\bmenugaskan\b|\bpenugasan\b|\bbimtek\b|\bdelegasi\b/i.test(s)) {
    return 'ST';
  }
  if (/\bsppd\b|perjalanan\s+dinas/i.test(s)) {
    return 'SPPD';
  }

  if (/\bundangan\b|\bmengundang\b|\brapat\s+pleno\b|\brapat\s+dinas\b|\brapat\s+orang\s+tua\b|\brapat\s+komite\b/i.test(s)) {
    return 'UND';
  }
  if (/\bnotulen\b|\bnotulensi\b|\bhasil\s+rapat\b/i.test(s)) {
    return 'NOT';
  }
  if (/\bdaftar\s+hadir\b|\bpresensi\s+rapat\b|\babsensi\s+kegiatan\b/i.test(s)) {
    return 'DH';
  }
  if (/\bberita\s+acara\b|\bserah\s+terima\b/i.test(s)) {
    return 'BA';
  }

  // Keuangan & Sarpras (namun hormati jika judul eksplisit "Surat Pemberitahuan ..." -> PBR)
  if (/\bsurat\s+(?:pemberitahuan|edaran)\b/i.test(s)) {
    return 'PBR';
  }
  if (/\bdana\s+bos\b|\bbosp\b|\bbop\b|\brkas\b|\blpj\s+bos\b|\bspj\s+bos\b|\bkode\s+bos\b/i.test(s)) {
    return 'BOS';
  }
  if (/\bkwitansi\b|\bkuitansi\b|\bbukti\s+pembayaran\b|\btanda\s+terima\s+uang\b/i.test(s)) {
    return 'KWT';
  }
  if (/\btagihan\b|\bspp\b|\btunggakan\b|\bbiaya\s+sekolah\b|\bkeuangan\b|\buang\s+bangunan\b|\biuran\b|\bkode\s+keu\b/i.test(s)) {
    return 'KEU';
  }
  if (/\bsarpras\b|\bsarana\b|\bprasarana\b|\binventaris\b|\bpengadaan\s+barang\b|\bpeminjaman\s+alat\b|\bruang\s+lab\b/i.test(s)) {
    return 'SAR';
  }
  if (/\bkepegawaian\b|\bgtk\b|\bptk\b|\bcuti\s+guru\b|\bsk\s+gty\b|\bsk\s+gtt\b|\bpembagian\s+jam\s+mengajar\b|\bkode\s+gtk\b/i.test(s)) {
    return 'GTK';
  }

  // Humas, Kerja Sama & Dokumen Proyek
  if (/\bmou\b|nota\s+kesepahaman|perjanjian\s+kerja\s*sama|\bpks\b/i.test(s)) {
    return 'MOU';
  }
  if (/\bsertifikat\b|\bpiagam\b|\bpenghargaan\b/i.test(s)) {
    return 'SERT';
  }
  if (/\bproposal\b/i.test(s)) {
    return 'PROP';
  }
  if (/\blaporan\b|\blpj\b/i.test(s)) {
    return 'LAP';
  }
  if (/\bsop\b|standar\s+operasional|pedoman\s+operasional/i.test(s)) {
    return 'SOP';
  }
  if (/\byayasan\b|\bkomite\s+sekolah\b|\bpengurus\s+yayasan\b|\bkode\s+yys\b/i.test(s)) {
    return 'YYS';
  }
  if (/\bhumas\b|hubungan\s+masyarakat|\bkemitraan\b|\bkode\s+hum\b/i.test(s)) {
    return 'HUM';
  }

  if (/\btata\s+usaha\b|\bdari\s+tu\b|\bstaf\s+tu\b|\bka\.?\s*tu\b|\badministrasi\s+tu\b|\bkode\s+tu\b/i.test(s)) {
    return 'TU';
  }
  if (/\bkeputusan\b|\bsk\s+kepala\b|\bkepala\s+sekolah\b|\bkebijakan\s+kepala\b|\bpengangkatan\b|\bpenetapan\b|\bkode\s+kep\b/i.test(s) && !/\bmenerangkan\s+bahwa\b/i.test(s)) {
    return 'KEP';
  }
  if (/\bpanggilan\b|\bmemanggil\b|\bkonseling\b|\bbimbingan\s+konseling\b/i.test(s)) {
    return 'PGL';
  }
  if (/\bsurat\s+peringatan\b|\bsp\s*[123]\b|\bpelanggaran\s+tata\s+tertib\b|\bpembinaan\s+disiplin\b/i.test(s)) {
    return 'SP';
  }
  if (/\bdispensasi\b|\bizin\s+tidak\s+mengikuti\b|\bizin\s+lomba\b/i.test(s)) {
    return 'DISP';
  }
  if (/\bsurat\s+izin\b|\bizin\s+orang\s+tua\b|\bizin\s+kegiatan\b|\bizin\s+studi\b|\bizin\s+keluar\b/i.test(s)) {
    return 'IZIN';
  }
  if (/\bpemberitahuan\b|\bedaran\b|\bpengumuman\b|\blibur\b|\binfo\s+kegiatan\b/i.test(s)) {
    return 'PBR';
  }
  if (/\bpermohonan\b|\bpengajuan\b|\bmemohon\b|\bbantuan\b|\baudiensi\b|\bnarasumber\b/i.test(s)) {
    return 'PRM';
  }
  if (/\brekomendasi\b|\bpengantar\b/i.test(s)) {
    return 'REK';
  }
  if (/\bprakerin\b|\bpkl\b|\bpraktik\s+kerja\b|\bmagang\b|\bhubin\b|\bdudi\b/i.test(s)) {
    return 'PKL';
  }
  if (/\bkurikulum\b|\bujian\b|\bpenilaian\s+akhir\b|\bpas\b|\bpat\b|\bakademik\b/i.test(s)) {
    return 'KUR';
  }
  if (/\bkesiswaan\b|\bosis\b|\bekstrakurikuler\b|\bpramuka\b|\bldks\b/i.test(s)) {
    return 'KES';
  }
  if (/\bketerangan\b|\bsiswa\s+aktif\b|\bbebas\s+pustaka\b/i.test(s)) {
    return 'KET';
  }

  return 'KEP';
}

/**
 * Mengambil awalan kode klasifikasi berdasarkan jenis surat dan kode unit sekolah (421.2 SMP / 421.3 SMK untuk kode kesiswaan & penugasan)
 */
export function getUnitAwarePrefix(typeCode = 'KET', schoolCode = 'SMKITA') {
  const code = String(typeCode || 'KET').toUpperCase();
  const normalizedSchoolCode = String(schoolCode || 'SMKITA').toUpperCase();
  if (UNIT_AWARE_421_CODES.has(code)) {
    if (normalizedSchoolCode === 'SMPITA') return '421.2';
    if (normalizedSchoolCode === 'SMKITA') return '421.3';
  }
  return LETTER_TYPE_CODES[code]?.prefix || '421';
}

/**
 * Mengganti awalan kode lama "800" pada Surat Tugas (ST) menjadi 421.2 (SMP) atau 421.3 (SMK)
 */
export function normalizeLegacySuratTugasNomor(rawText = '', fallbackUnitId = '') {
  const input = String(rawText ?? '');
  if (!input || !/\b800\b/.test(input)) return input;
  return input.replace(
    /\b800(\s*\/\s*[^\/\s<>\r\n]+\s*\/\s*ST[.\s\/-]*([A-Z0-9_-]+)[^\s<>\r\n]*)/gi,
    (full, rest, unitToken) => {
      const tokenUpper = String(unitToken || '').toUpperCase();
      const isSmp = tokenUpper.includes('SMP') || String(fallbackUnitId || '').toLowerCase() === 'smp';
      return `${isSmp ? '421.2' : '421.3'}${rest}`;
    }
  );
}

/**
 * Memeriksa apakah pola penomoran masih sama persis dengan default bawaan lama (belum dikustomisasi pengguna).
 * Bila pengguna mengedit pola (mis. mengubah 421.2 -> 421.3, mengganti SMPITA -> SMP-SMK, atau menambah {jenis}),
 * fungsi ini mengembalikan false sehingga sistem memakai pola kustom pengguna secara penuh.
 */
export function isUntouchedLegacyDefaultPattern(pattern = '', schoolCode = 'SMKITA') {
  const trimmed = String(pattern || '').trim();
  if (!trimmed) return true;
  const upperSchool = String(schoolCode || 'SMKITA').toUpperCase();
  if (upperSchool === 'SMPITA') {
    return trimmed === '421.2/{urut}/SMPITA/{bulanRomawi}/{tahun}';
  }
  if (upperSchool === 'SMKITA') {
    return trimmed === '421.3/{urut}/SMKITA/{bulanRomawi}/{tahun}';
  }
  return false;
}

/**
 * Menyusun nomor surat berurutan resmi sekolah.
 * Bila `numberingPattern` sudah dikustomisasi di Pengaturan Profil Sekolah (atau `numberingPatternCustomized === true`),
 * nomor surat otomatis mengikuti pola kustom tersebut melalui `generateLetterNumber`.
 * Format fallback bawaan: "{prefix}/{urut}/{kodeJenis}.{schoolCode}/{bulanRomawi}/{tahun}"
 */
export function buildOrderedNomorSurat({
  typeCode = 'KET',
  sequenceNumber = 1,
  schoolCode = 'SMKITA',
  date = new Date(),
  numberingPattern = '',
  numberingPatternCustomized = false
} = {}) {
  const d = date instanceof Date && !isNaN(date.getTime()) ? date : new Date();
  const code = String(typeCode || 'KET').toUpperCase();
  const normalizedSchoolCode = String(schoolCode || 'SMKITA').toUpperCase();
  const seq = Math.max(1, Number(sequenceNumber) || 1);
  const customPat = String(numberingPattern || '').trim();
  if (customPat && (numberingPatternCustomized === true || !isUntouchedLegacyDefaultPattern(customPat, normalizedSchoolCode))) {
    return generateLetterNumber({
      pattern: customPat,
      counter: seq,
      typeCode: code,
      schoolCode: normalizedSchoolCode,
      date: d,
      padLength: 3
    });
  }
  const prefix = getUnitAwarePrefix(code, normalizedSchoolCode);
  const urut = formatSequenceNumber(seq, 3);
  const romanMonth = toRomanMonth(d.getMonth() + 1);
  const year = d.getFullYear().toString();
  return `${prefix}/${urut}/${code}.${normalizedSchoolCode}/${romanMonth}/${year}`;
}

/**
 * Memformat atau menormalisasi nomor surat agar selalu menyertakan kode jenis surat yang tepat
 * dan mengikuti nomor urut berurutan bila tersedia.
 * Contoh hasil: "005/001/UND.SMKITA/XI/2026", "421.3/001/KET.SMKITA/XI/2026"
 * @param {object} params
 * @param {string} [params.rawNomor] Nomor surat dari input / AI
 * @param {string} [params.contextText] Teks judul / prompt / perihal untuk deteksi otomatis kode
 * @param {string} [params.forcedTypeCode] Kode jenis surat spesifik bila dipilih langsung (mis. 'UND', 'TU', 'KEP')
 * @param {number|null} [params.sequenceNumber] Nomor urut resmi berikutnya (jika diisi, angka urut disamakan)
 * @param {string} [params.schoolCode='SMKITA'] Kode sekolah baku
 * @param {Date} [params.date]
 * @param {string} [params.numberingPattern=''] Pola kustom dari Pengaturan Profil Sekolah
 * @param {boolean} [params.numberingPatternCustomized=false] Penanda pola kustom aktif
 * @returns {string} Nomor surat lengkap (tanpa awalan "Nomor: ")
 */
export function formatSmartNomorSurat({
  rawNomor = '',
  contextText = '',
  forcedTypeCode = '',
  sequenceNumber = null,
  schoolCode = 'SMKITA',
  date = new Date(),
  numberingPattern = '',
  numberingPatternCustomized = false
} = {}) {
  const d = date instanceof Date && !isNaN(date.getTime()) ? date : new Date();
  const typeCode = (forcedTypeCode || detectLetterTypeCode(`${contextText} ${rawNomor}`)).toUpperCase();
  const clean = String(rawNomor || '').trim().replace(/^(nomor|no\.?)\s*:\s*/i, '').trim();

  // Jika sequenceNumber diberikan (mode otomatis berurutan), langsung gunakan format standar / pola kustom tersusun
  if (sequenceNumber !== null && sequenceNumber !== undefined && !isNaN(Number(sequenceNumber))) {
    return buildOrderedNomorSurat({
      typeCode,
      sequenceNumber: Number(sequenceNumber),
      schoolCode,
      date: d,
      numberingPattern,
      numberingPatternCustomized
    });
  }

  // Jika kosong atau masih placeholder, rakit nomor surat baru sesuai kode jenis mulai 001
  if (!clean || clean === '-' || /\[.*\]/.test(clean)) {
    return buildOrderedNomorSurat({
      typeCode,
      sequenceNumber: 1,
      schoolCode,
      date: d,
      numberingPattern,
      numberingPatternCustomized
    });
  }

  // Normalisasi variasi kode sekolah lama (SMKIT, SMKS.IT-AH, SMKITA, SMPIT, SMPITA, dll) menjadi kode sekolah aktif
  let normalizedSchool = clean.replace(/\b(SMKS\.?IT-?AH|SMK-?IT|SMKIT|SMKITA|SMP\.?IT-?AH|SMP-?IT|SMPIT|SMPITA)\b/gi, schoolCode);
  const upperSchool = String(schoolCode || '').toUpperCase();
  const unitAwarePattern = Array.from(UNIT_AWARE_421_CODES).sort((a, b) => b.length - a.length).join('|');
  const isUnitAware421 = UNIT_AWARE_421_CODES.has(typeCode)
    || new RegExp(`\\b(?:${unitAwarePattern})[.\/-]`, 'i').test(normalizedSchool);
  if (upperSchool === 'SMPITA' && isUnitAware421) {
    normalizedSchool = normalizedSchool.replace(/^(421\.3|800)(?=\s*\/)/, '421.2');
  } else if (upperSchool === 'SMKITA' && isUnitAware421) {
    normalizedSchool = normalizedSchool.replace(/^(421\.2|800)(?=\s*\/)/, '421.3');
  }

  // Cek apakah sudah memiliki format {KODE}.{SCHOOL} atau {KODE}/{SCHOOL}
  const knownCodesPattern = [...Object.keys(LETTER_TYPE_CODES)]
    .sort((a, b) => b.length - a.length)
    .join('|');
  const hasTypeDotSchool = new RegExp(`\\b(${knownCodesPattern})[\\.\\/-]${schoolCode}\\b`, 'i');

  if (hasTypeDotSchool.test(normalizedSchool)) {
    if (forcedTypeCode) {
      return normalizedSchool.replace(hasTypeDotSchool, `${typeCode}.${schoolCode}`);
    }
    return normalizedSchool.replace(hasTypeDotSchool, (m, c) => `${c.toUpperCase()}.${schoolCode}`);
  }

  // Jika ada SMKITA tapi belum ada kode jenis di depannya
  if (new RegExp(`\\b${schoolCode}\\b`, 'i').test(normalizedSchool)) {
    return normalizedSchool.replace(new RegExp(`\\b${schoolCode}\\b`, 'i'), `${typeCode}.${schoolCode}`);
  }

  return buildOrderedNomorSurat({
    typeCode,
    sequenceNumber: 1,
    schoolCode,
    date: d,
    numberingPattern,
    numberingPatternCustomized
  });
}

/**
 * Menghasilkan nomor surat berdasarkan pola profil sekolah dan counter
 * @param {object} params
 * @param {string} [params.pattern] Pola nomor surat, contoh: '{kode}/{urut}/{jenis}.SMKITA/{bulanRomawi}/{tahun}'
 * @param {number} params.counter Nomor urut (integer)
 * @param {string} [params.templateId] ID template surat untuk mengambil kode klasifikasi
 * @param {string} [params.typeCode] Kode jenis surat eksplisit (mis. 'PIP', 'ST', 'UND')
 * @param {string} [params.schoolCode] Kode sekolah unit (mis. 'SMKITA' atau 'SMPITA')
 * @param {Date|string} [params.date] Tanggal surat
 * @param {number} [params.padLength=3] Jumlah digit padding
 * @returns {string} Nomor surat siap pakai
 */
export function generateLetterNumber({
  pattern = '421.3/{urut}/SMKITA/{bulanRomawi}/{tahun}',
  counter = 1,
  templateId = 'surat_keterangan',
  typeCode = '',
  schoolCode = '',
  date = new Date(),
  padLength = 3
}) {
  const d = date instanceof Date ? date : new Date(date);
  const validDate = isNaN(d.getTime()) ? new Date() : d;

  const year = validDate.getFullYear().toString();
  const monthNum = validDate.getMonth() + 1;
  const romanMonth = toRomanMonth(monthNum);
  const paddedMonth = String(monthNum).padStart(2, '0');
  const formattedUrut = formatSequenceNumber(counter, padLength);
  const normalizedTpl = String(templateId || '').toLowerCase();
  const isSmpPattern = /\bSMPITA\b|\bSMP\b/i.test(pattern);
  const effectiveSchoolCode = String(
    schoolCode || (isSmpPattern ? 'SMPITA' : 'SMKITA')
  ).toUpperCase();
  const resolvedTypeCode = String(typeCode || detectLetterTypeCode(templateId)).toUpperCase();
  const letterCode = typeCode
    ? getUnitAwarePrefix(resolvedTypeCode, effectiveSchoolCode)
    : ((normalizedTpl === 'surat_tugas' || normalizedTpl === 'surat_keterangan') && isSmpPattern
        ? '421.2'
        : (LETTER_CLASSIFICATION_CODES[templateId] || getUnitAwarePrefix(resolvedTypeCode, effectiveSchoolCode) || '421'));

  let result = String(pattern || '{kode}/{urut}/{jenis}.{school}/{bulanRomawi}/{tahun}');
  result = result.replace(/\{urut\}/g, formattedUrut);
  result = result.replace(/\{kode\}/g, letterCode);
  result = result.replace(/\{jenis\}/g, resolvedTypeCode);
  result = result.replace(/\{school\}/g, effectiveSchoolCode);
  result = result.replace(/\{bulanRomawi\}/g, romanMonth);
  result = result.replace(/\{bulan\}/g, paddedMonth);
  result = result.replace(/\{tahun\}/g, year);

  return result;
}

