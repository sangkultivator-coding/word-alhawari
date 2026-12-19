/**
 * state.js - Reactive State Store & IndexedDB Persistence
 * Mendukung penyimpanan Profil Sekolah, Form Surat Aktif, Gudang API Multi-Provider,
 * Gudang Galeri Kop Surat, Skala Zoom Kanvas, dan Riwayat Undo/Redo.
 */

import {
  DEFAULT_SCHOOL_PROFILE,
  adaptDocumentModelForUnit,
  adaptTextForSchoolUnit,
  getDefaultSchoolProfileForUnit,
  getSchoolCodeFromProfile,
  normalizeSchoolProfileNaming,
  normalizeSmkText,
  normalizeUnitId,
  resolveDocumentSchoolProfile,
  resolveSchoolProfileForUnit,
  resolveStaffDirectoryForProfile
} from './letters/schoolProfile.js';
import {
  DEFAULT_TEACHERS,
  mergeStaffDirectoryWithDefaults,
  normalizeStaffDirectory,
  normalizeTeacherRecord
} from './letters/staffDirectory.js';
import { suratKeteranganTemplate } from './letters/templates/suratKeterangan.js';
import { buildSuratTugasSppdDocModel } from './letters/templates/suratTugasSppd.js';
import { selectRelevantAiReferences } from './ai/knowledgeBase.js';
import { DEFAULT_KOP_GALLERY, DEFAULT_KOP_DATA_URL, getDefaultKopGalleryForUnit, getUnifiedKopGallery, sanitizeSvgKopDataUrl } from './letters/defaultKop.js';
import { detectLetterTypeCode, formatSequenceNumber, toRomanMonth, buildOrderedNomorSurat, normalizeLegacySuratTugasNomor, LETTER_TYPE_CODES } from './letters/numbering.js';
import { formatIncomingCode, getNextIncomingSequence, sortIncomingLetters } from './letters/incoming.js';
import { filterAndSortGeneralDocs, formatGeneralDocCode, getNextGeneralDocSequence, sanitizeDriveCompatibleFolderName } from './letters/generalDocs.js';
import { PAGE_NUMBERING_DEFAULT, HEADER_FOOTER_DEFAULT, WATERMARK_DEFAULT, normalizePageSetupOptions, clampMarginCm } from './letters/wordFormat.js';
import {
  createChatSession,
  createChatMessage,
  deriveChatTitleFromMessage
} from './ai/chatEngine.js';
import { DEFAULT_ACCESS_PERMISSIONS } from './auth/permissions.js';
import {
  clearStoredAuthToken,
  fetchVaultDetailCloud,
  getActiveWorkspaceUnitId,
  getStoredAuthToken,
  savePrivateWorkspaceCloud,
  saveWorkspaceStatePatch,
  setActiveWorkspaceUnitId,
  updateOutgoingQrPlacementCloud
} from './sync/workspaceClient.js';

const DB_NAME = 'ai_school_doc_builder_db';
const DB_VERSION = 8;
const STORE_PROJECTS = 'projects';
const STORE_SCHOOL = 'school_profile';
const STORE_AGENDA = 'agenda_book';
const STORE_API_VAULT = 'api_vault';
const STORE_KOP_GALLERY = 'kop_gallery';
const STORE_LETTER_VAULT = 'letter_vault';
const STORE_OUTGOING_LETTERS = 'outgoing_letters';
const STORE_INCOMING_LETTERS = 'incoming_letters';
const STORE_INCOMING_FILES = 'incoming_files';
const STORE_GENERAL_DOCS = 'general_docs';
const STORE_GENERAL_DOC_FILES = 'general_doc_files';
const STORE_CHAT_SESSIONS = 'chat_sessions';
const CHAT_SESSIONS_LS_KEY = 'ai_chat_sessions_v1';
const ACTIVE_CHAT_LS_KEY = 'ai_active_chat_id_v1';
const CHAT_AUTO_APPLY_LS_KEY = 'ai_chat_auto_apply_v1';
const SMART_DRAFT_LS_PREFIX = 'active_smart_draft_v1__';

export function hasMeaningfulSmartContent(smartDoc) {
  if (!smartDoc || typeof smartDoc !== 'object') return false;
  if (smartDoc.pendingDocModel && Array.isArray(smartDoc.pendingDocModel.blocks) && smartDoc.pendingDocModel.blocks.length > 0) {
    return true;
  }
  const pages = Array.isArray(smartDoc.pages) ? smartDoc.pages : [];
  if (pages.length > 1) return true;
  return pages.some((p) => {
    const html = String(p?.html || '');
    if (!html) return false;
    if (/<(table|img|ul|ol|hr|blockquote|figure)\b/i.test(html)) return true;
    const plain = html
      .replace(/<[^>]+>/g, ' ')
      .replace(/&nbsp;/gi, ' ')
      .replace(/\u00a0/g, ' ')
      .trim();
    return plain.length > 0;
  });
}

export function pickPreferredSmartDraft(remoteSmart, localSmart) {
  const hasRemote = Boolean(remoteSmart && typeof remoteSmart === 'object');
  const hasLocal = Boolean(localSmart && typeof localSmart === 'object');
  if (!hasRemote && !hasLocal) return null;
  if (!hasRemote) return localSmart;
  if (!hasLocal) return remoteSmart;

  const remoteTs = Date.parse(remoteSmart.updatedAt || '') || 0;
  const localTs = Date.parse(localSmart.updatedAt || '') || 0;
  if (localTs > remoteTs) return localSmart;
  if (remoteTs > localTs) return remoteSmart;

  const remoteEmpty = Boolean(remoteSmart.isBlankDraft) && !hasMeaningfulSmartContent(remoteSmart);
  const localEmpty = Boolean(localSmart.isBlankDraft) && !hasMeaningfulSmartContent(localSmart);
  if (localEmpty && !remoteEmpty && hasMeaningfulSmartContent(remoteSmart)) return remoteSmart;
  if (remoteEmpty && !localEmpty && hasMeaningfulSmartContent(localSmart)) return localSmart;
  if (hasMeaningfulSmartContent(localSmart) && !hasMeaningfulSmartContent(remoteSmart)) return localSmart;
  return remoteSmart;
}

// Nilai awal form surat keterangan (SMK IT Al-Hawari)
const INITIAL_FORM_DATA = {
  nomorSurat: buildOrderedNomorSurat({ typeCode: 'KET', sequenceNumber: 1 }),
  tanggalSurat: '14 November 2026',
  namaSiswa: 'Ahmad Fauzi',
  nisNisn: '12345 / 0054321987',
  kelasJurusan: 'XII MM 1 / Multimedia',
  ttl: 'Garut, 12 Mei 2008',
  jenisKelamin: 'Laki-laki',
  namaOrtu: 'Bambang Sudarsono',
  pekerjaanOrtu: 'Wiraswasta',
  alamatSiswa: 'Kp. Curug RT 02 / RW 06, Desa Cipareuan, Kec. Cibiuk, Garut',
  tahunAjaran: '2026/2027',
  keperluan: 'Kelengkapan berkas pendaftaran Program Beasiswa Prestasi dan Tunjangan Pendidikan.'
};

function stripLargeProfileMedia(profile) {
  if (!profile || typeof profile !== 'object') return profile;
  const {
    principalSignatureImage: _omitSig,
    signatureUpdatedAt: _omitSigAt,
    smpPrincipalSignatureImage: _omitSmpSig,
    smpSignatureUpdatedAt: _omitSmpSigAt,
    smpProfile: _omitSmpProf,
    smkProfile: _omitSmkProf,
    ...lean
  } = profile;
  return lean;
}

/**
 * Membuat Document Model kanvas kosong bersih (tanpa teks contoh bawaan)
 */
export function createEmptyDocumentModel(schoolProfile = DEFAULT_SCHOOL_PROFILE, options = {}) {
  const showKop = options?.showKop !== false;
  const blocks = [];
  if (showKop) {
    blocks.push({ type: 'letterKop', school: stripLargeProfileMedia(schoolProfile) });
  }
  blocks.push({ type: 'paragraph', style: 'letterBody', runs: [{ text: '' }] });

  return {
    meta: {
      title: 'Dokumen Baru',
      author: schoolProfile?.schoolName || 'SMK IT Al-Hawari',
      year: new Date().getFullYear().toString()
    },
    profile: options?.paperSize === 'f4' ? 'suratDinasF4' : 'suratDinas',
    paperSize: options?.paperSize || 'a4',
    orientation: options?.orientation || 'portrait',
    customMargins: options?.margins || { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 },
    isBlankDraft: true,
    blocks
  };
}

// Preset Bawaan Gudang Surat (Letter Vault & Acuan AI Referensi Sekolah)
export const DEFAULT_LETTER_VAULT = [
  {
    id: 'vault-ref-001',
    title: 'SURAT KETERANGAN SISWA AKTIF',
    nomorSurat: '421.3 / 085 / KET.SMKITA / XI / 2026',
    tanggalSurat: '14 November 2026',
    category: 'Surat Keterangan',
    targetPerson: 'Ahmad Fauzi (XII MM 1)',
    perihal: 'Keterangan Siswa Aktif Beasiswa Prestasi',
    summary: 'Menerangkan bahwa Ahmad Fauzi adalah siswa aktif kelas XII MM 1 Multimedia SMK IT Al-Hawari Tahun Ajaran 2026/2027 untuk keperluan pendaftaran beasiswa.',
    isAiReference: true,
    isMasterTemplate: true,
    isLockedTemplate: true,
    source: 'builder',
    document: suratKeteranganTemplate.generateDocumentModel(INITIAL_FORM_DATA, DEFAULT_SCHOOL_PROFILE, { paperSize: 'a4' }),
    createdAt: '2026-11-14T08:00:00Z'
  },
  {
    id: 'vault-ref-002',
    title: 'SURAT TUGAS BIMTEK KURIKULUM MERDEKA',
    nomorSurat: '421.3 / 042 / ST.SMKITA / XI / 2026',
    tanggalSurat: '10 November 2026',
    category: 'Surat Tugas',
    targetPerson: 'Dian Nurhamdani, S.Pd. & Tim Guru Kejuruan',
    perihal: 'Penugasan Pelatihan Implementasi Kurikulum Merdeka',
    summary: 'Menugaskan Kepala Sekolah dan guru kejuruan mengikuti Bimbingan Teknis Implementasi Kurikulum Merdeka di Balai Penjaminan Mutu Pendidikan (BPMP).',
    isAiReference: true,
    isMasterTemplate: false,
    isLockedTemplate: false,
    source: 'builder',
    document: {
      meta: { title: 'SURAT TUGAS BIMTEK KURIKULUM MERDEKA', author: 'SMK IT Al-Hawari', year: '2026' },
      paperSize: 'a4',
      orientation: 'portrait',
      targetUnitId: 'smk',
      customMargins: { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 },
      blocks: [
        { type: 'letterKop', school: stripLargeProfileMedia(DEFAULT_SCHOOL_PROFILE), image: DEFAULT_KOP_DATA_URL },
        { type: 'letterTitle', title: 'SURAT TUGAS', nomor: 'Nomor: 421.3/042/ST.SMKITA/XI/2026' },
        {
          type: 'paragraph',
          style: 'letterBody',
          alignment: 'justify',
          runs: [{ text: 'Kepala SMK IT Al-Hawari Kabupaten Garut dengan ini menugaskan kepada nama-nama berikut:' }]
        },
        {
          type: 'table',
          borderStyle: 'grid',
          colWidths: [8, 42, 25, 25],
          rows: [
            { cells: [{ text: 'No' }, { text: 'Nama Lengkap & Gelar' }, { text: 'Jabatan' }, { text: 'Keterangan' }] },
            { cells: [{ text: '1' }, { text: 'Dian Nurhamdani, S.Pd.' }, { text: 'Kepala Sekolah' }, { text: 'Penanggung Jawab' }] },
            { cells: [{ text: '2' }, { text: 'Tim Guru Kejuruan' }, { text: 'Guru Produktif' }, { text: 'Peserta Bimtek' }] }
          ]
        },
        {
          type: 'paragraph',
          style: 'letterBody',
          alignment: 'justify',
          runs: [{ text: 'Untuk mengikuti kegiatan Bimbingan Teknis Implementasi Kurikulum Merdeka di Balai Penjaminan Mutu Pendidikan (BPMP). Demikian surat tugas ini dibuat untuk dilaksanakan dengan penuh tanggung jawab.' }]
        },
        {
          type: 'letterSignature',
          city: 'Garut',
          date: '10 November 2026',
          title: 'Kepala SMK IT Al-Hawari',
          name: 'Dian Nurhamdani, S.Pd.',
          nip: '-'
        }
      ]
    },
    createdAt: '2026-11-10T09:00:00Z'
  },
  {
    id: 'vault-ref-003',
    title: 'SURAT UNDANGAN RAPAT PLENO EVALUASI SEMESTER',
    nomorSurat: '005 / 028 / UND.SMKITA / XI / 2026',
    tanggalSurat: '8 November 2026',
    category: 'Surat Undangan',
    targetPerson: 'Seluruh Dewan Guru & Staf Tata Usaha',
    perihal: 'Rapat Persiapan Penilaian Akhir Semester (PAS) Ganjil',
    summary: 'Undangan rapat dinas pleno dewan guru dan staf tata usaha dalam rangka koordinasi jadwal, kisi-kisi soal, dan teknis administrasi ujian semester ganjil.',
    isAiReference: true,
    isMasterTemplate: true,
    isLockedTemplate: true,
    source: 'builder',
    document: {
      meta: { title: 'SURAT UNDANGAN RAPAT PLENO EVALUASI SEMESTER', author: 'SMK IT Al-Hawari', year: '2026' },
      paperSize: 'a4',
      orientation: 'portrait',
      targetUnitId: 'smk',
      customMargins: { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 },
      blocks: [
        { type: 'letterKop', school: stripLargeProfileMedia(DEFAULT_SCHOOL_PROFILE), image: DEFAULT_KOP_DATA_URL },
        {
          type: 'letterTitle',
          title: 'SURAT UNDANGAN',
          nomor: 'Nomor: 005/028/UND.SMKITA/XI/2026',
          metaRecipient: {
            metaRows: [
              { label: 'Sifat', value: 'Penting' },
              { label: 'Lampiran', value: '-' },
              { label: 'Perihal', value: 'Undangan Rapat Persiapan PAS Ganjil' }
            ],
            recipientLines: [
              'Kepada',
              'Yth. Bapak/Ibu Dewan Guru & Staf Tata Usaha',
              'SMK IT Al-Hawari',
              'di Tempat'
            ]
          }
        },
        {
          type: 'paragraph',
          style: 'letterBody',
          alignment: 'justify',
          runs: [{ text: 'Assalamu\'alaikum Wr. Wb. Dengan hormat, mengharap kehadiran Bapak/Ibu Dewan Guru dan Staf Tata Usaha dalam Rapat Dinas Pleno Persiapan Penilaian Akhir Semester (PAS) Ganjil Tahun Ajaran 2026/2027 yang akan dilaksanakan pada:' }]
        },
        {
          type: 'identityTable',
          rows: [
            { label: 'Hari / Tanggal', value: 'Senin, 10 November 2026' },
            { label: 'Waktu', value: '09.00 WIB s.d. Selesai' },
            { label: 'Tempat', value: 'Ruang Rapat SMK IT Al-Hawari' },
            { label: 'Agenda', value: 'Koordinasi Jadwal, Kisi-kisi Soal, dan Administrasi Ujian' }
          ]
        },
        {
          type: 'paragraph',
          style: 'letterBody',
          alignment: 'justify',
          runs: [{ text: 'Demikian undangan ini kami sampaikan. Mengingat pentingnya rapat tersebut, dimohon hadir tepat pada waktunya. Wassalamu\'alaikum Wr. Wb.' }]
        },
        {
          type: 'letterSignature',
          city: 'Garut',
          date: '8 November 2026',
          title: 'Kepala SMK IT Al-Hawari',
          name: 'Dian Nurhamdani, S.Pd.',
          nip: '-'
        }
      ]
    },
    createdAt: '2026-11-08T10:00:00Z'
  },
  {
    id: 'vault-ref-004',
    title: 'SURAT TUGAS & SPPD PENJEMPUTAN PKL (3 HALAMAN WORD)',
    nomorSurat: '065 / ST / SMKITA / 12.01 / XI / 2026',
    tanggalSurat: '18 November 2026',
    category: 'Surat Tugas & SPPD',
    targetPerson: 'Guru Pembimbing PKL SMK IT Al-Hawari',
    perihal: 'Surat Tugas & SPPD Penjemputan Peserta Didik PKL',
    summary: 'Paket lengkap 3 halaman 1:1 Microsoft Word: Halaman 1 Surat Tugas dengan tabel pegawai No/Nama/Jabatan, Halaman 2 SPPD 8 poin + Catatan PP & TTD 2 kolom, dan Halaman 3 Keterangan Pejabat & Tempat Dikunjungi dengan Header Merge.',
    isAiReference: true,
    isMasterTemplate: true,
    isLockedTemplate: true,
    source: 'builder',
    preferSmartCanvas: true,
    document: buildSuratTugasSppdDocModel({
      nomorSurat: '065/ST/SMKITA/12.01/XI/2026',
      assignees: [
        { nama: 'Taufik Dwi Setyo Ramadhan, S.Pd.', jabatan: 'Guru' },
        { nama: 'Siti Laras Maemunah, S.Pd.', jabatan: 'Guru' }
      ],
      maksudTugas: 'Penjemputan Peserta Didik PKL',
      tujuanLokasi: 'DRAGON MOTION PICTURE ASIA',
      tempatTiba: 'Dragon Motion Picture',
      maksudSppd: 'Penjemputan siswa kelas 12 Multimedia ke tempat PKL',
      Kendaraan: 'Mobil',
      kendaraanSingkat: 'Roda 4',
      lamaHari: '1'
    }, DEFAULT_SCHOOL_PROFILE, { paperSize: 'f4' }),
    createdAt: '2026-11-18T08:00:00Z'
  }
];

function extractNormalizedSetupPatchFromDoc(docModel, baseOptions = {}, snapOpts = null) {
  const cleanSnap = snapOpts && typeof snapOpts === 'object' ? snapOpts : null;
  if (!docModel || typeof docModel !== 'object') {
    return cleanSnap ? normalizePageSetupOptions(cleanSnap, baseOptions) : null;
  }
  const raw = {
    ...(docModel.letterData?.options || {}),
    ...(docModel.pageSetup || {}),
    ...(docModel.paperSize ? { paperSize: docModel.paperSize } : {}),
    ...(docModel.orientation ? { orientation: docModel.orientation } : {}),
    ...(docModel.fontFamily ? { fontFamily: docModel.fontFamily } : {}),
    ...(docModel.fontSize ? { fontSize: docModel.fontSize } : {}),
    ...(docModel.lineSpacing ? { lineSpacing: docModel.lineSpacing } : {}),
    ...(docModel.paragraphSpacing !== undefined ? { paragraphSpacing: docModel.paragraphSpacing } : {}),
    ...(docModel.pageNumbering !== undefined ? { pageNumbering: docModel.pageNumbering } : {}),
    ...(docModel.headerFooter !== undefined ? { headerFooter: docModel.headerFooter } : {}),
    ...(docModel.watermark !== undefined ? { watermark: docModel.watermark } : {}),
    ...(cleanSnap || {})
  };
  const rawM = cleanSnap?.margins || docModel.pageSetup?.margins || docModel.letterData?.options?.margins || docModel.customMargins;
  if (rawM && typeof rawM === 'object') {
    raw.margins = {
      top: clampMarginCm(rawM.top, baseOptions?.margins?.top ?? 2.0),
      bottom: clampMarginCm(rawM.bottom, baseOptions?.margins?.bottom ?? 2.0),
      left: clampMarginCm(rawM.left, baseOptions?.margins?.left ?? 2.5),
      right: clampMarginCm(rawM.right, baseOptions?.margins?.right ?? 2.0)
    };
  }
  return normalizePageSetupOptions(raw, baseOptions);
}

function adaptHtmlTextPreservingTags(html = '', targetUnitId = '') {
  const raw = String(html || '');
  if (!raw || !targetUnitId) return raw;
  return raw.replace(/>([^<]+)</g, (_, text) => `>${adaptTextForSchoolUnit(text, targetUnitId)}<`);
}

function cleanSmartPagesForClone(pages = [], nextNomor = '', targetUnitId = '') {
  if (!Array.isArray(pages)) return [];
  return pages.map((p, idx) => {
    let html = String(p?.html || '');
    html = html.replace(/<div[^>]*(?:data-floating-qr|data-qr-floating)=["']?(?:true|1)["']?[^>]*>[\s\S]*?<\/div>\s*/gi, '');
    if (targetUnitId) {
      html = adaptHtmlTextPreservingTags(html, targetUnitId);
    }
    if (idx === 0 && nextNomor) {
      const fullNomor = /^nomor\s*:/i.test(nextNomor) ? nextNomor : `Nomor: ${nextNomor}`;
      html = html.replace(
        /(<(?:p|div)[^>]*data-smart-role=["']nomor["'][^>]*>)([\s\S]*?)(<\/(?:p|div)>)/i,
        (_, openTag, _old, closeTag) => `${openTag}${fullNomor}${closeTag}`
      );
    }
    return {
      id: `spage-${Date.now()}-${idx + 1}`,
      html,
      isManualBreak: Boolean(p?.isManualBreak)
    };
  });
}

function buildDocModelFromUploadedDocxMeta(uploadedDocx = {}, targetSchool = DEFAULT_SCHOOL_PROFILE) {
  const s = uploadedDocx.structured || {};
  const paras = Array.isArray(uploadedDocx.paragraphs) ? uploadedDocx.paragraphs : [];
  const titleText = s.title?.text || uploadedDocx.parsedMeta?.title || 'SURAT DINAS';
  const nomorText = s.nomor?.text || uploadedDocx.parsedMeta?.nomor || '';
  const blocks = [
    { type: 'letterKop', school: targetSchool, image: targetSchool.kopImage || DEFAULT_KOP_DATA_URL },
    {
      type: 'letterTitle',
      title: titleText,
      nomor: nomorText ? (/^nomor\s*:/i.test(nomorText) ? nomorText : `Nomor: ${nomorText}`) : 'Nomor: -',
      ...(s.metaRows?.length || s.recipientLines?.length
        ? { metaRecipient: { metaRows: s.metaRows || [], recipientLines: s.recipientLines || [] } }
        : {})
    }
  ];
  const bodyParas = Array.isArray(s.bodyParagraphs) && s.bodyParagraphs.length > 0
    ? s.bodyParagraphs
    : paras.filter(p => p && p.role !== 'kop' && p.role !== 'title' && p.role !== 'nomor');
  for (const p of bodyParas) {
    const t = String(p.currentText ?? p.text ?? p.originalText ?? '').trim();
    if (!t) continue;
    blocks.push({
      type: 'paragraph',
      style: 'letterBody',
      alignment: p.alignment || 'justify',
      runs: [{ text: t, ...(p.isBold ? { bold: true } : {}) }]
    });
  }
  if (Array.isArray(s.identityRows) && s.identityRows.length > 0) {
    blocks.push({
      type: 'identityTable',
      rows: s.identityRows.map(r => ({ label: r.label || '', value: r.value || '' }))
    });
  }
  if (s.closing?.currentText || s.closing?.text) {
    blocks.push({
      type: 'paragraph',
      style: 'letterBody',
      alignment: 'justify',
      runs: [{ text: String(s.closing.currentText || s.closing.text).trim() }]
    });
  }
  blocks.push({
    type: 'letterSignature',
    city: targetSchool.city || 'Garut',
    date: (s.signature?.date || '').replace(/^[^,]+,\s*/, '') || new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' }),
    title: s.signature?.title || targetSchool.principalTitle || 'Kepala Sekolah',
    name: s.signature?.signer || targetSchool.principalName || 'Kepala Sekolah',
    nip: s.signature?.nip || targetSchool.principalNip || '-'
  });
  return {
    targetUnitId: targetSchool.unitId || 'smk',
    meta: { title: titleText, author: targetSchool.schoolName || 'SMK IT Al-Hawari', year: new Date().getFullYear().toString() },
    profile: 'suratDinas',
    paperSize: 'a4',
    orientation: 'portrait',
    letterData: { schoolProfile: stripLargeProfileMedia(targetSchool), kopImage: targetSchool.kopImage || DEFAULT_KOP_DATA_URL },
    blocks
  };
}

function normalizeUploadedDocxPayload(uploadedDocx) {
  if (!uploadedDocx || typeof uploadedDocx !== 'object') return null;
  const rawBytesSrc = uploadedDocx.rawBytes;
  const { rawBytes: _omitRaw, ...rest } = uploadedDocx;
  const cloned = JSON.parse(JSON.stringify(rest));
  if (rawBytesSrc) {
    if (rawBytesSrc instanceof Uint8Array) {
      cloned.rawBytes = new Uint8Array(rawBytesSrc);
    } else if (Array.isArray(rawBytesSrc)) {
      cloned.rawBytes = Uint8Array.from(rawBytesSrc);
    } else if (rawBytesSrc instanceof ArrayBuffer) {
      cloned.rawBytes = new Uint8Array(rawBytesSrc.slice(0));
    } else if (typeof rawBytesSrc === 'object') {
      const numericKeys = Object.keys(rawBytesSrc)
        .filter(k => /^\d+$/.test(k))
        .sort((a, b) => Number(a) - Number(b));
      if (numericKeys.length > 0) {
        cloned.rawBytes = Uint8Array.from(numericKeys.map(k => Number(rawBytesSrc[k]) & 0xff));
      }
    }
  }
  return cloned;
}

function buildFallbackDocModelFromVaultEntry(target = {}, targetSchool = DEFAULT_SCHOOL_PROFILE, { nomorSurat = '', options = {} } = {}) {
  const unitId = normalizeUnitId(target.unitId || targetSchool.unitId || 'smk');
  const titleText = adaptTextForSchoolUnit(String(target.title || 'SURAT DINAS').trim(), unitId);
  const resolvedNomor = adaptTextForSchoolUnit(String(nomorSurat || target.nomorSurat || '').trim(), unitId);
  const perihalText = adaptTextForSchoolUnit(String(target.perihal || '').trim(), unitId);
  const targetPerson = adaptTextForSchoolUnit(String(target.targetPerson || '').trim(), unitId);
  const summaryText = adaptTextForSchoolUnit(
    String(target.summary || (perihalText ? `Sehubungan dengan ${perihalText}, bersama ini kami sampaikan pemberitahuan resmi terkait pelaksanaan kegiatan dimaksud.` : `Dengan hormat, bersama ini kami sampaikan ${titleText.toLowerCase()} untuk ditindaklanjuti sebagaimana mestinya.`)).trim(),
    unitId
  );
  const dateText = String(target.tanggalSurat || '').trim()
    || new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
  const leanSchool = stripLargeProfileMedia(targetSchool);
  const blocks = [];
  if (options?.showKop !== false) {
    blocks.push({ type: 'letterKop', school: leanSchool, image: targetSchool.kopImage || DEFAULT_KOP_DATA_URL });
  }
  blocks.push({
    type: 'letterTitle',
    title: titleText,
    nomor: resolvedNomor ? (/^nomor\s*:/i.test(resolvedNomor) ? resolvedNomor : `Nomor: ${resolvedNomor}`) : 'Nomor: -',
    ...(perihalText || targetPerson
      ? {
          metaRecipient: {
            metaRows: perihalText ? [{ label: 'Perihal', value: perihalText }] : [],
            recipientLines: ['Kepada', `Yth. ${targetPerson || 'Bapak/Ibu Penerima'}`, 'di Tempat']
          }
        }
      : {})
  });
  blocks.push({
    type: 'paragraph',
    style: 'letterBody',
    alignment: 'justify',
    runs: [{ text: summaryText }]
  });
  blocks.push({
    type: 'letterSignature',
    city: targetSchool.city || 'Garut',
    date: dateText,
    title: targetSchool.principalTitle || `Kepala ${targetSchool.schoolName}`,
    name: targetSchool.principalName,
    nip: targetSchool.principalNip || '-'
  });
  return {
    targetUnitId: unitId,
    meta: { title: titleText, author: targetSchool.schoolName || 'SMK IT Al-Hawari', year: new Date().getFullYear().toString() },
    profile: options?.paperSize === 'f4' ? 'suratDinasF4' : 'suratDinas',
    paperSize: options?.paperSize || 'a4',
    orientation: options?.orientation || 'portrait',
    customMargins: options?.margins || { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 },
    letterData: { schoolProfile: leanSchool, kopImage: targetSchool.kopImage || DEFAULT_KOP_DATA_URL },
    blocks
  };
}

function upgradeDraftDocStNomor(docObj, unitId = 'smk') {
  if (!docObj || typeof docObj !== 'object' || docObj.verification?.isVerifiedSah) return docObj;
  let next = docObj;
  if (Array.isArray(docObj.blocks)) {
    let changed = false;
    const blocks = docObj.blocks.map(b => {
      if (b?.type === 'letterTitle' && b.nomor && /\b800\b/.test(b.nomor)) {
        const cleaned = normalizeLegacySuratTugasNomor(b.nomor, unitId);
        if (cleaned !== b.nomor) { changed = true; return { ...b, nomor: cleaned }; }
      }
      return b;
    });
    if (changed) next = { ...next, blocks };
  }
  if (Array.isArray(docObj.pages)) {
    let changed = false;
    const pages = docObj.pages.map(p => {
      if (p?.html && /\b800\b/.test(p.html)) {
        const cleaned = normalizeLegacySuratTugasNomor(p.html, unitId);
        if (cleaned !== p.html) { changed = true; return { ...p, html: cleaned }; }
      }
      return p;
    });
    if (changed) next = { ...next, pages };
  }
  if (docObj.meta?.nomorSurat && /\b800\b/.test(docObj.meta.nomorSurat)) {
    const cleanedMeta = normalizeLegacySuratTugasNomor(docObj.meta.nomorSurat, unitId);
    if (cleanedMeta !== docObj.meta.nomorSurat) {
      next = { ...next, meta: { ...docObj.meta, nomorSurat: cleanedMeta } };
    }
  }
  if (docObj.pendingDocModel) {
    const nextPending = upgradeDraftDocStNomor(docObj.pendingDocModel, unitId);
    if (nextPending !== docObj.pendingDocModel) {
      next = { ...next, pendingDocModel: nextPending };
    }
  }
  return next;
}

function upgradeVaultStNomor(vaultList, unitId = 'smk') {
  if (!Array.isArray(vaultList)) return vaultList;
  return vaultList.map(item => {
    if (!item || typeof item !== 'object') return item;
    const nextNomor = normalizeLegacySuratTugasNomor(item.nomorSurat || '', unitId);
    const nextDoc = item.document ? upgradeDraftDocStNomor(item.document, unitId) : item.document;
    if (nextNomor === item.nomorSurat && nextDoc === item.document) return item;
    return { ...item, nomorSurat: nextNomor, ...(nextDoc ? { document: nextDoc } : {}) };
  });
}

function buildDefaultVaultForUnit(unitId = 'smk') {
  const unit = normalizeUnitId(unitId);
  const rawList = JSON.parse(JSON.stringify(DEFAULT_LETTER_VAULT));
  if (unit === 'smk') return rawList;
  return rawList.map(item => ({
    ...item,
    nomorSurat: adaptTextForSchoolUnit(item.nomorSurat || '', unit).replace(/\b421\.3\b/g, '421.2'),
    targetPerson: adaptTextForSchoolUnit(item.targetPerson || '', unit).replace(/Tim Guru Kejuruan/gi, 'Tim Guru SMP'),
    summary: adaptTextForSchoolUnit(item.summary || '', unit),
    ...(item.document ? { document: adaptDocumentModelForUnit(item.document, unit) } : {})
  }));
}

// Kunci AI Bawaan Sistem (Fallback otomatis bila pengguna belum mengisi API Key sendiri)
const SYSTEM_API_SEEDS = {
  'gemini-auto': '=E1MNd3bIJWamNndLV2U6ZGWohVS4RXRtF3T481TFBVanVDbmJGUOZHcmNkS24kU4IWQuEVQ',
  'groq-fast': '=YmQHFnVUllcVRTZ5gFesh3SZZ0QFhjN2llRzIWekd0VQh2dRdkbqh1UuRTW1EHTLxkNRd2XrN3Z',
  'deepseek-v3': '=UGN1M2NkVTZmJzYlVjNwkjNilDNjFTO4E2YmFDZhFDOts2c',
  'openai-chatgpt': '=E0cFlkYDJHeSlXQaBzMuVjbRVXU1czNWFHbrlHZlFTZxVnaFBVWGJWREhmeRhmdzpUaLJURtVXOxkUQzdWYON3Y5ljYXVUZwBzUKZ0aixmQzQVSylGa1B3XwoGZChWNjdzTiFDZkNTVzxWeIFWWolkW6dVd5dXQ4NnVaFnZRBTR6VVZllkbEBHUPFzbwEmeKtmN6BFW5AlSG1EZ51iavJHcts2c',
  'openai-chatgpt-2': '=EUUjFTd0E3Yz5ULEBFOVZ0S6lDWRpXSMJmZCFTahlFN6N0Q0gEb54kWFJ1bhBTNLJVYpxmU5QkY3YHdxRFZhJVdORTW4cmS3wkTKZ0aixmQzQ1QyMXVkhGN3UnZ2VXZKZjY1MFSml2dTlTY18ldk5kdWZnUXh1ZIJDWE9GUhhja51GOr5kNQ12YEplWzx0T1VWZBZldNdjbqxmN21iavJHcts2c'
};

function decodeSystemKey(seed) {
  if (!seed) return '';
  try {
    return globalThis.atob(seed.split('').reverse().join(''));
  } catch (e) {
    return '';
  }
}

export function getBuiltinSystemKey(vaultId) {
  return decodeSystemKey(SYSTEM_API_SEEDS[vaultId] || '');
}

export function isUsingBuiltinSystemKey(entry) {
  if (!entry || !entry.id || !entry.apiKey) return false;
  const builtinKey = getBuiltinSystemKey(entry.id);
  return Boolean(builtinKey && entry.apiKey === builtinKey);
}

// Preset Bawaan Gudang API (Dapat Ditambah/Diedit User)
export const DEFAULT_API_VAULT = [
  {
    id: 'gemini-auto',
    label: 'Google Gemini 3.5 Flash-Lite (Instan & 15 RPM)',
    provider: 'gemini',
    model: 'gemini-3.5-flash-lite',
    apiKey: getBuiltinSystemKey('gemini-auto'),
    baseUrl: 'https://generativelanguage.googleapis.com/v1beta',
    isActive: true,
    isBuiltin: true
  },
  {
    id: 'groq-fast',
    label: 'Groq - GPT OSS 120B (Ultra Cepat ~0.2s)',
    provider: 'groq',
    model: 'openai/gpt-oss-120b',
    apiKey: getBuiltinSystemKey('groq-fast'),
    baseUrl: 'https://api.groq.com/openai/v1',
    isActive: false,
    isBuiltin: true
  },
  {
    id: 'deepseek-v3',
    label: 'DeepSeek Chat (V3 / R1 Reasoner)',
    provider: 'deepseek',
    model: 'deepseek-chat',
    apiKey: getBuiltinSystemKey('deepseek-v3'),
    baseUrl: 'https://api.deepseek.com/v1',
    isActive: false,
    isBuiltin: true
  },
  {
    id: 'openai-chatgpt',
    label: 'ChatGPT - OpenAI GPT-4o Mini',
    provider: 'openai',
    model: 'gpt-4o-mini',
    apiKey: getBuiltinSystemKey('openai-chatgpt'),
    baseUrl: 'https://api.openai.com/v1',
    isActive: false,
    isBuiltin: true
  },
  {
    id: 'openai-chatgpt-2',
    label: 'ChatGPT Cadangan - OpenAI GPT-4.1 Mini',
    provider: 'openai',
    model: 'gpt-4.1-mini',
    apiKey: getBuiltinSystemKey('openai-chatgpt-2'),
    baseUrl: 'https://api.openai.com/v1',
    isActive: false,
    isBuiltin: true
  },
  {
    id: 'qwen-openrouter',
    label: 'Qwen 2.5 72B (OpenRouter / DashScope)',
    provider: 'qwen',
    model: 'qwen/qwen-2.5-72b-instruct',
    apiKey: '',
    baseUrl: 'https://openrouter.ai/api/v1',
    isActive: false,
    isBuiltin: true
  }
];

export function backfillBuiltinVaultEntries(entries = []) {
  const list = Array.isArray(entries) ? entries.map(item => ({ ...item })) : [];
  let changed = false;
  const seenIds = new Set();

  const hydrated = list.map(entry => {
    if (entry?.id) seenIds.add(entry.id);
    if (entry?.id && !(entry.apiKey || '').trim()) {
      const builtinKey = getBuiltinSystemKey(entry.id);
      if (builtinKey) {
        changed = true;
        return { ...entry, apiKey: builtinKey };
      }
    }
    return entry;
  });

  for (const preset of DEFAULT_API_VAULT) {
    if (!seenIds.has(preset.id)) {
      changed = true;
      hydrated.push({ ...preset, isActive: false });
      seenIds.add(preset.id);
    }
  }

  return { items: hydrated, changed };
}

export function getBuiltinFallbackConfigs() {
  return DEFAULT_API_VAULT
    .filter(item => Boolean(item.apiKey))
    .map(item => ({ ...item }));
}

/**
 * Menghitung skala zoom awal kanvas agar proporsional dan lega di zoom browser 100%
 */
export function computeDefaultDesktopZoom(viewportWidth) {
  const w = typeof viewportWidth === 'number' && viewportWidth > 0
    ? viewportWidth
    : (typeof window !== 'undefined' ? window.innerWidth : 1920);
  if (w <= 860) return 100;
  if (w <= 1180) return 75;
  if (w <= 1480) return 80;
  if (w <= 1720) return 90;
  return 100;
}

class StateStore {
  constructor() {
    this.listeners = new Set();
    this.undoStack = [];
    this.redoStack = [];
    this.maxHistory = 50;

    const initialSchool = JSON.parse(JSON.stringify(DEFAULT_SCHOOL_PROFILE));
    const initialForm = JSON.parse(JSON.stringify(INITIAL_FORM_DATA));
    let savedOptions = null;
    if (typeof localStorage !== 'undefined') {
      try {
        const rawOpt = localStorage.getItem('letter_options');
        if (rawOpt) savedOptions = JSON.parse(rawOpt);
      } catch (e) {}
    }

    const initialOptions = savedOptions || {
      paperSize: 'a4',
      orientation: 'portrait',
      margins: { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 },
      fontFamily: 'Times New Roman',
      fontSize: '12',
      lineSpacing: '1.15',
      paragraphSpacing: '10',
      showKop: true
    };

    const initialDoc = createEmptyDocumentModel(initialSchool, initialOptions);

    // Muat API key lama dari localStorage bila ada
    let legacyKey = '';
    if (typeof localStorage !== 'undefined') {
      legacyKey = localStorage.getItem('ai_api_key') || '';
    }

    const initialVault = JSON.parse(JSON.stringify(DEFAULT_API_VAULT));
    if (legacyKey) {
      initialVault[0].apiKey = legacyKey;
    }

    let savedChatSessions = [];
    let savedActiveChatId = '';
    let savedChatAutoApply = false;
    if (typeof localStorage !== 'undefined') {
      try {
        const rawChats = localStorage.getItem(CHAT_SESSIONS_LS_KEY);
        if (rawChats) {
          const parsedChats = JSON.parse(rawChats);
          if (Array.isArray(parsedChats)) savedChatSessions = parsedChats;
        }
        savedActiveChatId = localStorage.getItem(ACTIVE_CHAT_LS_KEY) || '';
        savedChatAutoApply = localStorage.getItem(CHAT_AUTO_APPLY_LS_KEY) === 'true';
      } catch (e) {}
    }

    this.state = {
      activeTab: 'letter',
      schoolProfile: initialSchool,
      staffDirectory: normalizeStaffDirectory(DEFAULT_TEACHERS),
      staffDirectoryCustomized: false,
      currentTemplateId: 'surat_keterangan',
      currentLetterForm: initialForm,
      letterOptions: initialOptions,
      document: initialDoc,
      isGenerating: false,
      streamingText: '',
      agendaBook: [],
      apiVault: initialVault,
      activeApiId: initialVault.find(v => v.isActive)?.id || 'gemini-auto',
      kopGallery: getUnifiedKopGallery('smk'),
      zoomLevel: computeDefaultDesktopZoom(),
      zoomUserAdjusted: false,
      letterVault: JSON.parse(JSON.stringify(DEFAULT_LETTER_VAULT)),
      activeVaultId: null,
      activeSmartVaultId: null,
      outgoingLetters: [],
      incomingLetters: [],
      generalDocuments: [],
      generalDocFolders: [],
      studentCases: [],
      pendingCaseLetterLink: null,
      chatSessions: savedChatSessions,
      activeChatId: savedActiveChatId,
      chatAutoApply: savedChatAutoApply,
      smartDocument: null,
      activeUploadedDocx: null,
      pendingKepsekRevision: null,
      authUser: null,
      activeUnitId: typeof getActiveWorkspaceUnitId === 'function' ? getActiveWorkspaceUnitId() : 'smk',
      authPermissions: { ...DEFAULT_ACCESS_PERMISSIONS },
      driveStatus: {
        configured: false,
        accountEmail: 'tuancraf1@gmail.com',
        rootFolderId: '19nFdoJ4VOEgFmUe_heAFxoFEt-9U9Crw',
        rootFolderUrl: 'https://drive.google.com/drive/folders/19nFdoJ4VOEgFmUe_heAFxoFEt-9U9Crw',
        sheetUrl: '',
        lastSyncAt: '',
        lastError: ''
      },
      simdikStatus: {
        configured: false,
        baseUrl: 'https://app.al-hawari.sch.id',
        ssoEnabled: true,
        lastSyncAt: '',
        lastError: '',
        counts: null
      },
      managedUsers: [],
      cloudSyncState: 'local',
      privateSyncState: 'local',
      cloudLastSyncAt: '',
      syncRev: 1
    };

    this.cloudSyncQueue = {};
    this.cloudSyncTimer = null;
    this.privateSyncTimer = null;
    this.suppressCloudSync = false;

    this.db = null;
    this.initIndexedDb();
  }

  getActiveUnitId() {
    return normalizeUnitId(this.state.activeUnitId || 'smk');
  }

  getPrivateStorageScope() {
    const unit = this.getActiveUnitId();
    const uid = this.state.authUser?.id || '';
    return uid ? `u_${unit}__usr_${uid}` : `u_${unit}__guest`;
  }

  _unitKey(baseKey) {
    return `${baseKey}__u_${this.getActiveUnitId()}`;
  }

  _projectKey(baseKey) {
    return `${baseKey}__${this.getPrivateStorageScope()}`;
  }

  _getChatStorageKeys() {
    const uid = this.state.authUser?.id || '';
    if (!uid) {
      return {
        sessions: CHAT_SESSIONS_LS_KEY,
        activeId: ACTIVE_CHAT_LS_KEY,
        autoApply: CHAT_AUTO_APPLY_LS_KEY
      };
    }
    const scope = this.getPrivateStorageScope();
    return {
      sessions: `ai_chat_sessions_v2__${scope}`,
      activeId: `ai_active_chat_id_v2__${scope}`,
      autoApply: `ai_chat_auto_apply_v2__${scope}`
    };
  }

  getState() {
    return this.state;
  }

  subscribe(listener) {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  notify() {
    for (const listener of this.listeners) {
      try {
        listener(this.state);
      } catch (err) {
        console.error('State listener error:', err);
      }
    }
  }

  setState(updater, recordHistory = false) {
    const nextState = typeof updater === 'function' ? updater(this.state) : updater;

    if (recordHistory && nextState.document && nextState.document !== this.state.document) {
      this.undoStack.push(JSON.parse(JSON.stringify(this.state.document)));
      if (this.undoStack.length > this.maxHistory) {
        this.undoStack.shift();
      }
      this.redoStack = [];
    }

    this.state = { ...this.state, ...nextState };
    this.notify();

    if (nextState.smartDocument && typeof nextState.smartDocument === 'object') {
      const meaningful = hasMeaningfulSmartContent(nextState.smartDocument);
      const normalizedSmart = {
        ...nextState.smartDocument,
        isBlankDraft: meaningful ? false : Boolean(nextState.smartDocument.isBlankDraft),
        updatedAt: !this.suppressCloudSync
          ? (nextState.smartDocument.updatedAt || new Date().toISOString())
          : (nextState.smartDocument.updatedAt || '')
      };
      this.state = { ...this.state, smartDocument: normalizedSmart };
    }

    if (nextState.document) {
      this.saveToIndexedDb(STORE_PROJECTS, this._projectKey('active_document'), this.state.document);
    }
    if (nextState.smartDocument !== undefined) {
      this._saveSmartDraftLocalSync(this.state.smartDocument, this.state.activeSmartVaultId);
      this.saveToIndexedDb(STORE_PROJECTS, this._projectKey('active_smart_document'), this.state.smartDocument);
    } else if (nextState.activeSmartVaultId !== undefined && !this.suppressCloudSync && this.state.smartDocument) {
      this._saveSmartDraftLocalSync(this.state.smartDocument, this.state.activeSmartVaultId);
    }
    if (nextState.schoolProfile) {
      const persistedProfile = {
        ...this.state.schoolProfile,
        staffDirectory: Array.isArray(this.state.staffDirectory) ? this.state.staffDirectory : normalizeStaffDirectory(DEFAULT_TEACHERS),
        staffDirectoryCustomized: Boolean(this.state.staffDirectoryCustomized)
      };
      this.saveToIndexedDb(STORE_SCHOOL, this._unitKey('profile'), persistedProfile);
    }
    if (nextState.agendaBook) {
      this.saveToIndexedDb(STORE_AGENDA, this._unitKey('agenda_list'), this.state.agendaBook);
    }
    if (nextState.apiVault) {
      this.saveToIndexedDb(STORE_API_VAULT, 'vault_list', this.state.apiVault);
    }
    if (nextState.kopGallery) {
      this.saveToIndexedDb(STORE_KOP_GALLERY, this._unitKey('gallery_list'), this.state.kopGallery);
    }

    const touchedPrivate = (
      nextState.document !== undefined ||
      nextState.smartDocument !== undefined ||
      nextState.chatSessions !== undefined ||
      nextState.activeChatId !== undefined ||
      nextState.chatAutoApply !== undefined ||
      nextState.letterOptions !== undefined ||
      nextState.activeVaultId !== undefined ||
      nextState.activeSmartVaultId !== undefined
    );
    if (touchedPrivate && !this.suppressCloudSync && this.state.authUser?.id && getStoredAuthToken()) {
      this.queuePrivateWorkspaceSync(false);
    }
  }

  // --- PEMBARUAN PROFIL SEKOLAH ---
  getSchoolProfile() {
    return this.state.schoolProfile || DEFAULT_SCHOOL_PROFILE;
  }

  getEffectiveSchoolForDocument(docOrItem = null) {
    const targetDoc = docOrItem || this.state.document || this.state.smartDocument?.pendingDocModel || this.state.smartDocument;
    return resolveDocumentSchoolProfile(targetDoc, this.getSchoolProfile(), this.state.kopGallery || []);
  }

  updateSchoolProfile(newProfile, explicitUnitId = '') {
    const rawIncomingAll = (newProfile && typeof newProfile === 'object') ? newProfile : {};
    const { _editUnitId, ...rawIncoming } = rawIncomingAll;
    const requestedEditUnit = explicitUnitId || _editUnitId || '';
    const nextStaff = Array.isArray(rawIncoming.staffDirectory)
      ? normalizeStaffDirectory(rawIncoming.staffDirectory)
      : this.getStaffDirectory();
    const nextCustomized = rawIncoming.staffDirectoryCustomized !== undefined
      ? Boolean(rawIncoming.staffDirectoryCustomized)
      : Boolean(this.state.staffDirectoryCustomized);

    const prevSchool = this.state.schoolProfile || getDefaultSchoolProfileForUnit(this.getActiveUnitId());
    const rootUnit = normalizeUnitId(prevSchool.unitId || 'smk');
    const normalizedRequestedUnit = requestedEditUnit ? normalizeUnitId(requestedEditUnit) : '';
    const editingSmpSubProfile = Boolean(normalizedRequestedUnit === 'smp' && rootUnit !== 'smp');
    const editingSmkSubProfile = Boolean(normalizedRequestedUnit === 'smk' && rootUnit !== 'smk');

    let cleanUpdated;
    if (editingSmpSubProfile) {
      const prevSmp = (prevSchool.smpProfile && typeof prevSchool.smpProfile === 'object')
        ? prevSchool.smpProfile
        : getDefaultSchoolProfileForUnit('smp');
      const nextSmpRaw = {
        ...getDefaultSchoolProfileForUnit('smp'),
        ...prevSmp,
        ...rawIncoming,
        unitId: 'smp',
        schoolCode: rawIncoming.schoolCode || prevSmp.schoolCode || 'SMPITA'
      };
      delete nextSmpRaw.smpProfile;
      delete nextSmpRaw.smkProfile;
      cleanUpdated = normalizeSchoolProfileNaming({
        ...prevSchool,
        smpProfile: nextSmpRaw,
        ...(nextSmpRaw.principalSignatureImage !== undefined ? { smpPrincipalSignatureImage: nextSmpRaw.principalSignatureImage } : {}),
        ...(nextSmpRaw.signatureUpdatedAt !== undefined ? { smpSignatureUpdatedAt: nextSmpRaw.signatureUpdatedAt } : {})
      });
    } else if (editingSmkSubProfile) {
      const prevSmk = (prevSchool.smkProfile && typeof prevSchool.smkProfile === 'object')
        ? prevSchool.smkProfile
        : getDefaultSchoolProfileForUnit('smk');
      const nextSmkRaw = {
        ...getDefaultSchoolProfileForUnit('smk'),
        ...prevSmk,
        ...rawIncoming,
        unitId: 'smk',
        schoolCode: rawIncoming.schoolCode || prevSmk.schoolCode || 'SMKITA'
      };
      delete nextSmkRaw.smpProfile;
      delete nextSmkRaw.smkProfile;
      cleanUpdated = normalizeSchoolProfileNaming({
        ...prevSchool,
        smkProfile: nextSmkRaw
      });
    } else {
      cleanUpdated = normalizeSchoolProfileNaming({
        ...prevSchool,
        ...rawIncoming
      });
    }

    const activeDocSchool = resolveDocumentSchoolProfile(this.state.document, cleanUpdated, this.state.kopGallery || []);
    const leanDocSchool = stripLargeProfileMedia(activeDocSchool);
    const curDoc = this.state.document;
    let newDoc;
    if (!curDoc || curDoc.isBlankDraft) {
      newDoc = createEmptyDocumentModel(leanDocSchool, this.getLetterOptions());
    } else {
      newDoc = {
        ...curDoc,
        blocks: (curDoc.blocks || []).map(b => (b.type === 'letterKop' ? { ...b, school: leanDocSchool, image: leanDocSchool.kopImage || b.image } : b))
      };
    }

    this.setState({
      schoolProfile: cleanUpdated,
      staffDirectory: nextStaff,
      staffDirectoryCustomized: nextCustomized,
      document: newDoc
    }, true);
    this.queueCloudSyncPatch({
      schoolProfile: {
        ...cleanUpdated,
        staffDirectory: nextStaff,
        staffDirectoryCustomized: nextCustomized
      }
    });
  }

  getStaffDirectory() {
    if (this.state.staffDirectoryCustomized && Array.isArray(this.state.staffDirectory)) {
      return normalizeStaffDirectory(this.state.staffDirectory);
    }
    return mergeStaffDirectoryWithDefaults(this.state.staffDirectory, DEFAULT_TEACHERS);
  }

  setStaffDirectory(nextList = [], { customized = true } = {}) {
    const cleanList = normalizeStaffDirectory(nextList);
    this.updateSchoolProfile({
      staffDirectory: cleanList,
      staffDirectoryCustomized: Boolean(customized)
    });
    return cleanList;
  }

  addStaffMember(entry = {}) {
    const current = this.getStaffDirectory();
    const rec = normalizeTeacherRecord({
      ...entry,
      id: entry.id || `guru-${Date.now()}-${Math.random().toString(36).slice(2, 5)}`
    }, current.length);
    if (!rec) return null;
    const filtered = current.filter(t => t.baseName.toLowerCase() !== rec.baseName.toLowerCase());
    this.setStaffDirectory([rec, ...filtered], { customized: true });
    return rec;
  }

  updateStaffMember(id, patch = {}) {
    const current = this.getStaffDirectory();
    let updatedItem = null;
    const next = current.map((item, idx) => {
      if (item.id !== id) return item;
      updatedItem = normalizeTeacherRecord({ ...item, ...patch, id }, idx);
      return updatedItem || item;
    });
    this.setStaffDirectory(next, { customized: true });
    return updatedItem;
  }

  removeStaffMember(id) {
    const current = this.getStaffDirectory();
    const next = current.filter(item => item.id !== id);
    this.setStaffDirectory(next, { customized: true });
    return next.length !== current.length;
  }

  resetStaffDirectory() {
    const cleanDefaults = normalizeStaffDirectory(DEFAULT_TEACHERS);
    this.updateSchoolProfile({
      staffDirectory: cleanDefaults,
      staffDirectoryCustomized: false
    });
    return cleanDefaults;
  }

  saveSchoolProfile(profile) {
    this.saveToIndexedDb(STORE_SCHOOL, this._unitKey('profile'), profile);
  }

  saveKopGallery(gallery) {
    this.saveToIndexedDb(STORE_KOP_GALLERY, this._unitKey('gallery_list'), gallery);
  }

  setAuthSessionData({ user = null, permissions = null, driveStatus = null, simdikStatus = null, users = null, unitId = '' } = {}) {
    const patch = {};
    if (user !== undefined) patch.authUser = user;
    const resolvedUnit = unitId
      || (user?.unitId === 'smp' ? 'smp' : (user?.unitId === 'smk' ? 'smk' : (user?.defaultUnit || '')));
    if (resolvedUnit) {
      const cleanUnit = normalizeUnitId(resolvedUnit);
      patch.activeUnitId = cleanUnit;
      setActiveWorkspaceUnitId(cleanUnit);
    }
    if (permissions) patch.authPermissions = { ...DEFAULT_ACCESS_PERMISSIONS, ...permissions };
    if (driveStatus) patch.driveStatus = { ...this.state.driveStatus, ...driveStatus };
    if (simdikStatus) patch.simdikStatus = { ...this.state.simdikStatus, ...simdikStatus };
    if (Array.isArray(users)) patch.managedUsers = users;
    this.setState(patch, false);
  }

  clearAuthState() {
    clearStoredAuthToken();
    this.cloudSyncQueue = {};
    if (this.cloudSyncTimer) {
      clearTimeout(this.cloudSyncTimer);
      this.cloudSyncTimer = null;
    }
    if (this.privateSyncTimer) {
      clearTimeout(this.privateSyncTimer);
      this.privateSyncTimer = null;
    }
    this.undoStack = [];
    this.redoStack = [];
    const defaultSchool = getDefaultSchoolProfileForUnit(this.getActiveUnitId());
    this.suppressCloudSync = true;
    try {
      this.setState({
        authUser: null,
        authPermissions: { ...DEFAULT_ACCESS_PERMISSIONS },
        managedUsers: [],
        cloudSyncState: 'local',
        privateSyncState: 'local',
        chatSessions: [],
        activeChatId: '',
        chatAutoApply: false,
        smartDocument: null,
        activeUploadedDocx: null,
        activeVaultId: null,
        activeSmartVaultId: null,
        outgoingLetters: [],
        incomingLetters: [],
        generalDocuments: [],
        generalDocFolders: [],
        studentCases: [],
        pendingCaseLetterLink: null,
        pendingKepsekRevision: null,
        document: createEmptyDocumentModel(defaultSchool, this.getLetterOptions())
      }, false);
    } finally {
      this.suppressCloudSync = false;
    }
  }

  mergeApiVaultWithRemote(localVault = [], remoteVaultObj = null) {
    const remoteItems = Array.isArray(remoteVaultObj?.items) ? remoteVaultObj.items : [];
    const byId = new Map();
    for (const item of localVault) {
      if (item?.id) byId.set(item.id, { ...item });
    }
    for (const item of remoteItems) {
      if (!item?.id) continue;
      const prev = byId.get(item.id);
      if (!prev) {
        byId.set(item.id, { ...item });
      } else {
        const prevTs = Number(prev.updatedAt || prev.createdAt || 0);
        const remoteTs = Number(item.updatedAt || item.createdAt || 0);
        if (remoteTs >= prevTs || !prev.apiKey) {
          byId.set(item.id, { ...prev, ...item });
        }
      }
    }
    const { items: hydrated } = backfillBuiltinVaultEntries(Array.from(byId.values()));
    const activeId = remoteVaultObj?.activeApiId || hydrated.find(v => v.isActive)?.id || hydrated[0]?.id || 'gemini-auto';
    return {
      activeId,
      items: hydrated.map(v => ({ ...v, isActive: v.id === activeId }))
    };
  }

  applyRemoteBootstrap(payload = {}) {
    if (!payload || !payload.ok) return;
    this.suppressCloudSync = true;
    this.undoStack = [];
    this.redoStack = [];
    try {
      const ws = payload.workspace || {};
      const resolvedUser = payload.user || this.state.authUser;
      const unitId = normalizeUnitId(
        payload.unitId || ws.unitId || (resolvedUser?.unitId === 'smp' ? 'smp' : (resolvedUser?.defaultUnit || this.state.activeUnitId || 'smk'))
      );
      setActiveWorkspaceUnitId(unitId);

      const defaultSchool = getDefaultSchoolProfileForUnit(unitId);
      const normalizedSchool = normalizeSchoolProfileNaming({
        ...defaultSchool,
        ...(ws.schoolProfile || {}),
        unitId
      });

      const unifiedBaseGallery = getUnifiedKopGallery(unitId);
      const rawRemoteGallery = Array.isArray(ws.kopGallery) && ws.kopGallery.length > 0
        ? ws.kopGallery.map(k => (unitId === 'smk' ? {
            ...k,
            name: normalizeSmkText(k.name),
            description: normalizeSmkText(k.description),
            dataUrl: sanitizeSvgKopDataUrl(
              typeof k.dataUrl === 'string' && k.dataUrl.startsWith('data:image/svg+xml')
                ? k.dataUrl.replace(/SMKS(?=(%20|\s))/g, 'SMK')
                : k.dataUrl
            )
          } : { ...k, dataUrl: sanitizeSvgKopDataUrl(k.dataUrl) }))
        : [];
      const seenKopIds = new Set(rawRemoteGallery.map(k => k?.id).filter(Boolean));
      const resolvedGallery = [
        ...rawRemoteGallery,
        ...unifiedBaseGallery.filter(k => k?.id && !seenKopIds.has(k.id))
      ];

      const resolvedVaultBase = (Array.isArray(ws.letterVault) && ws.letterVault.length > 0)
        ? upgradeVaultStNomor(ws.letterVault, unitId)
        : buildDefaultVaultForUnit(unitId);
      const resolvedVault = this._mergeVaultCloudWithLocalCache(
        resolvedVaultBase,
        this.state.letterVault
      );

      // Pulihkan Ruang Kerja Pribadi & Chat AI eksklusif untuk akun + unit ini saja
      const priv = payload.privateWorkspace && typeof payload.privateWorkspace === 'object'
        ? payload.privateWorkspace
        : null;

      let scopedOpts = priv?.letterOptions
        ? normalizePageSetupOptions(priv.letterOptions)
        : null;
      let scopedChatSessions = Array.isArray(priv?.chatSessions) ? priv.chatSessions : null;
      let scopedActiveChatId = priv?.activeChatId !== undefined ? String(priv.activeChatId || '') : null;
      let scopedAutoApply = priv?.chatAutoApply !== undefined ? Boolean(priv.chatAutoApply) : null;

      if (typeof localStorage !== 'undefined' && resolvedUser?.id) {
        const scope = `u_${unitId}__usr_${resolvedUser.id}`;
        try {
          if (!scopedOpts) {
            const rawOpt = localStorage.getItem(`letter_options__${scope}`);
            if (rawOpt) scopedOpts = normalizePageSetupOptions(JSON.parse(rawOpt));
          }
          if (!scopedChatSessions) {
            const rawChats = localStorage.getItem(`ai_chat_sessions_v2__${scope}`);
            if (rawChats) {
              const parsedChats = JSON.parse(rawChats);
              if (Array.isArray(parsedChats)) scopedChatSessions = parsedChats;
            }
          }
          if (scopedActiveChatId === null) {
            scopedActiveChatId = localStorage.getItem(`ai_active_chat_id_v2__${scope}`) || '';
          }
          if (scopedAutoApply === null) {
            scopedAutoApply = localStorage.getItem(`ai_chat_auto_apply_v2__${scope}`) === 'true';
          }
        } catch {}
      }

      const finalOpts = scopedOpts || {
        paperSize: 'a4',
        orientation: 'portrait',
        margins: { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 },
        fontFamily: 'Times New Roman',
        fontSize: '12',
        lineSpacing: '1.15',
        paragraphSpacing: '6',
        showKop: true,
        pageNumbering: { ...PAGE_NUMBERING_DEFAULT },
        headerFooter: { ...HEADER_FOOTER_DEFAULT },
        watermark: { ...WATERMARK_DEFAULT }
      };

      const leanCloudSchool = stripLargeProfileMedia(normalizedSchool);
      const nextDoc = priv?.document && typeof priv.document === 'object'
        ? (!priv.document.isBlankDraft
            ? upgradeDraftDocStNomor({
                ...priv.document,
                blocks: (priv.document.blocks || []).map(b => (
                  b?.type === 'letterKop' ? { ...b, school: leanCloudSchool, image: leanCloudSchool.kopImage || b.image } : b
                ))
              }, unitId)
            : createEmptyDocumentModel(normalizedSchool, finalOpts))
        : createEmptyDocumentModel(normalizedSchool, finalOpts);

      const resolvedStaffFromCloud = resolveStaffDirectoryForProfile(ws.schoolProfile || {});
      const staffCustomFlag = Boolean(ws.schoolProfile?.staffDirectoryCustomized);
      const mergedOutgoing = this._mergeOutgoingCloudWithLocalCache(
        Array.isArray(ws.outgoingLetters) ? ws.outgoingLetters : [],
        this.state.outgoingLetters
      );
      const remoteSmartDoc = priv?.smartDocument ? upgradeDraftDocStNomor(priv.smartDocument, unitId) : null;
      const syncLocalRec = resolvedUser?.id ? this._loadSmartDraftLocalSync(`u_${unitId}__usr_${resolvedUser.id}`) : null;
      const localSmartDoc = syncLocalRec?.smartDocument ? upgradeDraftDocStNomor(syncLocalRec.smartDocument, unitId) : null;
      const preferredSmartDoc = pickPreferredSmartDraft(remoteSmartDoc, localSmartDoc);
      const localWonOverRemote = Boolean(preferredSmartDoc && localSmartDoc && preferredSmartDoc === localSmartDoc && preferredSmartDoc !== remoteSmartDoc);

      const nextPatch = {
        authUser: resolvedUser,
        activeUnitId: unitId,
        authPermissions: payload.permissions ? { ...DEFAULT_ACCESS_PERMISSIONS, ...payload.permissions } : this.state.authPermissions,
        driveStatus: payload.driveStatus ? { ...this.state.driveStatus, ...payload.driveStatus } : this.state.driveStatus,
        simdikStatus: payload.simdikStatus ? { ...this.state.simdikStatus, ...payload.simdikStatus } : this.state.simdikStatus,
        cloudSyncState: 'synced',
        privateSyncState: priv ? 'synced' : 'local',
        cloudLastSyncAt: payload.syncedAt || new Date().toISOString(),
        syncRev: Number(payload.syncRev || payload.rev) || this.state.syncRev || 1,
        schoolProfile: normalizedSchool,
        staffDirectory: resolvedStaffFromCloud,
        staffDirectoryCustomized: staffCustomFlag,
        kopGallery: resolvedGallery,
        letterVault: resolvedVault,
        agendaBook: Array.isArray(ws.agendaBook) ? ws.agendaBook : [],
        outgoingLetters: mergedOutgoing,
        incomingLetters: Array.isArray(ws.incomingLetters) ? ws.incomingLetters : [],
        generalDocuments: Array.isArray(ws.generalDocuments) ? filterAndSortGeneralDocs(ws.generalDocuments, { sortBy: 'newest' }) : [],
        generalDocFolders: Array.isArray(ws.generalDocFolders) ? ws.generalDocFolders : [],
        studentCases: Array.isArray(ws.studentCases) ? ws.studentCases : [],
        letterOptions: finalOpts,
        document: nextDoc,
        smartDocument: preferredSmartDoc,
        activeUploadedDocx: null,
        activeVaultId: priv?.activeVaultId || null,
        activeSmartVaultId: localWonOverRemote
          ? (syncLocalRec?.activeSmartVaultId ?? priv?.activeSmartVaultId ?? null)
          : (priv?.activeSmartVaultId || null),
        pendingKepsekRevision: null,
        chatSessions: scopedChatSessions || [],
        activeChatId: scopedActiveChatId || '',
        chatAutoApply: Boolean(scopedAutoApply)
      };
      if (Array.isArray(payload.users)) {
        nextPatch.managedUsers = payload.users;
      }
      if (ws.apiVault?.items) {
        const mergedApi = this.mergeApiVaultWithRemote(this.state.apiVault, ws.apiVault);
        nextPatch.apiVault = mergedApi.items;
        nextPatch.activeApiId = mergedApi.activeId;
      }

      this.setState(nextPatch, false);
      this.saveOutgoingLetters(nextPatch.outgoingLetters);
      this.saveIncomingLetters(nextPatch.incomingLetters);
      this.saveGeneralDocuments(nextPatch.generalDocuments);
      this.saveGeneralDocFolders(nextPatch.generalDocFolders);
      this.saveStudentCases(nextPatch.studentCases);
      this.saveLetterVault(nextPatch.letterVault);
      this._persistChatSessions(nextPatch.chatSessions, nextPatch.activeChatId);
      if (typeof localStorage !== 'undefined' && resolvedUser?.id) {
        try {
          const scope = `u_${unitId}__usr_${resolvedUser.id}`;
          localStorage.setItem(`letter_options__${scope}`, JSON.stringify(finalOpts));
        } catch {}
      }
      this.syncActiveDocumentNumberToNextOutgoing(false);

      // Bila cloud pribadi masih kosong atau IndexedDB memiliki draf Word Pro lebih baru, rekonsiliasi secara aman
      if (resolvedUser?.id) {
        this._restorePrivateWorkspaceFromIdbIfEmpty(unitId, resolvedUser.id, normalizedSchool, finalOpts, {
          hasRemotePrivate: Boolean(priv)
        });
      }
      if (localWonOverRemote) {
        setTimeout(() => this.queuePrivateWorkspaceSync(false), 300);
      }
    } finally {
      this.suppressCloudSync = false;
    }
  }

  /**
   * Menerapkan perubahan ringan ACC Kepala Sekolah / TU saja tanpa menyentuh ruang kerja, kanvas, profil, maupun chat AI user lain.
   */
  applyLiveWorkspaceDelta(payload = {}) {
    if (!payload || !payload.ok || !payload.changed) return false;
    if (payload.unitId && normalizeUnitId(payload.unitId) !== this.getActiveUnitId()) {
      return false;
    }
    this.suppressCloudSync = true;
    try {
      const ws = payload.workspace || {};
      const nextPatch = {
        syncRev: Number(payload.rev || payload.syncRev) || this.state.syncRev || 1,
        cloudSyncState: 'synced',
        cloudLastSyncAt: payload.syncedAt || new Date().toISOString()
      };

      if (payload.permissions) {
        nextPatch.authPermissions = { ...DEFAULT_ACCESS_PERMISSIONS, ...payload.permissions };
      }
      if (Array.isArray(ws.outgoingLetters)) {
        nextPatch.outgoingLetters = this._mergeOutgoingCloudWithLocalCache(
          ws.outgoingLetters,
          this.state.outgoingLetters
        );
      }
      if (Array.isArray(ws.incomingLetters)) {
        nextPatch.incomingLetters = ws.incomingLetters;
      }
      if (Array.isArray(ws.generalDocuments)) {
        nextPatch.generalDocuments = filterAndSortGeneralDocs(ws.generalDocuments, { sortBy: 'newest' });
      }
      if (Array.isArray(ws.generalDocFolders)) {
        nextPatch.generalDocFolders = ws.generalDocFolders;
      }
      if (Array.isArray(ws.studentCases)) {
        nextPatch.studentCases = ws.studentCases;
      }

      this.setState(nextPatch, false);

      if (nextPatch.incomingLetters) {
        this.saveIncomingLetters(nextPatch.incomingLetters);
      }
      if (nextPatch.generalDocuments) {
        this.saveGeneralDocuments(nextPatch.generalDocuments);
      }
      if (nextPatch.generalDocFolders) {
        this.saveGeneralDocFolders(nextPatch.generalDocFolders);
      }
      if (nextPatch.studentCases) {
        this.saveStudentCases(nextPatch.studentCases);
      }

      if (nextPatch.outgoingLetters) {
        this.saveOutgoingLetters(nextPatch.outgoingLetters);
        this._emitOutgoingUpdated('sync_delta', null);
        let verificationUpdated = false;
        const stdOutId = this.state.document?.verification?.outgoingId;
        if (stdOutId) {
          const matchedStd = nextPatch.outgoingLetters.find(x => x.id === stdOutId);
          if (!matchedStd && this.state.document.verification.cloudSynced) {
            this.state.document.verification = null;
            this.state.document.qrPlacement = null;
            verificationUpdated = true;
          } else if (matchedStd && (
            matchedStd.verificationStatus !== this.state.document.verification.verificationStatus ||
            matchedStd.qrDataUrl !== this.state.document.verification.qrDataUrl
          )) {
            this.state.document.verification = {
              ...this.state.document.verification,
              isVerifiedSah: Boolean(matchedStd.isVerifiedSah),
              verificationStatus: matchedStd.verificationStatus,
              accStatus: matchedStd.accStatus || '',
              verificationId: matchedStd.verificationId || '',
              verificationUrl: matchedStd.verificationUrl || '',
              qrDataUrl: matchedStd.qrDataUrl || '',
              rejectedReason: matchedStd.rejectedReason || ''
            };
            verificationUpdated = true;
          }
        }
        const smartOutId = this.state.smartDocument?.verification?.outgoingId;
        if (smartOutId) {
          const matchedSmart = nextPatch.outgoingLetters.find(x => x.id === smartOutId);
          if (!matchedSmart && this.state.smartDocument.verification.cloudSynced) {
            this.state.smartDocument.verification = null;
            this.state.smartDocument.qrPlacement = null;
            verificationUpdated = true;
          } else if (matchedSmart && (
            matchedSmart.verificationStatus !== this.state.smartDocument.verification.verificationStatus ||
            matchedSmart.qrDataUrl !== this.state.smartDocument.verification.qrDataUrl
          )) {
            this.state.smartDocument.verification = {
              ...this.state.smartDocument.verification,
              isVerifiedSah: Boolean(matchedSmart.isVerifiedSah),
              verificationStatus: matchedSmart.verificationStatus,
              accStatus: matchedSmart.accStatus || '',
              verificationId: matchedSmart.verificationId || '',
              verificationUrl: matchedSmart.verificationUrl || '',
              qrDataUrl: matchedSmart.qrDataUrl || '',
              rejectedReason: matchedSmart.rejectedReason || ''
            };
            verificationUpdated = true;
          }
        }
        if (verificationUpdated && typeof window !== 'undefined' && typeof CustomEvent !== 'undefined') {
          window.dispatchEvent(new CustomEvent('docbuilder:verification-updated'));
        }
      }
      return true;
    } finally {
      this.suppressCloudSync = false;
    }
  }

  _mergeVaultCloudWithLocalCache(remoteList = [], localList = []) {
    const remoteArr = Array.isArray(remoteList) ? remoteList : [];
    const localArr = Array.isArray(localList) ? localList : [];
    const deletedSet = new Set(Array.isArray(this.pendingVaultDeletedIds) ? this.pendingVaultDeletedIds : []);
    const localById = new Map(localArr.filter(x => x?.id).map(x => [x.id, x]));
    const byId = new Map();

    for (const r of remoteArr) {
      if (!r?.id || deletedSet.has(r.id)) continue;
      let next = r;
      const localMatch = localById.get(r.id);
      if (localMatch && r.hasExternalDetail && !r.document && !r.smartPagesSnapshot?.pages?.length) {
        const locTs = Date.parse(localMatch.updatedAt || localMatch.createdAt || '') || 0;
        const remTs = Date.parse(r.updatedAt || r.createdAt || '') || 0;
        if (locTs >= remTs || !remTs) {
          const hasLocalBody = Boolean(
            localMatch.document ||
            localMatch.smartPagesSnapshot?.pages?.length ||
            localMatch.uploadedDocx?.paragraphs?.length
          );
          if (hasLocalBody) {
            next = {
              ...r,
              ...(localMatch.document ? { document: localMatch.document } : {}),
              ...(localMatch.smartPagesSnapshot?.pages?.length ? { smartPagesSnapshot: localMatch.smartPagesSnapshot } : {}),
              ...(Array.isArray(localMatch.versionHistory) && localMatch.versionHistory.length > 0 ? { versionHistory: localMatch.versionHistory } : {}),
              ...(localMatch.uploadedDocx ? { uploadedDocx: localMatch.uploadedDocx } : {})
            };
          }
        }
      }
      byId.set(r.id, next);
    }
    for (const loc of localArr) {
      if (!loc?.id || deletedSet.has(loc.id)) continue;
      if (loc.pendingVaultSync) {
        const rem = byId.get(loc.id);
        const locTs = Date.parse(loc.updatedAt || loc.createdAt || '') || 0;
        const remTs = Date.parse(rem?.updatedAt || rem?.createdAt || '') || 0;
        if (!rem || locTs >= remTs) {
          byId.set(loc.id, loc);
        }
      }
    }
    return Array.from(byId.values());
  }

  _mergeOutgoingCloudWithLocalCache(remoteList = [], localList = []) {
    const remoteArr = Array.isArray(remoteList) ? remoteList : [];
    const localArr = Array.isArray(localList) ? localList : [];
    const localById = new Map(localArr.filter(x => x?.id).map(x => [x.id, x]));
    const seenIds = new Set();

    const merged = remoteArr.map((r) => {
      if (!r?.id) return r;
      seenIds.add(r.id);
      const localMatch = localById.get(r.id);
      let next = r;
      if (r.hasExternalSnapshot && !r.smartPagesSnapshot?.pages?.length && localMatch?.smartPagesSnapshot?.pages?.length) {
        next = { ...next, smartPagesSnapshot: localMatch.smartPagesSnapshot, pendingCloudSync: false, cloudSyncError: '' };
      }
      if (localMatch?.qrPlacement) {
        const locQrTs = Date.parse(localMatch.qrPlacementUpdatedAt || '') || Number(localMatch.qrPlacementUpdatedAt) || 0;
        const remQrTs = Date.parse(r.qrPlacementUpdatedAt || '') || Number(r.qrPlacementUpdatedAt) || 0;
        if (localMatch.pendingQrPlacementSync || locQrTs > remQrTs || (localMatch.qrPlacement.customPositioned && !r.qrPlacement?.customPositioned)) {
          next = {
            ...next,
            qrPlacement: localMatch.qrPlacement,
            qrPlacementUpdatedAt: localMatch.qrPlacementUpdatedAt || Date.now(),
            ...(localMatch.pendingQrPlacementSync ? { pendingQrPlacementSync: true } : {}),
            ...(next.documentSnapshot ? { documentSnapshot: { ...next.documentSnapshot, qrPlacement: localMatch.qrPlacement } } : {})
          };
        }
      }
      return next;
    });

    for (const loc of localArr) {
      if (loc?.id && !seenIds.has(loc.id) && loc.pendingCloudSync) {
        merged.push(loc);
      }
    }

    return merged.sort((a, b) => {
      const yDiff = Number(b?.year || 0) - Number(a?.year || 0);
      if (yDiff !== 0) return yDiff;
      return (Number(b?.sequenceNumber) || 0) - (Number(a?.sequenceNumber) || 0);
    });
  }

  upsertOutgoingLetterFromCloud(item) {
    if (!item?.id) return item;
    const isUnifiedAllScope = this.state.authUser?.unitId === 'all' || this.state.authUser?.role === 'admin';
    if (!isUnifiedAllScope && item.unitId && normalizeUnitId(item.unitId) !== this.getActiveUnitId()) {
      return item;
    }
    const list = this.getOutgoingLetters();
    const prev = list.find(x => x.id === item.id);
    let hydratedItem = (
      item.hasExternalSnapshot && !item.smartPagesSnapshot?.pages?.length && prev?.smartPagesSnapshot?.pages?.length
    )
      ? { ...item, smartPagesSnapshot: prev.smartPagesSnapshot }
      : item;
    if (prev?.qrPlacement) {
      const prevQrTs = Date.parse(prev.qrPlacementUpdatedAt || '') || Number(prev.qrPlacementUpdatedAt) || 0;
      const itemQrTs = Date.parse(item.qrPlacementUpdatedAt || '') || Number(item.qrPlacementUpdatedAt) || 0;
      if (prev.pendingQrPlacementSync || prevQrTs > itemQrTs || (prev.qrPlacement.customPositioned && !item.qrPlacement?.customPositioned)) {
        hydratedItem = {
          ...hydratedItem,
          qrPlacement: prev.qrPlacement,
          qrPlacementUpdatedAt: prev.qrPlacementUpdatedAt || Date.now(),
          ...(prev.pendingQrPlacementSync ? { pendingQrPlacementSync: true } : {}),
          ...(hydratedItem.documentSnapshot ? { documentSnapshot: { ...hydratedItem.documentSnapshot, qrPlacement: prev.qrPlacement } } : {})
        };
      }
    }
    const exists = Boolean(prev);
    const updated = (exists ? list.map(x => (x.id === hydratedItem.id ? hydratedItem : x)) : [hydratedItem, ...list]).sort((a, b) => {
      const yDiff = Number(b.year || 0) - Number(a.year || 0);
      if (yDiff !== 0) return yDiff;
      return (Number(b.sequenceNumber) || 0) - (Number(a.sequenceNumber) || 0);
    });
    this.setState({ outgoingLetters: updated }, false);
    this.saveOutgoingLetters(updated);
    this._emitOutgoingUpdated('upsert', hydratedItem);
    return hydratedItem;
  }

  _emitOutgoingUpdated(action = 'update', item = null) {
    if (typeof window !== 'undefined' && typeof CustomEvent !== 'undefined') {
      window.dispatchEvent(new CustomEvent('docbuilder:outgoing-updated', { detail: { action, item } }));
    }
  }

  buildPrivateWorkspaceSnapshot() {
    const cleanProfile = (sp) => {
      if (!sp || typeof sp !== 'object') return sp;
      const out = { ...sp };
      if (typeof out.kopImage === 'string' && out.kopImage.length > 512) out.kopImage = '';
      if (typeof out.logo === 'string' && out.logo.length > 512) out.logo = '';
      if (typeof out.principalSignatureImage === 'string' && out.principalSignatureImage.length > 512) out.principalSignatureImage = '';
      if (typeof out.adminFinanceSignatureImage === 'string' && out.adminFinanceSignatureImage.length > 512) out.adminFinanceSignatureImage = '';
      if (typeof out.smpPrincipalSignatureImage === 'string' && out.smpPrincipalSignatureImage.length > 512) out.smpPrincipalSignatureImage = '';
      if (out.smpProfile && typeof out.smpProfile === 'object') out.smpProfile = cleanProfile(out.smpProfile);
      if (Array.isArray(out.kopGallery)) delete out.kopGallery;
      return out;
    };
    const cleanDocMedia = (doc) => {
      if (!doc || typeof doc !== 'object') return doc;
      const out = { ...doc };
      if (out.letterData && typeof out.letterData === 'object') {
        out.letterData = {
          ...out.letterData,
          ...(typeof out.letterData.kopImage === 'string' && out.letterData.kopImage.length > 512 ? { kopImage: '' } : {}),
          ...(out.letterData.schoolProfile ? { schoolProfile: cleanProfile(out.letterData.schoolProfile) } : {})
        };
      }
      if (Array.isArray(out.blocks)) {
        out.blocks = out.blocks.map((blk) => (blk?.type === 'letterKop' && blk.school
          ? { ...blk, school: cleanProfile(blk.school) }
          : blk));
      }
      return out;
    };
    const cleanSmartDoc = (sd) => {
      if (!sd || typeof sd !== 'object') return sd;
      return {
        ...sd,
        ...(sd.schoolProfile ? { schoolProfile: cleanProfile(sd.schoolProfile) } : {}),
        ...(sd.pendingDocModel ? { pendingDocModel: cleanDocMedia(sd.pendingDocModel) } : {}),
        ...(sd.verification ? {
          verification: {
            ...sd.verification,
            ...(typeof sd.verification.signerSignatureImage === 'string' && sd.verification.signerSignatureImage.length > 512 ? { signerSignatureImage: '' } : {})
          }
        } : {})
      };
    };
    const cleanChats = (Array.isArray(this.state.chatSessions) ? this.state.chatSessions : []).slice(0, 40).map((s) => ({
      ...s,
      messages: (s.messages || []).slice(-30).map((m) => {
        const cleanM = { ...m };
        delete cleanM.appliedModel;
        delete cleanM.rawDocModel;
        delete cleanM.planSnapshot;
        if (Array.isArray(cleanM.attachments)) {
          cleanM.attachments = cleanM.attachments.map(({ base64Data, dataUrl, ...meta }) => meta);
        }
        if (typeof cleanM.text === 'string' && cleanM.text.length > 24000) {
          cleanM.text = `${cleanM.text.slice(0, 24000)}…`;
        }
        return cleanM;
      })
    }));
    return {
      unitId: this.getActiveUnitId(),
      document: cleanDocMedia(this.state.document || null),
      smartDocument: cleanSmartDoc(this.state.smartDocument || null),
      currentLetterForm: this.state.currentLetterForm || null,
      letterOptions: this.getLetterOptions(),
      activeVaultId: this.state.activeVaultId || null,
      activeSmartVaultId: this.state.activeSmartVaultId || null,
      chatSessions: cleanChats,
      activeChatId: this.state.activeChatId || '',
      chatAutoApply: Boolean(this.state.chatAutoApply),
      updatedAt: new Date().toISOString()
    };
  }

  queuePrivateWorkspaceSync(immediate = false) {
    if (this.suppressCloudSync || typeof window === 'undefined') return;
    if (!this.state.authUser?.id || !getStoredAuthToken()) return;
    if (this.privateSyncTimer) clearTimeout(this.privateSyncTimer);
    if (immediate) {
      this.flushPrivateWorkspaceNow();
      return;
    }
    this.privateSyncTimer = setTimeout(() => {
      this.flushPrivateWorkspaceNow();
    }, 1600);
  }

  async flushPrivateWorkspaceNow() {
    if (this.privateSyncTimer) {
      clearTimeout(this.privateSyncTimer);
      this.privateSyncTimer = null;
    }
    if (!this.state.authUser?.id || !getStoredAuthToken()) return false;
    const unitId = this.getActiveUnitId();
    const snapshot = this.buildPrivateWorkspaceSnapshot();
    this.setState({ privateSyncState: 'saving' }, false);
    const res = await savePrivateWorkspaceCloud(snapshot, unitId);
    if (res.ok) {
      this.suppressCloudSync = true;
      try {
        this.setState({ privateSyncState: 'saved' }, false);
      } finally {
        this.suppressCloudSync = false;
      }
      return true;
    }
    this.suppressCloudSync = true;
    try {
      this.setState({ privateSyncState: 'error' }, false);
    } finally {
      this.suppressCloudSync = false;
    }
    return false;
  }

  queueCloudSyncPatch(patch = {}, immediate = false) {
    if (this.suppressCloudSync || typeof window === 'undefined') return;
    if (!this.state.authUser || !getStoredAuthToken()) return;

    const mergedDeleted = Array.isArray(this.cloudSyncQueue.deletedIds) || Array.isArray(patch.deletedIds)
      ? Array.from(new Set([...(this.cloudSyncQueue.deletedIds || []), ...(patch.deletedIds || [])]))
      : undefined;
    this.cloudSyncQueue = {
      ...this.cloudSyncQueue,
      ...patch,
      ...(mergedDeleted ? { deletedIds: mergedDeleted } : {})
    };
    if (this.cloudSyncTimer) clearTimeout(this.cloudSyncTimer);
    if (immediate) {
      this.flushCloudSyncQueue();
      return;
    }
    this.cloudSyncTimer = setTimeout(() => {
      this.flushCloudSyncQueue();
    }, 350);
  }

  async flushCloudSyncQueue() {
    this.cloudSyncTimer = null;
    const payload = { ...this.cloudSyncQueue };
    this.cloudSyncQueue = {};
    if (Object.keys(payload).length === 0 || !getStoredAuthToken()) return true;

    if (payload.letterVault && Array.isArray(this.pendingVaultDeletedIds) && this.pendingVaultDeletedIds.length > 0) {
      payload.deletedIds = Array.from(new Set([...(payload.deletedIds || []), ...this.pendingVaultDeletedIds]));
    }

    this.setState({ cloudSyncState: 'syncing' }, false);
    const activeUnit = this.getActiveUnitId();
    const res = await saveWorkspaceStatePatch({ ...payload, activeUnitId: activeUnit }, activeUnit);
    if (res.ok) {
      if (Array.isArray(this.state.letterVault) && this.state.letterVault.some(v => v?.pendingVaultSync)) {
        const cleared = this.state.letterVault.map(v => (v?.pendingVaultSync ? { ...v, pendingVaultSync: false } : v));
        this.suppressCloudSync = true;
        try {
          this.setState({ letterVault: cleared }, false);
          this.saveLetterVault(cleared);
        } finally {
          this.suppressCloudSync = false;
        }
      }
      if (Array.isArray(payload.deletedIds)) {
        this.pendingVaultDeletedIds = (this.pendingVaultDeletedIds || []).filter(id => !payload.deletedIds.includes(id));
      }
      this.setState({
        cloudSyncState: 'synced',
        cloudLastSyncAt: res.syncedAt || new Date().toISOString()
      }, false);
      return true;
    }

    this.setState({ cloudSyncState: 'error' }, false);
    if (typeof window !== 'undefined' && typeof CustomEvent !== 'undefined') {
      window.dispatchEvent(new CustomEvent('docbuilder:cloud-sync-error', {
        detail: { error: res.error || 'Gagal menyinkronkan ke server cloud.', hasVaultPatch: Boolean(payload.letterVault) }
      }));
    }
    return false;
  }

  // --- PEMBARUAN FORM SURAT ---
  updateLetterForm(newFormData) {
    const updatedForm = { ...this.state.currentLetterForm, ...newFormData };
    const newDoc = this.regenerateActiveDocument(updatedForm, this.state.schoolProfile, this.state.letterOptions);

    this.setState({
      currentLetterForm: updatedForm,
      document: newDoc
    }, false);
  }

  getLetterOptions() {
    const cur = this.state.letterOptions || {};
    return {
      paperSize: cur.paperSize || 'a4',
      orientation: cur.orientation || 'portrait',
      margins: cur.margins || { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 },
      fontFamily: cur.fontFamily || 'Times New Roman',
      fontSize: String(cur.fontSize || '12'),
      lineSpacing: String(cur.lineSpacing || '1.15'),
      paragraphSpacing: String(cur.paragraphSpacing || '6'),
      showKop: cur.showKop !== undefined ? Boolean(cur.showKop) : true,
      pageNumbering: cur.pageNumbering && typeof cur.pageNumbering === 'object'
        ? { ...PAGE_NUMBERING_DEFAULT, ...cur.pageNumbering }
        : { ...PAGE_NUMBERING_DEFAULT },
      headerFooter: cur.headerFooter && typeof cur.headerFooter === 'object'
        ? { ...HEADER_FOOTER_DEFAULT, ...cur.headerFooter }
        : { ...HEADER_FOOTER_DEFAULT },
      watermark: cur.watermark && typeof cur.watermark === 'object'
        ? { ...WATERMARK_DEFAULT, ...cur.watermark }
        : { ...WATERMARK_DEFAULT }
    };
  }

  updateLetterOptions(opts) {
    const updatedOpts = normalizePageSetupOptions(opts, this.getLetterOptions());
    let currentDoc = this.state.document;
    if (currentDoc) {
      currentDoc = {
        ...currentDoc,
        profile: updatedOpts.paperSize === 'f4' ? 'suratDinasF4' : 'suratDinas',
        customMargins: updatedOpts.margins,
        paperSize: updatedOpts.paperSize,
        orientation: updatedOpts.orientation || 'portrait',
        pageSetup: updatedOpts
      };
    } else {
      currentDoc = this.regenerateActiveDocument(this.state.currentLetterForm, this.state.schoolProfile, updatedOpts);
    }

    this.setState({
      letterOptions: updatedOpts,
      document: currentDoc
    }, true);

    if (typeof localStorage !== 'undefined') {
      try {
        const uid = this.state.authUser?.id || '';
        const optKey = uid ? `letter_options__${this.getPrivateStorageScope()}` : 'letter_options';
        localStorage.setItem(optKey, JSON.stringify(updatedOpts));
      } catch (e) {}
    }
  }

  regenerateActiveDocument(formData, schoolProfile, options) {
    return suratKeteranganTemplate.generateDocumentModel(formData, schoolProfile, options);
  }

  // --- ZOOM LEMBAR KERTAS ---
  setZoomLevel(zoom, { fromUser = true } = {}) {
    const clamped = Math.max(50, Math.min(200, zoom));
    this.setState({
      zoomLevel: clamped,
      ...(fromUser ? { zoomUserAdjusted: true } : {})
    }, false);
  }

  // --- GUDANG API (API VAULT) METHODS ---
  getApiVault() {
    return this.state.apiVault || [];
  }

  getActiveApi() {
    const vault = this.getApiVault();
    const active = vault.find(a => a.id === this.state.activeApiId) || vault.find(a => a.isActive) || vault[0];
    return active;
  }

  setActiveApi(id) {
    const now = Date.now();
    const vault = this.getApiVault().map(item => ({
      ...item,
      isActive: item.id === id,
      updatedAt: item.id === id ? now : item.updatedAt
    }));
    this.setState({
      apiVault: vault,
      activeApiId: id
    });
    this.queueCloudSyncPatch({ apiVault: vault, activeApiId: id, replaceApiVault: true });
  }

  addApiVaultEntry(entry) {
    const now = Date.now();
    const newEntry = {
      id: entry.id || `api-${now}-${Math.random().toString(36).slice(2, 6)}`,
      label: entry.label || 'Koneksi AI Baru',
      provider: entry.provider || 'gemini',
      model: entry.model || 'gemini-2.0-flash',
      apiKey: entry.apiKey || '',
      baseUrl: entry.baseUrl || '',
      isActive: !!entry.isActive,
      createdAt: now,
      updatedAt: now
    };

    let vault = [...this.getApiVault()];
    if (newEntry.isActive) {
      vault = vault.map(v => ({ ...v, isActive: false }));
    }
    vault.push(newEntry);

    const nextActiveId = newEntry.isActive ? newEntry.id : this.state.activeApiId;
    this.setState({
      apiVault: vault,
      activeApiId: nextActiveId
    });
    this.queueCloudSyncPatch({ apiVault: vault, activeApiId: nextActiveId, replaceApiVault: true });
  }

  updateApiVaultEntry(id, patch) {
    const now = Date.now();
    const vault = this.getApiVault().map(item => {
      if (item.id === id) {
        return { ...item, ...patch, updatedAt: now };
      }
      if (patch.isActive && item.id !== id) {
        return { ...item, isActive: false };
      }
      return item;
    });

    const activeId = patch.isActive ? id : this.state.activeApiId;
    this.setState({ apiVault: vault, activeApiId: activeId });
    this.queueCloudSyncPatch({ apiVault: vault, activeApiId: activeId, replaceApiVault: true });
  }

  removeApiVaultEntry(id) {
    const vault = this.getApiVault().filter(item => item.id !== id);
    let activeId = this.state.activeApiId;
    if (activeId === id) {
      activeId = vault[0]?.id || '';
      if (vault[0]) vault[0].isActive = true;
    }
    this.setState({ apiVault: vault, activeApiId: activeId });
    this.queueCloudSyncPatch({ apiVault: vault, activeApiId: activeId, replaceApiVault: true });
  }

  // --- GUDANG KOP SURAT (KOP GALLERY) METHODS ---
  getKopGallery() {
    const raw = this.state.kopGallery || [];
    return raw.map(k => (k && typeof k.dataUrl === 'string' && k.dataUrl.startsWith('data:image/svg+xml')
      ? { ...k, dataUrl: sanitizeSvgKopDataUrl(k.dataUrl) }
      : k));
  }

  addKopGalleryEntry({ name, dataUrl, category = 'Kustom' }) {
    const newKop = {
      id: `kop-${Date.now()}`,
      name: name || `Kop Surat ${new Date().toLocaleDateString('id-ID')}`,
      category,
      isDefault: false,
      dataUrl,
      description: 'Diunggah oleh pengguna dan disimpan di galeri lokal.'
    };

    const gallery = [newKop, ...this.getKopGallery()];
    this.setState({ kopGallery: gallery });
    this.queueCloudSyncPatch({
      kopGallery: gallery,
      syncDriveItem: { type: 'kop', item: newKop }
    });
    return newKop;
  }

  removeKopGalleryEntry(id) {
    const gallery = this.getKopGallery().filter(k => k.id !== id);
    this.setState({ kopGallery: gallery });
    this.queueCloudSyncPatch({ kopGallery: gallery });
  }

  applyKopFromGallery(id) {
    const kop = this.getKopGallery().find(k => k.id === id);
    if (!kop) return;

    const kopUnit = kop.unitId === 'smp' || /\bsmp\b|kop-smp/i.test(`${kop.id || ''} ${kop.name || ''}`)
      ? 'smp'
      : 'smk';
    this.updateSchoolProfile({ kopImage: kop.dataUrl }, kopUnit);
    this.updateLetterOptions({ showKop: true });
    const curDoc = this.state.document;
    if (curDoc && Array.isArray(curDoc.blocks)) {
      const nextDoc = {
        ...curDoc,
        targetUnitId: kopUnit,
        blocks: curDoc.blocks.map(b => (b?.type === 'letterKop' ? { ...b, image: kop.dataUrl } : b))
      };
      this.setState({ document: nextDoc }, true);
    }
  }

  // --- GUDANG SURAT (LETTER VAULT) METHODS ---
  getLetterVault() {
    return this.state.letterVault || [];
  }

  buildVaultVersionSnapshot(entryLike = {}, note = 'Simpan Perubahan') {
    const actor = this.state.authUser?.displayName || this.state.authUser?.username || 'Pengguna';
    let docClone = null;
    if (entryLike.document && typeof entryLike.document === 'object') {
      try {
        docClone = JSON.parse(JSON.stringify(entryLike.document));
        const trimSnapshotProfile = (prof) => {
          if (!prof || typeof prof !== 'object') return prof;
          const base = stripLargeProfileMedia(prof);
          for (const key of ['kopImage', 'principalSignatureImage', 'adminFinanceSignatureImage']) {
            if (typeof base[key] === 'string' && base[key].length > 4000) {
              base[key] = '';
            }
          }
          return base;
        };
        if (docClone.letterData && typeof docClone.letterData === 'object') {
          for (const key of ['kopImage', 'principalSignatureImage', 'adminFinanceSignatureImage']) {
            if (typeof docClone.letterData[key] === 'string' && docClone.letterData[key].length > 4000) {
              docClone.letterData[key] = '';
            }
          }
          if (docClone.letterData.schoolProfile && typeof docClone.letterData.schoolProfile === 'object') {
            docClone.letterData.schoolProfile = trimSnapshotProfile(docClone.letterData.schoolProfile);
          }
        }
        if (Array.isArray(docClone.blocks)) {
          docClone.blocks = docClone.blocks.map((block) => {
            if (!block || typeof block !== 'object') return block;
            const limit = block.type === 'letterKop' ? 4000 : 120000;
            const nextBlock = { ...block };
            if (nextBlock.school && typeof nextBlock.school === 'object') {
              nextBlock.school = trimSnapshotProfile(nextBlock.school);
            }
            for (const imgKey of ['image', 'qrImage', 'src']) {
              if (typeof nextBlock[imgKey] === 'string' && nextBlock[imgKey].length > limit) {
                nextBlock[imgKey] = '';
              }
            }
            return nextBlock;
          });
        }
      } catch {
        docClone = null;
      }
    }
    let smartSnapClone = null;
    if (entryLike.smartPagesSnapshot && typeof entryLike.smartPagesSnapshot === 'object') {
      try {
        smartSnapClone = JSON.parse(JSON.stringify(entryLike.smartPagesSnapshot));
        if (typeof smartSnapClone.kopImage === 'string' && smartSnapClone.kopImage.length > 120000) {
          const existsInGallery = (this.state.kopGallery || []).some(k => k?.dataUrl === smartSnapClone.kopImage);
          if (existsInGallery) smartSnapClone.kopImage = '';
        }
      } catch {
        smartSnapClone = null;
      }
    }
    return {
      versionId: `ver-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      savedAt: new Date().toISOString(),
      savedBy: actor,
      note: String(note || 'Simpan Perubahan').trim().slice(0, 140),
      title: entryLike.title || 'Surat Dinas',
      nomorSurat: entryLike.nomorSurat || '-',
      perihal: entryLike.perihal || '-',
      document: docClone,
      ...(smartSnapClone ? { smartPagesSnapshot: smartSnapClone } : {})
    };
  }

  addLetterVaultEntry(entry) {
    const vault = this.getLetterVault();
    const initialHistory = Array.isArray(entry.versionHistory) && entry.versionHistory.length > 0
      ? entry.versionHistory.slice(0, 10)
      : (entry.document ? [this.buildVaultVersionSnapshot(entry, entry.versionNote || 'Versi Awal')] : []);
    const newEntry = {
      id: entry.id || `letter-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
      title: entry.title || 'Surat Dinas',
      nomorSurat: entry.nomorSurat || '-',
      tanggalSurat: entry.tanggalSurat || new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' }),
      category: entry.category || 'Surat Dinas',
      targetPerson: entry.targetPerson || '-',
      perihal: entry.perihal || '-',
      summary: entry.summary || '',
      isAiReference: entry.isAiReference !== undefined ? entry.isAiReference : true,
      isMasterTemplate: Boolean(entry.isMasterTemplate),
      isLockedTemplate: Boolean(entry.isLockedTemplate || entry.isMasterTemplate),
      source: entry.source || 'builder',
      unitId: entry.unitId || this.getActiveUnitId(),
      preferSmartCanvas: Boolean(entry.preferSmartCanvas),
      ...(entry.smartPagesSnapshot ? { smartPagesSnapshot: entry.smartPagesSnapshot } : {}),
      document: entry.document || null,
      uploadedDocx: entry.uploadedDocx || null,
      versionHistory: initialHistory,
      pendingVaultSync: Boolean(getStoredAuthToken()),
      createdAt: entry.createdAt || new Date().toISOString(),
      updatedAt: new Date().toISOString()
    };

    const updated = [newEntry, ...vault];
    this.setState({ letterVault: updated }, false);
    this.saveLetterVault(updated);
    this.queueCloudSyncPatch({
      letterVault: updated,
      replaceLetterVault: true,
      syncDriveItem: { type: 'vault', item: newEntry }
    }, entry.immediateSync !== false);
    return newEntry;
  }

  getActiveVaultId(mode = 'standard') {
    return mode === 'smart' ? (this.state.activeSmartVaultId || null) : (this.state.activeVaultId || null);
  }

  getActiveVaultEntry(mode = 'standard') {
    const id = this.getActiveVaultId(mode);
    if (!id) return null;
    return this.getLetterVault().find(item => item.id === id) || null;
  }

  findLetterVaultByTitle(title = '', excludeId = null) {
    const norm = String(title || '').trim().toLowerCase();
    if (!norm) return null;
    return this.getLetterVault().find(item =>
      item.id !== excludeId && String(item.title || '').trim().toLowerCase() === norm
    ) || null;
  }

  setActiveVaultId(id, mode = 'standard') {
    const patch = mode === 'smart'
      ? { activeSmartVaultId: id || null }
      : { activeVaultId: id || null };
    this.setState(patch, false);
    this.saveToIndexedDb(STORE_PROJECTS, this._projectKey('active_vault_refs'), {
      activeVaultId: this.state.activeVaultId || null,
      activeSmartVaultId: this.state.activeSmartVaultId || null
    });
  }

  updateLetterVaultEntry(id, updates, options = {}) {
    const vault = this.getLetterVault();
    const idx = vault.findIndex(item => item.id === id);
    if (idx === -1) return null;

    const currentEntry = vault[idx];
    const nextMerged = {
      ...currentEntry,
      ...updates,
      unitId: updates?.unitId || currentEntry.unitId || this.getActiveUnitId(),
      pendingVaultSync: Boolean(getStoredAuthToken()),
      updatedAt: new Date().toISOString()
    };
    if (updates && Object.prototype.hasOwnProperty.call(updates, 'smartPagesSnapshot') && !updates.smartPagesSnapshot) {
      delete nextMerged.smartPagesSnapshot;
    }

    if (updates && updates.document) {
      const existingHistory = Array.isArray(currentEntry.versionHistory) ? [...currentEntry.versionHistory] : [];
      if (existingHistory.length === 0 && currentEntry.document) {
        existingHistory.push(this.buildVaultVersionSnapshot(currentEntry, 'Versi Sebelumnya'));
      }
      const note = options.versionNote || updates.versionNote || 'Pembaruan Dokumen (Ctrl+S)';
      const newSnap = this.buildVaultVersionSnapshot(nextMerged, note);
      const latestDocStr = existingHistory[0]?.document ? JSON.stringify(existingHistory[0].document) : '';
      const nextDocStr = newSnap.document ? JSON.stringify(newSnap.document) : '';
      if (options.forceVersionSnapshot || !latestDocStr || latestDocStr !== nextDocStr) {
        nextMerged.versionHistory = [newSnap, ...existingHistory].slice(0, 10);
      } else {
        nextMerged.versionHistory = existingHistory.slice(0, 10);
      }
      delete nextMerged.versionNote;
    }

    const updated = vault.map((item, i) => (i === idx ? nextMerged : item));
    this.setState({ letterVault: updated }, false);
    this.saveLetterVault(updated);
    this.queueCloudSyncPatch({
      letterVault: updated,
      replaceLetterVault: true,
      syncDriveItem: { type: 'vault', item: nextMerged }
    }, options.immediate !== false);
    return nextMerged;
  }

  restoreLetterVaultVersion(vaultId, versionId) {
    const vault = this.getLetterVault();
    const entry = vault.find(item => item.id === vaultId);
    if (!entry) return null;
    const history = Array.isArray(entry.versionHistory) ? entry.versionHistory : [];
    const targetVer = history.find(v => v.versionId === versionId);
    if (!targetVer || !targetVer.document) return null;

    const restoredDoc = JSON.parse(JSON.stringify(targetVer.document));
    const restoredSmartSnap = targetVer.smartPagesSnapshot
      ? JSON.parse(JSON.stringify(targetVer.smartPagesSnapshot))
      : null;
    const timeLabel = targetVer.savedAt
      ? new Date(targetVer.savedAt).toLocaleString('id-ID', { day: '2-digit', month: 'short', hour: '2-digit', minute: '2-digit' })
      : '';
    return this.updateLetterVaultEntry(
      vaultId,
      {
        title: targetVer.title || entry.title,
        nomorSurat: targetVer.nomorSurat || entry.nomorSurat,
        perihal: targetVer.perihal || entry.perihal,
        document: restoredDoc,
        smartPagesSnapshot: restoredSmartSnap
      },
      {
        versionNote: `Pulihkan versi (${timeLabel || targetVer.note})`,
        forceVersionSnapshot: true
      }
    );
  }

  setPendingKepsekRevision(revision) {
    this.setState({ pendingKepsekRevision: revision ? { ...revision } : null }, false);
  }

  getPendingKepsekRevision() {
    return this.state.pendingKepsekRevision || null;
  }

  clearPendingKepsekRevision() {
    this.setState({ pendingKepsekRevision: null }, false);
  }

  removeLetterVaultEntry(id, { bypassLock = false } = {}) {
    const current = this.getLetterVault();
    const target = current.find(item => item.id === id);
    if (!target) return false;
    if ((target.isLockedTemplate || target.isMasterTemplate) && !bypassLock) {
      return false;
    }

    const vault = current.filter(item => item.id !== id);
    const patch = { letterVault: vault };
    let refsChanged = false;
    if (this.state.activeVaultId === id) {
      patch.activeVaultId = null;
      refsChanged = true;
    }
    if (this.state.activeSmartVaultId === id) {
      patch.activeSmartVaultId = null;
      refsChanged = true;
    }
    this.setState(patch, false);
    this.saveLetterVault(vault);
    if (refsChanged) {
      this.saveToIndexedDb(STORE_PROJECTS, this._projectKey('active_vault_refs'), {
        activeVaultId: this.state.activeVaultId || null,
        activeSmartVaultId: this.state.activeSmartVaultId || null
      });
    }
    this.pendingVaultDeletedIds = Array.from(new Set([...(this.pendingVaultDeletedIds || []), id]));
    this.queueCloudSyncPatch({ letterVault: vault, replaceLetterVault: true, deletedIds: [id] }, true);
    return true;
  }

  toggleMasterTemplate(id) {
    const vault = this.getLetterVault();
    let newStatus = false;
    let updatedItem = null;
    const updated = vault.map(item => {
      if (item.id === id) {
        newStatus = !Boolean(item.isMasterTemplate || item.isLockedTemplate);
        updatedItem = {
          ...item,
          isMasterTemplate: newStatus,
          isLockedTemplate: newStatus,
          isAiReference: newStatus ? true : item.isAiReference,
          updatedAt: new Date().toISOString()
        };
        return updatedItem;
      }
      return item;
    });
    this.setState({ letterVault: updated }, false);
    this.saveLetterVault(updated);
    this.queueCloudSyncPatch({
      letterVault: updated,
      replaceLetterVault: true,
      ...(updatedItem ? { syncDriveItem: { type: 'vault', item: updatedItem } } : {})
    });
    return updatedItem;
  }

  toggleLetterAiReference(id) {
    const vault = this.getLetterVault();
    let newStatus = false;
    const updated = vault.map(item => {
      if (item.id === id) {
        newStatus = !item.isAiReference;
        return {
          ...item,
          isAiReference: newStatus,
          ...(newStatus ? {} : { isMasterTemplate: false, isLockedTemplate: false }),
          updatedAt: new Date().toISOString()
        };
      }
      return item;
    });
    this.setState({ letterVault: updated }, false);
    this.saveLetterVault(updated);
    this.queueCloudSyncPatch({ letterVault: updated, replaceLetterVault: true });
    return newStatus;
  }

  getAiReferences(limit = 4, queryPrompt = '') {
    return selectRelevantAiReferences(queryPrompt, this.getLetterVault(), { limit }).references;
  }

  getSmartAiReferencesForPrompt(userPrompt = '', limit = 3) {
    return selectRelevantAiReferences(userPrompt, this.getLetterVault(), { limit });
  }

  isSmartTemplateDocument(doc) {
    if (!doc || typeof doc !== 'object') return false;
    const tplId = doc.letterData?.templateId || '';
    if (['surat_tugas_sppd', 'smart_word_pro', 'smart_word_ai', 'sppd_only'].includes(tplId)) {
      return true;
    }
    const blocks = doc.blocks || [];
    return blocks.some(b =>
      b?.type === 'pageBreak' ||
      (b?.type === 'table' && (b.borderStyle === 'sppd' || b.borderStyle === 'none' || (b.rows || []).some(r =>
        (Array.isArray(r) ? r : r?.cells || []).some(c => c && typeof c === 'object' && (c.colspan > 1 || c.rowspan > 1 || Array.isArray(c.paragraphs)))
      )))
    );
  }

  async hydrateVaultItemDetail(id) {
    const vault = this.getLetterVault();
    const target = vault.find(v => v.id === id);
    if (!target) return null;
    const hasDocBody = Boolean(target.document);
    const hasSmartBody = Boolean(Array.isArray(target.smartPagesSnapshot?.pages) && target.smartPagesSnapshot.pages.length > 0);
    const hasUploadBody = Boolean(Array.isArray(target.uploadedDocx?.paragraphs) && target.uploadedDocx.paragraphs.length > 0);
    const needsSmartBody = Boolean(target.preferSmartCanvas) && !hasSmartBody;
    const alreadyHasBody = (hasDocBody || hasSmartBody || hasUploadBody) && !needsSmartBody;
    if (!target.hasExternalDetail && alreadyHasBody) return target;
    if (alreadyHasBody && Array.isArray(target.versionHistory) && target.versionHistory.some(vh => vh?.document)) {
      return target;
    }
    if (!getStoredAuthToken()) return target;
    try {
      const unitHint = target.unitId || this.getActiveUnitId();
      const res = await fetchVaultDetailCloud(target.id, unitHint);
      if (!res?.ok || !res.item) return target;
      const hydrated = {
        ...target,
        ...res.item,
        ...(res.item.document ? {} : (target.document ? { document: target.document } : {})),
        ...(res.item.smartPagesSnapshot?.pages?.length ? {} : (target.smartPagesSnapshot?.pages?.length ? { smartPagesSnapshot: target.smartPagesSnapshot } : {})),
        ...(res.item.uploadedDocx ? {} : (target.uploadedDocx ? { uploadedDocx: target.uploadedDocx } : {})),
        hasExternalDetail: Boolean(target.hasExternalDetail)
      };
      const updated = this.getLetterVault().map(v => (v.id === target.id ? hydrated : v));
      this.suppressCloudSync = true;
      try {
        this.setState({ letterVault: updated }, false);
        this.saveLetterVault(updated);
      } finally {
        this.suppressCloudSync = false;
      }
      return hydrated;
    } catch {
      return target;
    }
  }

  loadLetterToCanvas(id, { targetUnitId = '', targetEditor = 'auto', fallbackDocModel = null, preserveExact = false } = {}) {
    const vault = this.getLetterVault();
    const target = vault.find(v => v.id === id);
    if (!target) return false;

    const effectiveUnit = targetUnitId ? normalizeUnitId(targetUnitId) : this.getActiveUnitId();
    const sourceUnit = normalizeUnitId(
      target.unitId || target.smartPagesSnapshot?.schoolProfile?.unitId || target.document?.targetUnitId || effectiveUnit
    );
    const isBuiltInRef = String(target.id || '').startsWith('vault-ref-');
    const isSameUnit = !targetUnitId || normalizeUnitId(targetUnitId) === sourceUnit;
    const hasSmartSnap = Boolean(Array.isArray(target.smartPagesSnapshot?.pages) && target.smartPagesSnapshot.pages.length > 0);
    const isExact1to1 = hasSmartSnap && (preserveExact || (isSameUnit && !isBuiltInRef));

    let targetSchool = resolveSchoolProfileForUnit(effectiveUnit, this.state.schoolProfile, this.state.kopGallery || []);
    const savedCustomKop = target.smartPagesSnapshot?.kopImage || target.document?.letterData?.kopImage || '';
    if (isExact1to1 && savedCustomKop) {
      targetSchool = { ...targetSchool, kopImage: savedCustomKop };
    }
    const desiredEditor = (targetEditor === 'canvas' || targetEditor === 'smart')
      ? targetEditor
      : 'smart';

    const persistOpts = (syncedOpts) => {
      if (!syncedOpts || typeof localStorage === 'undefined') return;
      try {
        const uid = this.state.authUser?.id || '';
        const optKey = uid ? `letter_options__${this.getPrivateStorageScope()}` : 'letter_options';
        localStorage.setItem(optKey, JSON.stringify(syncedOpts));
      } catch {}
    };

    if (target.uploadedDocx && !isExact1to1) {
      const clonedUpload = normalizeUploadedDocxPayload(target.uploadedDocx);
      if (targetUnitId) {
        if (clonedUpload.parsedMeta) {
          clonedUpload.parsedMeta = {
            ...clonedUpload.parsedMeta,
            title: adaptTextForSchoolUnit(clonedUpload.parsedMeta.title || '', effectiveUnit),
            nomor: adaptTextForSchoolUnit(clonedUpload.parsedMeta.nomor || '', effectiveUnit),
            signer: targetSchool.principalName
          };
        }
        if (Array.isArray(clonedUpload.paragraphs)) {
          clonedUpload.paragraphs = clonedUpload.paragraphs.map(p => ({
            ...p,
            currentText: adaptTextForSchoolUnit(p.currentText ?? p.originalText ?? '', effectiveUnit)
          }));
        }
        if (clonedUpload.structured?.signature) {
          clonedUpload.structured.signature = {
            ...clonedUpload.structured.signature,
            title: targetSchool.principalTitle || 'Kepala Sekolah',
            signer: targetSchool.principalName,
            nip: targetSchool.principalNip || '-'
          };
        }
        clonedUpload.targetUnitId = effectiveUnit;
        clonedUpload.targetSchoolProfile = targetSchool;
      }

      const rawBaseDoc = target.document
        ? adaptDocumentModelForUnit(target.document, effectiveUnit, {
            activeSchoolProfile: this.state.schoolProfile,
            kopGallery: this.state.kopGallery || []
          })
        : (fallbackDocModel
            ? adaptDocumentModelForUnit(fallbackDocModel, effectiveUnit, {
                activeSchoolProfile: this.state.schoolProfile,
                kopGallery: this.state.kopGallery || []
              })
            : buildDocModelFromUploadedDocxMeta(clonedUpload, targetSchool));

      const syncedOpts = extractNormalizedSetupPatchFromDoc(rawBaseDoc, this.getLetterOptions(), target.smartPagesSnapshot?.letterOptions);

      if (desiredEditor === 'smart') {
        const smartNext = hasSmartSnap
          ? {
              pages: cleanSmartPagesForClone(target.smartPagesSnapshot.pages, '', targetUnitId ? effectiveUnit : ''),
              targetUnitId: effectiveUnit,
              schoolProfile: targetSchool,
              meta: { title: rawBaseDoc?.meta?.title || target.title || 'Dokumen Word Pro', nomorSurat: target.nomorSurat || '' }
            }
          : {
              pages: [],
              pendingDocModel: rawBaseDoc,
              targetUnitId: effectiveUnit,
              schoolProfile: targetSchool,
              meta: { title: rawBaseDoc?.meta?.title || target.title || 'Dokumen Word Pro', nomorSurat: target.nomorSurat || '' }
            };
        this.setState({
          activeUploadedDocx: clonedUpload,
          activeVaultId: null,
          activeSmartVaultId: id,
          docxViewMode: 'canvas',
          ...(syncedOpts ? { letterOptions: syncedOpts } : {}),
          document: rawBaseDoc,
          smartDocument: smartNext
        }, true);
        persistOpts(syncedOpts);
        this.saveToIndexedDb(STORE_PROJECTS, this._projectKey('active_vault_refs'), {
          activeVaultId: null,
          activeSmartVaultId: id
        });
        return true;
      }

      this.setState({
        activeUploadedDocx: clonedUpload,
        activeVaultId: id,
        activeSmartVaultId: null,
        smartDocument: null,
        docxViewMode: 'canvas',
        ...(syncedOpts ? { letterOptions: syncedOpts } : {}),
        document: rawBaseDoc
      }, true);
      persistOpts(syncedOpts);
      this.saveToIndexedDb(STORE_PROJECTS, this._projectKey('active_vault_refs'), {
        activeVaultId: id,
        activeSmartVaultId: null
      });
      return true;
    }

    const baseSourceDoc = target.document || fallbackDocModel;
    if (baseSourceDoc || isExact1to1) {
      if (isExact1to1) {
        const clonedExactDoc = baseSourceDoc ? JSON.parse(JSON.stringify(baseSourceDoc)) : buildFallbackDocModelFromVaultEntry(target, targetSchool, {
          nomorSurat: target.nomorSurat || '',
          options: this.getLetterOptions()
        });
        clonedExactDoc.targetUnitId = effectiveUnit;
        const syncedOpts = extractNormalizedSetupPatchFromDoc(clonedExactDoc, this.getLetterOptions(), target.smartPagesSnapshot?.letterOptions);
        const exactNomor = target.nomorSurat && target.nomorSurat !== '-'
          ? target.nomorSurat
          : (clonedExactDoc?.letterData?.formData?.nomorSurat || '');
        const smartDocExact = {
          pages: cleanSmartPagesForClone(target.smartPagesSnapshot.pages, '', ''),
          targetUnitId: effectiveUnit,
          schoolProfile: targetSchool,
          meta: {
            title: clonedExactDoc.meta?.title || target.title || 'Dokumen Word Pro',
            nomorSurat: exactNomor
          }
        };
        if (desiredEditor === 'smart') {
          this.setState({
            activeUploadedDocx: target.uploadedDocx ? normalizeUploadedDocxPayload(target.uploadedDocx) : null,
            activeVaultId: null,
            activeSmartVaultId: id,
            docxViewMode: 'canvas',
            ...(syncedOpts ? { letterOptions: syncedOpts } : {}),
            document: clonedExactDoc,
            smartDocument: smartDocExact
          }, true);
          persistOpts(syncedOpts);
          this.saveToIndexedDb(STORE_PROJECTS, this._projectKey('active_vault_refs'), {
            activeVaultId: null,
            activeSmartVaultId: id
          });
          return true;
        }
      }
      const titleRaw = (baseSourceDoc.blocks || []).find(b => b.type === 'letterTitle');
      const nextInfo = titleRaw
        ? this.getNextFormattedOutgoingNomor({
            title: titleRaw.title || target.title,
            perihal: target.perihal,
            currentNomor: titleRaw.nomor || target.nomorSurat,
            schoolProfile: targetSchool
          })
        : null;
      const cloned = adaptDocumentModelForUnit(baseSourceDoc, effectiveUnit, {
        activeSchoolProfile: this.state.schoolProfile,
        kopGallery: this.state.kopGallery || [],
        nextNomorSurat: nextInfo?.nomorSurat || ''
      });
      const titleBlock = (cloned.blocks || []).find(b => b.type === 'letterTitle');
      const resolvedNomor = titleBlock ? (titleBlock.nomor || '').replace(/^Nomor\s*:\s*/i, '').trim() : (nextInfo?.nomorSurat || target.nomorSurat || '');
      const syncedOpts = extractNormalizedSetupPatchFromDoc(cloned, this.getLetterOptions(), target.smartPagesSnapshot?.letterOptions);

      if (desiredEditor === 'smart') {
        const smartDocNext = hasSmartSnap
          ? {
              pages: cleanSmartPagesForClone(target.smartPagesSnapshot.pages, resolvedNomor, targetUnitId ? effectiveUnit : ''),
              targetUnitId: effectiveUnit,
              schoolProfile: targetSchool,
              meta: {
                title: cloned.meta?.title || target.title || 'Dokumen Word Pro',
                nomorSurat: resolvedNomor
              }
            }
          : {
              pages: [],
              pendingDocModel: cloned,
              targetUnitId: effectiveUnit,
              schoolProfile: targetSchool,
              meta: {
                title: cloned.meta?.title || target.title || 'Dokumen Word Pro',
                nomorSurat: resolvedNomor
              }
            };
        this.setState({
          activeUploadedDocx: null,
          activeVaultId: null,
          activeSmartVaultId: id,
          docxViewMode: 'canvas',
          ...(syncedOpts ? { letterOptions: syncedOpts } : {}),
          document: cloned,
          smartDocument: smartDocNext
        }, true);
        persistOpts(syncedOpts);
        this.saveToIndexedDb(STORE_PROJECTS, this._projectKey('active_vault_refs'), {
          activeVaultId: null,
          activeSmartVaultId: id
        });
        return true;
      }

      this.setState({
        activeUploadedDocx: null,
        activeVaultId: id,
        activeSmartVaultId: null,
        smartDocument: null,
        docxViewMode: 'canvas',
        ...(syncedOpts ? { letterOptions: syncedOpts } : {}),
        document: cloned
      }, true);
      persistOpts(syncedOpts);
      this.saveToIndexedDb(STORE_PROJECTS, this._projectKey('active_vault_refs'), {
        activeVaultId: id,
        activeSmartVaultId: null
      });
      return true;
    }

    // Jika surat tidak memiliki model docx terpisah, bangun DocumentModel bersih dari metadata arsip target (jangan kloning dokumen SPPD/kanvas aktif!)
    const fallbackNomor = this.getNextFormattedOutgoingNomor({
      title: target.title,
      perihal: target.perihal,
      currentNomor: target.nomorSurat,
      schoolProfile: targetSchool
    }).nomorSurat;
    const adaptedDoc = buildFallbackDocModelFromVaultEntry(target, targetSchool, {
      nomorSurat: fallbackNomor,
      options: this.getLetterOptions()
    });
    if (!adaptedDoc.metadata) adaptedDoc.metadata = {};
    adaptedDoc.metadata.title = adaptTextForSchoolUnit(target.title || 'SURAT DINAS', effectiveUnit);
    adaptedDoc.metadata.nomorSurat = adaptTextForSchoolUnit(target.nomorSurat || fallbackNomor || '', effectiveUnit);
    if (desiredEditor === 'smart') {
      this.setState({
        activeUploadedDocx: null,
        activeVaultId: null,
        activeSmartVaultId: id,
        docxViewMode: 'canvas',
        document: adaptedDoc,
        smartDocument: {
          pages: hasSmartSnap ? cleanSmartPagesForClone(target.smartPagesSnapshot.pages, fallbackNomor, effectiveUnit) : [],
          ...(!hasSmartSnap ? { pendingDocModel: adaptedDoc } : {}),
          targetUnitId: effectiveUnit,
          schoolProfile: targetSchool,
          meta: { title: adaptedDoc.metadata.title, nomorSurat: fallbackNomor }
        }
      }, true);
      this.saveToIndexedDb(STORE_PROJECTS, this._projectKey('active_vault_refs'), {
        activeVaultId: null,
        activeSmartVaultId: id
      });
      return true;
    }
    this.setState({
      activeUploadedDocx: null,
      activeVaultId: id,
      activeSmartVaultId: null,
      smartDocument: null,
      docxViewMode: 'canvas',
      document: adaptedDoc
    }, true);
    this.saveToIndexedDb(STORE_PROJECTS, this._projectKey('active_vault_refs'), {
      activeVaultId: id,
      activeSmartVaultId: null
    });
    return true;
  }

  setActiveUploadedDocx(docxData) {
    this.setState({ activeUploadedDocx: docxData }, false);
  }

  clearActiveUploadedDocx() {
    this.setState({ activeUploadedDocx: null }, false);
  }

  saveLetterVault(vaultList) {
    this.saveToIndexedDb(STORE_LETTER_VAULT, this._unitKey('vault_list'), vaultList);
  }

  // --- SURAT KELUAR (ARSIP TETAP / TERKUNCI DENGAN PENOMORAN BERURUTAN) ---
  getOutgoingLetters() {
    return this.state.outgoingLetters || [];
  }

  getNextOutgoingSequence(year = new Date().getFullYear()) {
    const list = this.getOutgoingLetters();
    const targetYear = String(year);
    const sameYear = list.filter(item => String(item.year || '') === targetYear);
    if (sameYear.length === 0) return 1;
    const maxSeq = sameYear.reduce((max, item) => Math.max(max, Number(item.sequenceNumber) || 0), 0);
    return maxSeq + 1;
  }

  getNextFormattedOutgoingNomor({ title = '', perihal = '', currentNomor = '', forcedTypeCode = '', date = new Date(), schoolProfile = null, unitId = '' } = {}) {
    const d = date instanceof Date && !isNaN(date.getTime()) ? date : new Date();
    const year = d.getFullYear().toString();
    const seqNum = this.getNextOutgoingSequence(year);
    const typeCode = (forcedTypeCode || detectLetterTypeCode(`${title} ${perihal} ${currentNomor}`)).toUpperCase();
    const effectiveProfile = schoolProfile || this.state.schoolProfile;
    const schoolCode = getSchoolCodeFromProfile(effectiveProfile, unitId || effectiveProfile?.unitId || this.getActiveUnitId());
    return {
      sequenceNumber: seqNum,
      typeCode,
      year,
      schoolCode,
      nomorSurat: buildOrderedNomorSurat({ typeCode, sequenceNumber: seqNum, schoolCode, date: d })
    };
  }

  /**
   * Menyinkronkan nomor surat pada dokumen kanvas aktif dengan nomor urut Surat Keluar berikutnya
   */
  syncActiveDocumentNumberToNextOutgoing(forceAdvance = false) {
    const doc = this.state.document;
    if (!doc || !Array.isArray(doc.blocks)) return null;
    const titleBlock = doc.blocks.find(b => b.type === 'letterTitle');
    if (!titleBlock) return null;

    const usedNomors = new Set(
      this.getOutgoingLetters().map(item => String(item.nomorSurat || '').replace(/^Nomor:\s*/i, '').trim())
    );
    const curClean = String(titleBlock.nomor || '').replace(/^Nomor:\s*/i, '').trim();
    const isAlreadyUsed = curClean && usedNomors.has(curClean);
    const isLegacyDefault = /\/\s*(085|050)\s*\//i.test(curClean);
    const isSeq001WhenHasOutgoing = this.getOutgoingLetters().length > 0 && /\/\s*001\s*\//i.test(curClean);

    if (forceAdvance || isAlreadyUsed || isLegacyDefault || isSeq001WhenHasOutgoing || !curClean) {
      const nextInfo = this.getNextFormattedOutgoingNomor({
        title: titleBlock.title,
        currentNomor: curClean
      });
      const updatedDoc = JSON.parse(JSON.stringify(doc));
      const tb = updatedDoc.blocks.find(b => b.type === 'letterTitle');
      if (tb) tb.nomor = `Nomor: ${nextInfo.nomorSurat}`;

      this.setState({
        currentLetterForm: { ...this.state.currentLetterForm, nomorSurat: nextInfo.nomorSurat },
        document: updatedDoc
      }, false);
      return nextInfo;
    }
    return null;
  }

  addOutgoingLetter(entry) {
    const list = this.getOutgoingLetters();
    const now = new Date();
    const year = String(entry.year || now.getFullYear());
    const seqNum = Number(entry.sequenceNumber) || this.getNextOutgoingSequence(year);
    const cleanNomor = String(entry.nomorSurat || '').replace(/^Nomor:\s*/i, '').trim()
      || this.getNextFormattedOutgoingNomor({
        title: entry.title,
        perihal: entry.perihal,
        forcedTypeCode: entry.typeCode,
        date: now
      }).nomorSurat;

    const lockedSnapshot = entry.document ? JSON.parse(JSON.stringify(entry.document)) : null;
    const lockedSmartPages = entry.smartPagesSnapshot ? JSON.parse(JSON.stringify(entry.smartPagesSnapshot)) : null;
    const lockedUploadedDocx = entry.uploadedDocx ? { ...entry.uploadedDocx } : null;

    const newEntry = {
      id: entry.id || `out-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      sequenceNumber: seqNum,
      year,
      typeCode: (entry.typeCode || detectLetterTypeCode(`${entry.title || ''} ${entry.perihal || ''} ${cleanNomor}`)).toUpperCase(),
      nomorSurat: cleanNomor,
      title: (entry.title || 'SURAT DINAS').trim(),
      recipientName: (entry.recipientName || '-').trim(),
      perihal: (entry.perihal || entry.title || '-').trim(),
      tanggalSurat: entry.tanggalSurat || now.toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' }),
      summary: entry.summary || '',
      signerName: entry.signerName || this.state.schoolProfile?.principalName || 'Kepala Sekolah',
      signerRole: entry.signerRole || 'kepala_sekolah',
      signerTitle: entry.signerTitle || this.state.schoolProfile?.principalTitle || 'Kepala Sekolah',
      signerNip: entry.signerNip ?? this.state.schoolProfile?.principalNip ?? '-',
      signerRank: entry.signerRank || this.state.schoolProfile?.principalRank || '',
      verificationStatus: entry.verificationStatus || (entry.isVerifiedSah ? 'sah' : 'unverified'),
      isVerifiedSah: Boolean(entry.isVerifiedSah ?? (entry.verificationStatus === 'sah')),
      verificationId: entry.verificationId || '',
      verificationUrl: entry.verificationUrl || '',
      qrDataUrl: entry.qrDataUrl || '',
      manageToken: entry.manageToken || '',
      verificationStatement: entry.verificationStatement || '',
      verificationDetails: Array.isArray(entry.verificationDetails) ? entry.verificationDetails : [],
      cloudSynced: Boolean(entry.cloudSynced),
      pendingCloudSync: Boolean(entry.pendingCloudSync),
      cloudSyncError: entry.cloudSyncError || '',
      hasExternalSnapshot: Boolean(entry.hasExternalSnapshot),
      snapshotPageCount: Number(entry.snapshotPageCount) || 0,
      archiveFormat: entry.archiveFormat === 'pdf' ? 'pdf' : 'docx',
      hasArchivedPdf: Boolean(entry.hasArchivedPdf),
      archivedPdfFileName: entry.archivedPdfFileName || '',
      archivedPdfPageCount: Number(entry.archivedPdfPageCount) || 0,
      archivedPdfSizeBytes: Number(entry.archivedPdfSizeBytes) || 0,
      authorizedAt: entry.authorizedAt || (entry.verificationStatus === 'sah' || entry.isVerifiedSah ? now.toISOString() : null),
      revokedAt: entry.revokedAt || null,
      revokedReason: entry.revokedReason || '',
      sourceMode: entry.sourceMode || 'standard',
      isCombinedMailMerge: Boolean(entry.isCombinedMailMerge),
      mergeCount: Number(entry.mergeCount) || 0,
      showKopEachPage: Boolean(entry.showKopEachPage),
      verificationMode: entry.verificationMode || '',
      mailMergeVerifications: Array.isArray(entry.mailMergeVerifications) ? entry.mailMergeVerifications : [],
      ...(entry.unitId ? { unitId: entry.unitId } : {}),
      isLocked: true, // Surat keluar bersifat tetap & tidak dapat diedit kembali
      documentSnapshot: lockedSnapshot,
      ...(lockedSmartPages ? { smartPagesSnapshot: lockedSmartPages } : {}),
      uploadedDocx: lockedUploadedDocx,
      recordedAt: now.toISOString()
    };

    // Urutkan berdasarkan tahun terbaru lalu nomor urut terbesar di atas
    const updated = [newEntry, ...list].sort((a, b) => {
      const yDiff = Number(b.year || 0) - Number(a.year || 0);
      if (yDiff !== 0) return yDiff;
      return (Number(b.sequenceNumber) || 0) - (Number(a.sequenceNumber) || 0);
    });

    this.setState({ outgoingLetters: updated }, false);
    this.saveOutgoingLetters(updated);
    this._emitOutgoingUpdated('add', newEntry);
    // Otomatis majukan nomor surat di Lembar Kerja ke nomor urut berikutnya (kecuali diminta tahan saat langsung cetak)
    if (!entry.skipAutoAdvanceNumber) {
      this.syncActiveDocumentNumberToNextOutgoing(true);
    }
    return newEntry;
  }

  /**
   * Memperbarui status verifikasi QR / sinkronisasi cloud pada catatan Surat Keluar
   * tanpa pernah membuka kunci isi surat keluar (isLocked tetap true).
   */
  updateOutgoingLetterVerification(id, updates = {}) {
    const list = this.getOutgoingLetters();
    let targetEntry = null;
    const updated = list.map(item => {
      if (item.id !== id) return item;
      const merged = {
        ...item,
        verificationStatus: updates.verificationStatus ?? item.verificationStatus,
        isVerifiedSah: updates.isVerifiedSah ?? ((updates.verificationStatus ?? item.verificationStatus) === 'sah'),
        verificationId: updates.verificationId ?? item.verificationId,
        verificationUrl: updates.verificationUrl ?? item.verificationUrl,
        qrDataUrl: updates.qrDataUrl ?? item.qrDataUrl,
        manageToken: updates.manageToken ?? item.manageToken,
        signerRole: updates.signerRole ?? item.signerRole,
        signerTitle: updates.signerTitle ?? item.signerTitle,
        signerName: updates.signerName ?? item.signerName,
        signerNip: updates.signerNip ?? item.signerNip,
        signerRank: updates.signerRank ?? item.signerRank,
        verificationStatement: updates.verificationStatement ?? item.verificationStatement,
        verificationDetails: updates.verificationDetails ?? item.verificationDetails,
        cloudSynced: updates.cloudSynced ?? item.cloudSynced,
        authorizedAt: updates.authorizedAt ?? item.authorizedAt,
        revokedAt: updates.revokedAt !== undefined ? updates.revokedAt : item.revokedAt,
        revokedReason: updates.revokedReason !== undefined ? updates.revokedReason : item.revokedReason
      };
      targetEntry = merged;
      return merged;
    });
    if (!targetEntry) return null;
    this.setState({ outgoingLetters: updated }, false);
    this.saveOutgoingLetters(updated);
    this._emitOutgoingUpdated('verify_update', targetEntry);

    // Sinkronkan badge pengesahan pada kanvas aktif bila merujuk verificationId / nomor yang sama
    if (this.state.document?.verification?.outgoingId === id) {
      this.setActiveDocumentVerification({
        ...this.state.document.verification,
        ...updates,
        isVerifiedSah: targetEntry.isVerifiedSah,
        verificationStatus: targetEntry.verificationStatus
      }, 'standard');
    }
    if (this.state.smartDocument?.verification?.outgoingId === id) {
      this.setActiveDocumentVerification({
        ...this.state.smartDocument.verification,
        ...updates,
        isVerifiedSah: targetEntry.isVerifiedSah,
        verificationStatus: targetEntry.verificationStatus
      }, 'smart');
    }
    return targetEntry;
  }

  getOutgoingLetterByVerificationId(verificationId) {
    const id = String(verificationId || '').trim();
    if (!id) return null;
    return this.getOutgoingLetters().find(item => item.verificationId === id) || null;
  }

  /**
   * Menyematkan / menghapus metadata status SAH & QR Code pada dokumen kanvas aktif.
   */
  setActiveDocumentVerification(verificationMeta, mode = 'standard') {
    if (mode === 'smart') {
      const smartDoc = this.state.smartDocument;
      if (!smartDoc) return;
      const nextSmart = { ...smartDoc, verification: verificationMeta || null };
      this.setState({ smartDocument: nextSmart }, false);
    } else {
      const doc = this.state.document;
      if (!doc) return;
      const nextDoc = { ...doc, verification: verificationMeta || null };
      this.setState({ document: nextDoc }, false);
    }
    if (typeof window !== 'undefined' && typeof CustomEvent !== 'undefined') {
      window.dispatchEvent(new CustomEvent('docbuilder:verification-updated'));
    }
  }

  /**
   * Menyimpan konfigurasi posisi/lapisan/visibilitas Barcode QR mengambang pada kanvas aktif
   * serta menyinkronkannya ke arsip Surat Keluar lokal & Server Cloud bila sudah tercatat.
   */
  setActiveQrPlacement(qrPlacement, mode = 'standard') {
    const cleanPlacement = qrPlacement ? { ...qrPlacement } : null;
    const isSmart = mode === 'smart';
    const targetDoc = isSmart ? this.state.smartDocument : this.state.document;
    if (!targetDoc) return;

    this.setState(
      isSmart
        ? { smartDocument: { ...targetDoc, qrPlacement: cleanPlacement } }
        : { document: { ...targetDoc, qrPlacement: cleanPlacement } },
      false
    );

    const outId = targetDoc.verification?.outgoingId;
    if (outId && cleanPlacement) {
      const nowIso = new Date().toISOString();
      const list = this.getOutgoingLetters();
      const matched = list.find(item => item.id === outId);
      const targetUnitId = matched?.unitId || targetDoc.targetUnitId || this.getActiveUnitId();
      if (matched) {
        const updated = list.map(item => (item.id === outId ? {
          ...item,
          qrPlacement: cleanPlacement,
          qrPlacementUpdatedAt: nowIso,
          pendingQrPlacementSync: true,
          ...(item.documentSnapshot ? { documentSnapshot: { ...item.documentSnapshot, qrPlacement: cleanPlacement } } : {})
        } : item));
        this.setState({ outgoingLetters: updated }, false);
        this.saveOutgoingLetters(updated);
      }
      if (getStoredAuthToken()) {
        this._pendingQrCloudPayload = { outgoingId: outId, qrPlacement: cleanPlacement, unitId: targetUnitId };
        clearTimeout(this._qrCloudSyncTimer);
        this._qrCloudSyncTimer = setTimeout(() => {
          void this.flushPendingQrPlacementSync();
        }, 320);
      }
    }
  }

  async flushPendingQrPlacementSync() {
    clearTimeout(this._qrCloudSyncTimer);
    this._qrCloudSyncTimer = null;
    const pending = this._pendingQrCloudPayload;
    if (!pending || !pending.outgoingId || !pending.qrPlacement || !getStoredAuthToken()) return false;
    this._pendingQrCloudPayload = null;
    try {
      const res = await updateOutgoingQrPlacementCloud(pending.outgoingId, pending.qrPlacement, pending.unitId || '');
      if (res?.ok && res.item) {
        const list = this.getOutgoingLetters();
        const updated = list.map(it => (it.id === pending.outgoingId ? {
          ...it,
          qrPlacement: res.item.qrPlacement || pending.qrPlacement,
          qrPlacementUpdatedAt: res.item.qrPlacementUpdatedAt || new Date().toISOString(),
          pendingQrPlacementSync: false,
          ...(it.documentSnapshot ? { documentSnapshot: { ...it.documentSnapshot, qrPlacement: res.item.qrPlacement || pending.qrPlacement } } : {})
        } : it));
        this.setState({ outgoingLetters: updated }, false);
        this.saveOutgoingLetters(updated);
        return true;
      }
    } catch {}
    return false;
  }

  removeOutgoingLetter(id) {
    if (this._pendingQrCloudPayload?.outgoingId === id) {
      clearTimeout(this._qrCloudSyncTimer);
      this._qrCloudSyncTimer = null;
      this._pendingQrCloudPayload = null;
    }
    const updated = this.getOutgoingLetters().filter(item => item.id !== id);
    this.setState({ outgoingLetters: updated }, false);
    this.saveOutgoingLetters(updated);
    if (this.db && id) {
      try {
        const tx = this.db.transaction([STORE_INCOMING_FILES], 'readwrite');
        tx.objectStore(STORE_INCOMING_FILES).delete(`out_pdf_${id}`);
      } catch {}
    }
    this._emitOutgoingUpdated('remove', { id });
    return updated;
  }

  saveOutgoingPdfCache(id, pdfPayload = {}) {
    if (!id || !pdfPayload?.pdfBase64) return;
    this.saveToIndexedDb(STORE_INCOMING_FILES, `out_pdf_${id}`, {
      id,
      pdfBase64: pdfPayload.pdfBase64,
      fileName: pdfPayload.fileName || `${id}.pdf`,
      pageCount: Number(pdfPayload.pageCount) || 1,
      sizeBytes: Number(pdfPayload.sizeBytes) || 0,
      cachedAt: new Date().toISOString()
    });
  }

  getOutgoingPdfCache(id) {
    return new Promise((resolve) => {
      if (!this.db || !id) {
        resolve(null);
        return;
      }
      try {
        const tx = this.db.transaction([STORE_INCOMING_FILES], 'readonly');
        const req = tx.objectStore(STORE_INCOMING_FILES).get(`out_pdf_${id}`);
        req.onsuccess = () => resolve(req.result || null);
        req.onerror = () => resolve(null);
      } catch {
        resolve(null);
      }
    });
  }

  saveOutgoingLetters(list) {
    this.saveToIndexedDb(STORE_OUTGOING_LETTERS, this._unitKey('outgoing_list'), list);
  }

  /**
   * Menyalin isi surat keluar menjadi draf baru di kanvas tanpa pernah mengubah catatan arsip surat keluar aslinya
   */
  cloneOutgoingToNewDraft(id, { targetEditor = 'auto', fallbackDocModel = null } = {}) {
    const target = this.getOutgoingLetters().find(item => item.id === id);
    if (!target) return false;
    const hasSnap = Boolean(Array.isArray(target.smartPagesSnapshot?.pages) && target.smartPagesSnapshot.pages.length > 0);
    const srcDocRaw = target.documentSnapshot || fallbackDocModel || (target.uploadedDocx ? buildDocModelFromUploadedDocxMeta(target.uploadedDocx, this.getEffectiveSchoolForDocument(target)) : null);
    if (!srcDocRaw && !hasSnap) return false;

    const docSchool = this.getEffectiveSchoolForDocument(srcDocRaw || target);
    const nextInfo = this.getNextFormattedOutgoingNomor({
      title: target.title,
      perihal: target.perihal,
      forcedTypeCode: target.typeCode,
      schoolProfile: docSchool
    });

    let clonedDoc = srcDocRaw ? JSON.parse(JSON.stringify(srcDocRaw)) : null;
    if (clonedDoc) {
      delete clonedDoc.verification;
      delete clonedDoc.qrPlacement;
      for (const blk of (clonedDoc.blocks || [])) {
        if (blk?.type === 'letterSignature') {
          delete blk.signatureMode;
          delete blk.qrImage;
          delete blk.qrCaption;
          delete blk.verificationUrl;
        }
      }
      const titleBlock = (clonedDoc.blocks || []).find(b => b.type === 'letterTitle');
      if (titleBlock) {
        titleBlock.nomor = `Nomor: ${nextInfo.nomorSurat}`;
      }
    }

    const syncedOpts = extractNormalizedSetupPatchFromDoc(clonedDoc, this.getLetterOptions(), target.smartPagesSnapshot?.letterOptions);
    const resolvedEditor = (targetEditor === 'canvas' || targetEditor === 'smart')
      ? targetEditor
      : 'smart';

    if (syncedOpts && typeof localStorage !== 'undefined') {
      try {
        const uid = this.state.authUser?.id || '';
        const optKey = uid ? `letter_options__${this.getPrivateStorageScope()}` : 'letter_options';
        localStorage.setItem(optKey, JSON.stringify(syncedOpts));
      } catch {}
    }

    if (resolvedEditor === 'smart') {
      const smartDocNext = hasSnap
        ? {
            pages: cleanSmartPagesForClone(target.smartPagesSnapshot.pages, nextInfo.nomorSurat),
            targetUnitId: docSchool.unitId || clonedDoc?.targetUnitId || this.getActiveUnitId(),
            schoolProfile: docSchool,
            meta: {
              title: clonedDoc?.meta?.title || target.title || 'Dokumen Word Pro',
              nomorSurat: nextInfo.nomorSurat
            }
          }
        : {
            pages: [],
            pendingDocModel: clonedDoc,
            targetUnitId: docSchool.unitId || clonedDoc?.targetUnitId || this.getActiveUnitId(),
            schoolProfile: docSchool,
            meta: {
              title: clonedDoc?.meta?.title || target.title || 'Dokumen Word Pro',
              nomorSurat: nextInfo.nomorSurat
            }
          };
      this.setState({
        activeUploadedDocx: null,
        activeSmartVaultId: null,
        ...(syncedOpts ? { letterOptions: syncedOpts } : {}),
        ...(clonedDoc ? { document: clonedDoc } : {}),
        smartDocument: smartDocNext
      }, true);
      return true;
    }

    this.setState({
      activeUploadedDocx: !target.documentSnapshot && target.uploadedDocx ? JSON.parse(JSON.stringify(target.uploadedDocx)) : null,
      activeVaultId: null,
      ...(syncedOpts ? { letterOptions: syncedOpts } : {}),
      document: clonedDoc
    }, true);
    return true;
  }

  // --- SURAT MASUK (UPLOAD GAMBAR / PDF / FOTO KAMERA & SINKRON DRIVE) ---
  getIncomingLetters() {
    return Array.isArray(this.state.incomingLetters) ? this.state.incomingLetters : [];
  }

  getNextIncomingCodeInfo(date = new Date()) {
    const list = this.getIncomingLetters();
    const d = date instanceof Date && !Number.isNaN(date.getTime()) ? date : new Date();
    const year = String(d.getFullYear());
    const sequenceNumber = getNextIncomingSequence(list, year);
    return {
      sequenceNumber,
      year,
      kodeSurat: formatIncomingCode({ sequenceNumber, date: d })
    };
  }

  saveIncomingLetters(list) {
    this.saveToIndexedDb(STORE_INCOMING_LETTERS, this._unitKey('incoming_list'), Array.isArray(list) ? list : []);
  }

  upsertIncomingLetterLocal(entry = {}) {
    if (!entry?.id) return null;
    const list = this.getIncomingLetters();
    const exists = list.some(i => i.id === entry.id);
    const next = sortIncomingLetters(
      exists ? list.map(i => (i.id === entry.id ? { ...i, ...entry } : i)) : [entry, ...list],
      'newest'
    );
    this.setState({ incomingLetters: next }, false);
    this.saveIncomingLetters(next);
    return entry;
  }

  removeIncomingLetterLocal(id) {
    const next = this.getIncomingLetters().filter(i => i.id !== id);
    this.setState({ incomingLetters: next }, false);
    this.saveIncomingLetters(next);
    if (this.db && id) {
      try {
        const tx = this.db.transaction([STORE_INCOMING_FILES], 'readwrite');
        tx.objectStore(STORE_INCOMING_FILES).delete(id);
      } catch {}
    }
    return next;
  }

  saveIncomingFileCache(id, filePayload = {}) {
    if (!id || !filePayload?.fileBase64) return;
    this.saveToIndexedDb(STORE_INCOMING_FILES, id, {
      id,
      fileName: filePayload.fileName || '',
      mimeType: filePayload.mimeType || 'application/octet-stream',
      fileKind: filePayload.fileKind || 'image',
      fileBase64: filePayload.fileBase64,
      cachedAt: new Date().toISOString()
    });
  }

  getIncomingFileCache(id) {
    return new Promise((resolve) => {
      if (!this.db || !id) {
        resolve(null);
        return;
      }
      try {
        const tx = this.db.transaction([STORE_INCOMING_FILES], 'readonly');
        const req = tx.objectStore(STORE_INCOMING_FILES).get(id);
        req.onsuccess = () => resolve(req.result || null);
        req.onerror = () => resolve(null);
      } catch {
        resolve(null);
      }
    });
  }

  // --- GUDANG DOKUMEN MASSAL (PDF, WORD, EXCEL NON-PERSURATAN) ---
  getGeneralDocuments() {
    return Array.isArray(this.state.generalDocuments) ? this.state.generalDocuments : [];
  }

  getNextGeneralDocCodeInfo(date = new Date()) {
    const list = this.getGeneralDocuments();
    const d = date instanceof Date && !Number.isNaN(date.getTime()) ? date : new Date();
    const year = String(d.getFullYear());
    const sequenceNumber = getNextGeneralDocSequence(list, year);
    return {
      sequenceNumber,
      year,
      kodeDokumen: formatGeneralDocCode({ sequenceNumber, date: d })
    };
  }

  saveGeneralDocuments(list) {
    this.saveToIndexedDb(STORE_GENERAL_DOCS, this._unitKey('general_docs_list'), Array.isArray(list) ? list : []);
  }

  getGeneralDocFolders() {
    return Array.isArray(this.state.generalDocFolders) ? this.state.generalDocFolders : [];
  }

  saveGeneralDocFolders(list) {
    this.saveToIndexedDb(STORE_GENERAL_DOCS, this._unitKey('general_doc_folders_list'), Array.isArray(list) ? list : []);
  }

  getDocument() {
    return this.state.document || null;
  }

  setDocument(nextDoc, recordHistory = true) {
    if (!nextDoc || typeof nextDoc !== 'object') return null;
    this.setState({ document: nextDoc }, recordHistory);
    return this.state.document;
  }

  _resolveDocBlockIndex(doc, indexOrId) {
    if (!doc || !Array.isArray(doc.blocks)) return -1;
    if (typeof indexOrId === 'number' && Number.isInteger(indexOrId)) {
      return indexOrId >= 0 && indexOrId < doc.blocks.length ? indexOrId : -1;
    }
    const idStr = String(indexOrId || '').trim();
    if (!idStr) return -1;
    return doc.blocks.findIndex(b => b?.id === idStr);
  }

  addBlock(newBlock) {
    if (!newBlock || typeof newBlock !== 'object') return null;
    const doc = this.state.document || { profile: 'suratdinas', meta: { title: 'Dokumen' }, blocks: [] };
    const blockWithId = newBlock.id
      ? { ...newBlock }
      : { ...newBlock, id: `blk-${Date.now()}-${Math.random().toString(36).slice(2, 6)}` };
    const nextBlocks = [...(Array.isArray(doc.blocks) ? doc.blocks : []), blockWithId];
    this.setDocument({ ...doc, blocks: nextBlocks }, true);
    return blockWithId;
  }

  updateBlock(indexOrId, updatedBlock) {
    const doc = this.state.document;
    const idx = this._resolveDocBlockIndex(doc, indexOrId);
    if (idx < 0 || !updatedBlock || typeof updatedBlock !== 'object') return false;
    const nextBlocks = doc.blocks.map((b, i) => (i === idx ? { ...b, ...updatedBlock } : b));
    this.setDocument({ ...doc, blocks: nextBlocks }, true);
    return true;
  }

  removeBlock(indexOrId) {
    const doc = this.state.document;
    const idx = this._resolveDocBlockIndex(doc, indexOrId);
    if (idx < 0) return false;
    const nextBlocks = doc.blocks.filter((_, i) => i !== idx);
    this.setDocument({ ...doc, blocks: nextBlocks }, true);
    return true;
  }

  moveBlock(fromIndexOrId, toIndex) {
    const doc = this.state.document;
    const fromIdx = this._resolveDocBlockIndex(doc, fromIndexOrId);
    const targetIdx = Number(toIndex);
    if (fromIdx < 0 || !Number.isInteger(targetIdx) || targetIdx < 0 || targetIdx >= doc.blocks.length) {
      return false;
    }
    if (fromIdx === targetIdx) return true;
    const nextBlocks = [...doc.blocks];
    const [moved] = nextBlocks.splice(fromIdx, 1);
    nextBlocks.splice(targetIdx, 0, moved);
    this.setDocument({ ...doc, blocks: nextBlocks }, true);
    return true;
  }

  getStudentCases() {
    return Array.isArray(this.state.studentCases) ? this.state.studentCases : [];
  }

  saveStudentCases(list) {
    this.saveToIndexedDb(STORE_GENERAL_DOCS, this._unitKey('student_cases_list'), Array.isArray(list) ? list : []);
  }

  setStudentCasesList(list) {
    const clean = Array.isArray(list) ? list : [];
    this.setState({ studentCases: clean }, false);
    this.saveStudentCases(clean);
    return clean;
  }

  upsertStudentCaseLocal(caseItem) {
    if (!caseItem || typeof caseItem !== 'object' || !caseItem.id) return this.getStudentCases();
    const list = this.getStudentCases();
    const exists = list.some(c => c?.id === caseItem.id);
    const next = exists
      ? list.map(c => (c?.id === caseItem.id ? { ...c, ...caseItem } : c))
      : [caseItem, ...list];
    return this.setStudentCasesList(next);
  }

  removeStudentCaseLocal(caseId) {
    if (!caseId) return this.getStudentCases();
    const next = this.getStudentCases().filter(c => c?.id !== caseId);
    return this.setStudentCasesList(next);
  }

  setPendingCaseLetterLink(linkInfo = null) {
    this.setState({ pendingCaseLetterLink: linkInfo }, false);
  }

  linkOutgoingToStudentCaseLocal(caseId, outgoingEntry) {
    if (!caseId || !outgoingEntry) return null;
    const list = this.getStudentCases();
    const idx = list.findIndex(c => c?.id === caseId);
    if (idx < 0) return null;
    const target = list[idx];
    const nowIso = new Date().toISOString();
    const linked = Array.isArray(target.linkedLetters) ? [...target.linkedLetters] : [];
    if (!linked.some(l => l.outgoingId && l.outgoingId === outgoingEntry.id)) {
      linked.unshift({
        outgoingId: outgoingEntry.id || '',
        nomorSurat: outgoingEntry.nomorSurat || '-',
        typeCode: outgoingEntry.typeCode || '',
        title: outgoingEntry.title || 'Surat Tindak Lanjut',
        directive: target.leadershipDirective || '',
        createdAt: nowIso,
        createdBy: outgoingEntry.recordedBy || this.state.authUser?.username || 'system'
      });
    }
    const logs = Array.isArray(target.logs) ? [...target.logs] : [];
    logs.unshift({
      id: `log-${Date.now()}`,
      at: nowIso,
      actorName: this.state.authUser?.displayName || this.state.authUser?.username || 'Sistem',
      actorRole: this.state.authUser?.role || 'tu',
      type: 'surat',
      note: `Surat resmi tercatat: ${outgoingEntry.title || 'Surat Kasus'} (${outgoingEntry.nomorSurat || '-'}).`,
      statusAfter: target.status === 'baru' ? 'surat_tindak_lanjut' : target.status,
      linkedNomorSurat: outgoingEntry.nomorSurat || ''
    });
    const updatedCase = {
      ...target,
      status: target.status === 'baru' || target.status === 'pembinaan' ? 'surat_tindak_lanjut' : target.status,
      linkedLetters: linked,
      logs,
      updatedAt: nowIso
    };
    this.upsertStudentCaseLocal(updatedCase);
    this.setState({ pendingCaseLetterLink: null }, false);
    return updatedCase;
  }

  upsertGeneralDocFolderLocal(folderObj = {}) {
    const cleanName = sanitizeDriveCompatibleFolderName(folderObj.name || folderObj.nama || '', '');
    if (!cleanName) return null;
    const key = cleanName.toLowerCase();
    const list = this.getGeneralDocFolders();
    const entry = {
      id: folderObj.id || `fld-${key.replace(/[^a-z0-9]+/g, '-')}`,
      name: cleanName,
      group: ['documents', 'images', 'media', 'archives'].includes(folderObj.group) ? folderObj.group : 'documents',
      kategori: String(folderObj.kategori || 'Umum / Lainnya').trim(),
      description: String(folderObj.description || '').trim(),
      color: String(folderObj.color || '').trim(),
      driveFolderUrl: String(folderObj.driveFolderUrl || '').trim(),
      createdAt: folderObj.createdAt || new Date().toISOString()
    };
    const exists = list.some(f => String(f?.name || '').toLowerCase() === key);
    const next = (exists
      ? list.map(f => (String(f?.name || '').toLowerCase() === key ? { ...f, ...entry } : f))
      : [...list, entry]
    ).sort((a, b) => String(a.name || '').localeCompare(String(b.name || ''), 'id'));
    this.setState({ generalDocFolders: next }, false);
    this.saveGeneralDocFolders(next);
    return next;
  }

  renameGeneralDocFolderLocal(oldName = '', newName = '') {
    const oldKey = String(oldName || '').trim().toLowerCase();
    const cleanNew = sanitizeDriveCompatibleFolderName(newName, '');
    if (!oldKey || !cleanNew) return this.getGeneralDocFolders();
    const list = this.getGeneralDocFolders();
    const updatedFolders = [];
    const seen = new Set();
    let matchedOld = false;
    for (const f of list) {
      if (!f) continue;
      const fKey = String(f.name || '').trim().toLowerCase();
      const targetName = fKey === oldKey ? cleanNew : f.name;
      if (fKey === oldKey) matchedOld = true;
      const tKey = targetName.toLowerCase();
      if (seen.has(tKey)) continue;
      seen.add(tKey);
      updatedFolders.push(fKey === oldKey ? { ...f, name: cleanNew } : f);
    }
    if (!matchedOld) {
      updatedFolders.push({
        id: `fld-${cleanNew.toLowerCase().replace(/[^a-z0-9]+/g, '-')}`,
        name: cleanNew,
        group: 'documents',
        kategori: 'Umum / Lainnya',
        description: '',
        createdAt: new Date().toISOString()
      });
    }
    updatedFolders.sort((a, b) => String(a.name || '').localeCompare(String(b.name || ''), 'id'));
    const nextDocs = filterAndSortGeneralDocs(
      this.getGeneralDocuments().map(d => (String(d?.folder || '').trim().toLowerCase() === oldKey ? { ...d, folder: cleanNew } : d)),
      { sortBy: 'newest' }
    );
    this.setState({ generalDocFolders: updatedFolders, generalDocuments: nextDocs }, false);
    this.saveGeneralDocFolders(updatedFolders);
    this.saveGeneralDocuments(nextDocs);
    return updatedFolders;
  }

  removeGeneralDocFolderLocal(folderName = '') {
    const targetKey = String(folderName || '').trim().toLowerCase();
    if (!targetKey) return this.getGeneralDocFolders();
    const next = this.getGeneralDocFolders().filter(f => String(f?.name || '').trim().toLowerCase() !== targetKey);
    this.setState({ generalDocFolders: next }, false);
    this.saveGeneralDocFolders(next);
    return next;
  }

  upsertGeneralDocLocal(entry = {}) {
    if (!entry?.id) return null;
    const list = this.getGeneralDocuments();
    const exists = list.some(d => d.id === entry.id);
    const next = filterAndSortGeneralDocs(
      exists ? list.map(d => (d.id === entry.id ? { ...d, ...entry } : d)) : [entry, ...list],
      { sortBy: 'newest' }
    );
    this.setState({ generalDocuments: next }, false);
    this.saveGeneralDocuments(next);
    return entry;
  }

  removeGeneralDocsLocal(idOrIds) {
    const ids = Array.isArray(idOrIds) ? idOrIds.filter(Boolean) : [idOrIds].filter(Boolean);
    const idSet = new Set(ids);
    if (idSet.size === 0) return this.getGeneralDocuments();
    const next = this.getGeneralDocuments().filter(d => !idSet.has(d.id));
    this.setState({ generalDocuments: next }, false);
    this.saveGeneralDocuments(next);
    if (this.db) {
      try {
        const tx = this.db.transaction([STORE_GENERAL_DOC_FILES], 'readwrite');
        const storeFiles = tx.objectStore(STORE_GENERAL_DOC_FILES);
        for (const id of idSet) {
          storeFiles.delete(id);
        }
      } catch {}
    }
    return next;
  }

  saveGeneralDocFileLocal(id, filePayload = {}) {
    if (!id || !filePayload?.fileBase64) return;
    this.saveToIndexedDb(STORE_GENERAL_DOC_FILES, id, {
      id,
      fileName: filePayload.fileName || '',
      mimeType: filePayload.mimeType || 'application/octet-stream',
      fileKind: filePayload.fileKind || 'pdf',
      fileBase64: filePayload.fileBase64,
      cachedAt: new Date().toISOString()
    });
  }

  getGeneralDocFileLocal(id) {
    return new Promise((resolve) => {
      if (!this.db || !id) {
        resolve(null);
        return;
      }
      try {
        const tx = this.db.transaction([STORE_GENERAL_DOC_FILES], 'readonly');
        const req = tx.objectStore(STORE_GENERAL_DOC_FILES).get(id);
        req.onsuccess = () => resolve(req.result || null);
        req.onerror = () => resolve(null);
      } catch {
        resolve(null);
      }
    });
  }

  // --- PERCAKAPAN AI COPILOT MULTI-TURN (TERISOLASI PER AKUN + UNIT) ---
  _persistChatSessions(sessions = this.state.chatSessions, activeId = this.state.activeChatId) {
    const cleanList = Array.isArray(sessions) ? sessions.slice(0, 60) : [];
    const keys = this._getChatStorageKeys();
    this.saveToIndexedDb(STORE_CHAT_SESSIONS, this._projectKey('sessions_list'), cleanList);
    this.saveToIndexedDb(STORE_CHAT_SESSIONS, this._projectKey('active_chat_id'), activeId || '');
    if (typeof localStorage !== 'undefined') {
      try {
        // Simpan tanpa data base64 lampiran besar di localStorage agar kuota 5MB aman
        const compactForLs = cleanList.map((s) => ({
          ...s,
          messages: (s.messages || []).map((m) => ({
            ...m,
            attachments: (m.attachments || []).map(({ base64Data, dataUrl, ...meta }) => meta)
          }))
        }));
        localStorage.setItem(keys.sessions, JSON.stringify(compactForLs));
        localStorage.setItem(keys.activeId, activeId || '');
      } catch (e) {}
    }
  }

  getChatSessions() {
    return Array.isArray(this.state.chatSessions) ? this.state.chatSessions : [];
  }

  getActiveChatId() {
    return this.state.activeChatId || '';
  }

  getActiveChatSession() {
    const sessions = this.getChatSessions();
    let active = sessions.find(s => s.id === this.state.activeChatId && !s.trashed);
    if (!active) {
      active = sessions.find(s => !s.trashed && !s.archived);
    }
    if (!active) {
      return this.createChatSession();
    }
    if (active.id !== this.state.activeChatId) {
      this.setState({ activeChatId: active.id }, false);
      this._persistChatSessions(sessions, active.id);
    }
    return active;
  }

  createChatSession({ title = 'Percakapan Baru', targetWorkspace = 'smart-canvas', activeModelId = '' } = {}) {
    const sessions = this.getChatSessions();
    const newSession = createChatSession({
      title,
      targetWorkspace,
      activeModelId: activeModelId || this.state.activeApiId || ''
    });
    const nextList = [newSession, ...sessions].slice(0, 60);
    this.setState({ chatSessions: nextList, activeChatId: newSession.id }, false);
    this._persistChatSessions(nextList, newSession.id);
    return newSession;
  }

  setActiveChatSession(sessionId) {
    const exists = this.getChatSessions().find(s => s.id === sessionId);
    if (!exists) return null;
    this.setState({ activeChatId: sessionId }, false);
    this._persistChatSessions(this.getChatSessions(), sessionId);
    return exists;
  }

  updateChatSession(sessionId, patch = {}) {
    const sessions = this.getChatSessions();
    let updatedSession = null;
    const nextList = sessions.map((s) => {
      if (s.id !== sessionId) return s;
      updatedSession = {
        ...s,
        ...patch,
        updatedAt: new Date().toISOString()
      };
      return updatedSession;
    });
    if (!updatedSession) return null;
    this.setState({ chatSessions: nextList }, false);
    this._persistChatSessions(nextList, this.state.activeChatId);
    return updatedSession;
  }

  appendChatMessage(sessionId, messageInput = {}) {
    let sessions = this.getChatSessions();
    let target = sessions.find(s => s.id === sessionId);
    if (!target) {
      target = this.createChatSession({ targetWorkspace: 'smart-canvas' });
      sessions = this.getChatSessions();
    }
    const msg = createChatMessage(messageInput);
    const shouldRetitle = msg.role === 'user' && (target.isAutoTitle !== false || target.title === 'Percakapan Baru') && (target.messages || []).length === 0;
    const nextTitle = shouldRetitle ? deriveChatTitleFromMessage(msg.text) : target.title;
    const nowIso = new Date().toISOString();
    const nextList = sessions.map((s) => {
      if (s.id !== target.id) return s;
      return {
        ...s,
        title: nextTitle,
        updatedAt: nowIso,
        messages: [...(s.messages || []), msg]
      };
    });
    this.setState({ chatSessions: nextList, activeChatId: target.id }, false);
    this._persistChatSessions(nextList, target.id);
    return msg;
  }

  updateChatMessage(sessionId, messageId, patch = {}) {
    const sessions = this.getChatSessions();
    const nextList = sessions.map((s) => {
      if (s.id !== sessionId) return s;
      return {
        ...s,
        messages: (s.messages || []).map(m => (m.id === messageId ? { ...m, ...patch } : m))
      };
    });
    this.setState({ chatSessions: nextList }, false);
    this._persistChatSessions(nextList, this.state.activeChatId);
  }

  togglePinChatSession(sessionId) {
    const cur = this.getChatSessions().find(s => s.id === sessionId);
    if (!cur) return null;
    return this.updateChatSession(sessionId, { pinned: !cur.pinned, archived: false });
  }

  archiveChatSession(sessionId, archived = true) {
    return this.updateChatSession(sessionId, { archived: Boolean(archived), pinned: false, trashed: false });
  }

  trashChatSession(sessionId, trashed = true) {
    const updated = this.updateChatSession(sessionId, {
      trashed: Boolean(trashed),
      ...(trashed ? { pinned: false } : {})
    });
    if (trashed && this.state.activeChatId === sessionId) {
      const nextActive = this.getChatSessions().find(s => !s.trashed && !s.archived && s.id !== sessionId);
      if (nextActive) {
        this.setActiveChatSession(nextActive.id);
      }
    }
    return updated;
  }

  deleteChatSessionPermanent(sessionId) {
    const nextList = this.getChatSessions().filter(s => s.id !== sessionId);
    let nextActiveId = this.state.activeChatId;
    if (nextActiveId === sessionId) {
      nextActiveId = nextList.find(s => !s.trashed && !s.archived)?.id || '';
    }
    this.setState({ chatSessions: nextList, activeChatId: nextActiveId }, false);
    this._persistChatSessions(nextList, nextActiveId);
    return nextList;
  }

  getChatAutoApply() {
    return Boolean(this.state.chatAutoApply);
  }

  setChatAutoApply(enabled) {
    const val = Boolean(enabled);
    this.setState({ chatAutoApply: val }, false);
    if (typeof localStorage !== 'undefined') {
      try {
        const keys = this._getChatStorageKeys();
        localStorage.setItem(keys.autoApply, String(val));
      } catch (e) {}
    }
  }

  // --- UNDO / REDO ---
  canUndo() { return this.undoStack.length > 0; }
  canRedo() { return this.redoStack.length > 0; }

  undo() {
    if (!this.canUndo()) return;
    const prevDoc = this.undoStack.pop();
    this.redoStack.push(JSON.parse(JSON.stringify(this.state.document)));
    this.state = { ...this.state, document: prevDoc };
    this.notify();
    this.saveToIndexedDb(STORE_PROJECTS, this._projectKey('active_document'), prevDoc);
    this.queuePrivateWorkspaceSync(false);
  }

  redo() {
    if (!this.canRedo()) return;
    const nextDoc = this.redoStack.pop();
    this.undoStack.push(JSON.parse(JSON.stringify(this.state.document)));
    this.state = { ...this.state, document: nextDoc };
    this.notify();
    this.saveToIndexedDb(STORE_PROJECTS, this._projectKey('active_document'), nextDoc);
    this.queuePrivateWorkspaceSync(false);
  }

  // --- INDEXEDDB STORAGE ---
  initIndexedDb() {
    if (typeof indexedDB === 'undefined') return;

    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = (e) => {
      const db = e.target.result;
      if (!db.objectStoreNames.contains(STORE_PROJECTS)) {
        db.createObjectStore(STORE_PROJECTS);
      }
      if (!db.objectStoreNames.contains(STORE_SCHOOL)) {
        db.createObjectStore(STORE_SCHOOL);
      }
      if (!db.objectStoreNames.contains(STORE_AGENDA)) {
        db.createObjectStore(STORE_AGENDA);
      }
      if (!db.objectStoreNames.contains(STORE_API_VAULT)) {
        db.createObjectStore(STORE_API_VAULT);
      }
      if (!db.objectStoreNames.contains(STORE_KOP_GALLERY)) {
        db.createObjectStore(STORE_KOP_GALLERY);
      }
      if (!db.objectStoreNames.contains(STORE_LETTER_VAULT)) {
        db.createObjectStore(STORE_LETTER_VAULT);
      }
      if (!db.objectStoreNames.contains(STORE_OUTGOING_LETTERS)) {
        db.createObjectStore(STORE_OUTGOING_LETTERS);
      }
      if (!db.objectStoreNames.contains(STORE_INCOMING_LETTERS)) {
        db.createObjectStore(STORE_INCOMING_LETTERS);
      }
      if (!db.objectStoreNames.contains(STORE_INCOMING_FILES)) {
        db.createObjectStore(STORE_INCOMING_FILES);
      }
      if (!db.objectStoreNames.contains(STORE_GENERAL_DOCS)) {
        db.createObjectStore(STORE_GENERAL_DOCS);
      }
      if (!db.objectStoreNames.contains(STORE_GENERAL_DOC_FILES)) {
        db.createObjectStore(STORE_GENERAL_DOC_FILES);
      }
      if (!db.objectStoreNames.contains(STORE_CHAT_SESSIONS)) {
        db.createObjectStore(STORE_CHAT_SESSIONS);
      }
    };
    req.onsuccess = (e) => {
      this.db = e.target.result;
      this.restoreFromIndexedDb();
    };
    req.onerror = (e) => {
      console.warn('IndexedDB gagal dibuka:', e);
    };
  }

  saveToIndexedDb(storeName, key, value) {
    if (!this.db) return;
    try {
      const tx = this.db.transaction([storeName], 'readwrite');
      const store = tx.objectStore(storeName);
      store.put(value, key);
    } catch (e) {
      console.warn(`Gagal menyimpan ke IndexedDB (${storeName}):`, e);
    }
  }

  readFromIndexedDb(storeName, key) {
    return new Promise((resolve) => {
      if (!this.db || !key) {
        resolve(null);
        return;
      }
      try {
        const tx = this.db.transaction([storeName], 'readonly');
        const req = tx.objectStore(storeName).get(key);
        req.onsuccess = () => resolve(req.result ?? null);
        req.onerror = () => resolve(null);
      } catch {
        resolve(null);
      }
    });
  }

  _saveSmartDraftLocalSync(smartDoc, activeSmartVaultId = null) {
    if (typeof localStorage === 'undefined') return;
    const scope = this.getPrivateStorageScope();
    const key = `${SMART_DRAFT_LS_PREFIX}${scope}`;
    try {
      if (!smartDoc || typeof smartDoc !== 'object') {
        localStorage.removeItem(key);
        return;
      }
      const cleanSchool = smartDoc.schoolProfile ? stripLargeProfileMedia(smartDoc.schoolProfile) : undefined;
      const compactSmart = {
        ...smartDoc,
        ...(cleanSchool ? { schoolProfile: cleanSchool } : {})
      };
      const serialized = JSON.stringify({
        smartDocument: compactSmart,
        activeSmartVaultId: activeSmartVaultId || null,
        updatedAt: compactSmart.updatedAt || new Date().toISOString()
      });
      if (serialized.length <= 1_800_000) {
        localStorage.setItem(key, serialized);
      }
    } catch {
      // Abaikan jika kuota localStorage penuh; IndexedDB tetap menyimpan salinan lengkap
    }
  }

  _loadSmartDraftLocalSync(scope) {
    if (typeof localStorage === 'undefined' || !scope) return null;
    try {
      const raw = localStorage.getItem(`${SMART_DRAFT_LS_PREFIX}${scope}`);
      if (!raw) return null;
      const parsed = JSON.parse(raw);
      if (!parsed || typeof parsed !== 'object') return null;
      return parsed;
    } catch {
      return null;
    }
  }

  async _restorePrivateWorkspaceFromIdbIfEmpty(unitId, userId, schoolProfile, fallbackOpts, { hasRemotePrivate = false } = {}) {
    if (!this.db || !unitId || !userId) return;
    const scope = `u_${normalizeUnitId(unitId)}__usr_${userId}`;
    if (this.getPrivateStorageScope() !== scope) return;

    const [docRec, smartRec, refsRec, chatsRec, activeChatRec] = await Promise.all([
      this.readFromIndexedDb(STORE_PROJECTS, `active_document__${scope}`),
      this.readFromIndexedDb(STORE_PROJECTS, `active_smart_document__${scope}`),
      this.readFromIndexedDb(STORE_PROJECTS, `active_vault_refs__${scope}`),
      this.readFromIndexedDb(STORE_CHAT_SESSIONS, `sessions_list__${scope}`),
      this.readFromIndexedDb(STORE_CHAT_SESSIONS, `active_chat_id__${scope}`)
    ]);

    if (this.getPrivateStorageScope() !== scope) return;

    const patch = {};
    if (!hasRemotePrivate && docRec && typeof docRec === 'object' && !docRec.isBlankDraft) {
      patch.document = upgradeDraftDocStNomor({
        ...docRec,
        blocks: (docRec.blocks || []).map(b => (
          b?.type === 'letterKop' ? { ...b, school: schoolProfile, image: schoolProfile.kopImage || b.image } : b
        ))
      }, unitId);
    }
    if (smartRec && typeof smartRec === 'object' && (Array.isArray(smartRec.pages) || smartRec.pendingDocModel)) {
      const upgradedIdbSmart = upgradeDraftDocStNomor(smartRec, unitId);
      const preferred = pickPreferredSmartDraft(this.state.smartDocument, upgradedIdbSmart);
      if (preferred === upgradedIdbSmart && upgradedIdbSmart !== this.state.smartDocument) {
        patch.smartDocument = upgradedIdbSmart;
        if (refsRec && typeof refsRec === 'object') {
          patch.activeSmartVaultId = refsRec.activeSmartVaultId || null;
        }
      }
    }
    if (!hasRemotePrivate && refsRec && typeof refsRec === 'object') {
      patch.activeVaultId = refsRec.activeVaultId || null;
      if (patch.activeSmartVaultId === undefined) {
        patch.activeSmartVaultId = refsRec.activeSmartVaultId || null;
      }
    }
    if (!hasRemotePrivate && Array.isArray(chatsRec) && chatsRec.length > 0 && (!this.state.chatSessions || this.state.chatSessions.length === 0)) {
      patch.chatSessions = chatsRec;
      if (typeof activeChatRec === 'string' && activeChatRec) {
        patch.activeChatId = activeChatRec;
      }
    }
    if (Object.keys(patch).length > 0) {
      this.suppressCloudSync = true;
      try {
        this.setState(patch, false);
      } finally {
        this.suppressCloudSync = false;
      }
      if (patch.smartDocument) {
        this.queuePrivateWorkspaceSync(false);
      }
    }
  }

  restoreFromIndexedDb() {
    if (!this.db) return;
    // Jangan menimpa sesi akun cloud yang sudah tersinkron penuh dari server
    const isOfflineOrLocalBoot = () => this.state.cloudSyncState !== 'synced';

    const unitId = this.getActiveUnitId();
    const uKey = (base) => `${base}__u_${unitId}`;
    const pKey = (base) => `${base}__${this.getPrivateStorageScope()}`;

    // 1. Pulihkan Profil Sekolah (offline fallback)
    try {
      const txSchool = this.db.transaction([STORE_SCHOOL], 'readonly');
      const storeSchool = txSchool.objectStore(STORE_SCHOOL);
      const reqSchool = storeSchool.get(uKey('profile'));
      reqSchool.onsuccess = () => {
        if (!isOfflineOrLocalBoot()) return;
        const found = reqSchool.result;
        if (found) {
          const loadedSchool = normalizeSchoolProfileNaming(found);
          const loadedStaff = resolveStaffDirectoryForProfile(found);
          this.setState({
            schoolProfile: loadedSchool,
            staffDirectory: loadedStaff,
            staffDirectoryCustomized: Boolean(found.staffDirectoryCustomized),
            document: this.regenerateActiveDocument(this.state.currentLetterForm, loadedSchool, this.state.letterOptions)
          }, false);
        }
      };
    } catch (e) {}

    // 2. Pulihkan Agenda Book
    try {
      const txAgenda = this.db.transaction([STORE_AGENDA], 'readonly');
      const reqAgenda = txAgenda.objectStore(STORE_AGENDA).get(uKey('agenda_list'));
      reqAgenda.onsuccess = () => {
        if (isOfflineOrLocalBoot() && Array.isArray(reqAgenda.result)) {
          this.setState({ agendaBook: reqAgenda.result }, false);
        }
      };
    } catch (e) {}

    // 3. Pulihkan Gudang API (API Vault)
    try {
      const txVault = this.db.transaction([STORE_API_VAULT], 'readonly');
      const reqVault = txVault.objectStore(STORE_API_VAULT).get('vault_list');
      reqVault.onsuccess = () => {
        if (!isOfflineOrLocalBoot()) return;
        if (Array.isArray(reqVault.result) && reqVault.result.length > 0) {
          const migratedVault = reqVault.result.map(entry => {
            if (entry.provider === 'gemini') {
              const m = (entry.model || '').toLowerCase();
              if (!m || m === 'gemini-2.5-flash' || m.includes('omni') || m.includes('2.0-flash') || m.includes('2-flash') || m.includes('1.5-pro') || m === 'gemini-pro') {
                return {
                  ...entry,
                  model: 'gemini-3.5-flash-lite',
                  label: 'Google Gemini 3.5 Flash-Lite (Instan & 15 RPM)'
                };
              }
            } else if (entry.provider === 'groq') {
              const m = (entry.model || '').toLowerCase();
              if (!m || m.includes('llama-3.3') || m.includes('llama-3.1') || m.includes('mixtral')) {
                return {
                  ...entry,
                  model: 'openai/gpt-oss-120b',
                  label: 'Groq - GPT OSS 120B (Ultra Cepat ~0.2s)'
                };
              }
            }
            return entry;
          });

          const { items: hydratedVault, changed: backfilled } = backfillBuiltinVaultEntries(migratedVault);

          const activeEntry = hydratedVault.find(v => v.isActive) || hydratedVault[0];
          this.setState({
            apiVault: hydratedVault,
            activeApiId: activeEntry?.id || this.state.activeApiId
          }, backfilled);
        }
      };
    } catch (e) {}

    // 4. Pulihkan Gudang Kop Surat (Kop Gallery)
    try {
      const txKop = this.db.transaction([STORE_KOP_GALLERY], 'readonly');
      const reqKop = txKop.objectStore(STORE_KOP_GALLERY).get(uKey('gallery_list'));
      reqKop.onsuccess = () => {
        if (isOfflineOrLocalBoot() && Array.isArray(reqKop.result) && reqKop.result.length > 0) {
          const baseUnified = getUnifiedKopGallery('smk');
          const healedLocal = reqKop.result.map(k => (k && typeof k.dataUrl === 'string' && k.dataUrl.startsWith('data:image/svg+xml')
            ? { ...k, dataUrl: sanitizeSvgKopDataUrl(k.dataUrl) }
            : k));
          const seen = new Set(healedLocal.map(k => k?.id).filter(Boolean));
          this.setState({
            kopGallery: [...healedLocal, ...baseUnified.filter(k => k?.id && !seen.has(k.id))]
          }, false);
        }
      };
    } catch (e) {}

    // 5. Pulihkan Gudang Surat (Letter Vault)
    try {
      const txLetter = this.db.transaction([STORE_LETTER_VAULT], 'readonly');
      const reqLetter = txLetter.objectStore(STORE_LETTER_VAULT).get(uKey('vault_list'));
      reqLetter.onsuccess = () => {
        if (!Array.isArray(reqLetter.result)) return;
        if (isOfflineOrLocalBoot()) {
          this.setState({ letterVault: upgradeVaultStNomor(reqLetter.result, unitId) }, false);
        } else {
          const pendingOnly = reqLetter.result.filter(x => x?.pendingVaultSync);
          if (pendingOnly.length > 0) {
            const merged = this._mergeVaultCloudWithLocalCache(this.state.letterVault, pendingOnly);
            this.setState({ letterVault: merged }, false);
          }
        }
      };
    } catch (e) {}

    // 6. Pulihkan Buku Catatan Surat Keluar
    try {
      const txOutgoing = this.db.transaction([STORE_OUTGOING_LETTERS], 'readonly');
      const reqOutgoing = txOutgoing.objectStore(STORE_OUTGOING_LETTERS).get(uKey('outgoing_list'));
      reqOutgoing.onsuccess = () => {
        if (!Array.isArray(reqOutgoing.result)) return;
        if (isOfflineOrLocalBoot()) {
          this.setState({ outgoingLetters: reqOutgoing.result }, false);
          this.syncActiveDocumentNumberToNextOutgoing(false);
        } else {
          const pendingOnly = reqOutgoing.result.filter(x => x?.pendingCloudSync);
          if (pendingOnly.length > 0) {
            const merged = this._mergeOutgoingCloudWithLocalCache(this.state.outgoingLetters, pendingOnly);
            this.setState({ outgoingLetters: merged }, false);
          }
        }
      };
    } catch (e) {}

    // 6b. Pulihkan Daftar Surat Masuk
    try {
      const txIncoming = this.db.transaction([STORE_INCOMING_LETTERS], 'readonly');
      const reqIncoming = txIncoming.objectStore(STORE_INCOMING_LETTERS).get(uKey('incoming_list'));
      reqIncoming.onsuccess = () => {
        if (isOfflineOrLocalBoot() && Array.isArray(reqIncoming.result)) {
          this.setState({ incomingLetters: sortIncomingLetters(reqIncoming.result, 'newest') }, false);
        }
      };
    } catch (e) {}

    // 6c. Pulihkan Gudang Dokumen Massal & Folder
    try {
      const txGeneral = this.db.transaction([STORE_GENERAL_DOCS], 'readonly');
      const generalStore = txGeneral.objectStore(STORE_GENERAL_DOCS);
      const reqGeneral = generalStore.get(uKey('general_docs_list'));
      reqGeneral.onsuccess = () => {
        if (isOfflineOrLocalBoot() && Array.isArray(reqGeneral.result)) {
          this.setState({ generalDocuments: filterAndSortGeneralDocs(reqGeneral.result, { sortBy: 'newest' }) }, false);
        }
      };
      const reqFolders = generalStore.get(uKey('general_doc_folders_list'));
      reqFolders.onsuccess = () => {
        if (isOfflineOrLocalBoot() && Array.isArray(reqFolders.result)) {
          this.setState({ generalDocFolders: reqFolders.result }, false);
        }
      };
      const reqCases = generalStore.get(uKey('student_cases_list'));
      reqCases.onsuccess = () => {
        if (isOfflineOrLocalBoot() && Array.isArray(reqCases.result)) {
          this.setState({ studentCases: reqCases.result }, false);
        }
      };
    } catch (e) {}

    try {
      const txProjects = this.db.transaction([STORE_PROJECTS], 'readonly');
      const storeProjects = txProjects.objectStore(STORE_PROJECTS);
      const reqSmart = storeProjects.get(pKey('active_smart_document'));
      reqSmart.onsuccess = () => {
        if (isOfflineOrLocalBoot() && reqSmart.result && Array.isArray(reqSmart.result.pages)) {
          this.setState({ smartDocument: upgradeDraftDocStNomor(reqSmart.result, unitId) }, false);
        }
      };
      const reqRefs = storeProjects.get(pKey('active_vault_refs'));
      reqRefs.onsuccess = () => {
        if (isOfflineOrLocalBoot() && reqRefs.result && typeof reqRefs.result === 'object') {
          this.setState({
            activeVaultId: reqRefs.result.activeVaultId || null,
            activeSmartVaultId: reqRefs.result.activeSmartVaultId || null
          }, false);
        }
      };
    } catch (e) {}

    // 7. Pulihkan Riwayat Percakapan AI
    try {
      const txChat = this.db.transaction([STORE_CHAT_SESSIONS], 'readonly');
      const storeChat = txChat.objectStore(STORE_CHAT_SESSIONS);
      const reqList = storeChat.get(pKey('sessions_list'));
      const reqActive = storeChat.get(pKey('active_chat_id'));
      reqList.onsuccess = () => {
        if (isOfflineOrLocalBoot() && Array.isArray(reqList.result) && reqList.result.length > 0) {
          this.setState({ chatSessions: reqList.result }, false);
        }
      };
      reqActive.onsuccess = () => {
        if (isOfflineOrLocalBoot() && typeof reqActive.result === 'string' && reqActive.result) {
          this.setState({ activeChatId: reqActive.result }, false);
        }
      };
    } catch (e) {}
  }
}

export const store = new StateStore();
