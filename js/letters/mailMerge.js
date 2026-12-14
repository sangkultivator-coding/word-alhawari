/**
 * mailMerge.js - Mesin Surat Khusus & Mail Merge Massal Persuratan Sekolah
 * Mendukung:
 * 1. Parser Excel (.xlsx via JSZip tanpa dependensi luar rentan), .csv (koma/titik koma), .tsv, & paste tabel Excel.
 * 2. Skema tabel dinamis TIDAK TERKUNCI (Breakdown Multi-Baris, Kolom Excel Bebas, Identitas Label:Nilai, atau Tanpa Tabel).
 * 3. Pengelompokan otomatis baris berulang per penerima (grouped rows) & konversi format Rupiah/Tanggal/Placeholder {{kolom}}.
 * 4. Adaptasi unit SMP/SMK otomatis per penerima, penomoran berurutan otomatis, dan penyusunan DocumentModel massal (.docx & PDF).
 */

import { readZipPackage, createZipPackage } from '../utils/zip.js';
import { parseHtmlNodes, serializeHtmlNodes, getNodePlainText, cloneAstNode } from '../utils/htmlAst.js';
import {
  normalizeUnitId,
  detectTargetUnitFromText,
  resolveSchoolProfileForUnit,
  getSchoolCodeFromProfile,
  adaptTextForSchoolUnit
} from './schoolProfile.js';
import {
  buildOrderedNomorSurat,
  detectLetterTypeCode
} from './numbering.js';
import {
  buildVerificationPayload,
  buildVerificationId,
  generateQrPngDataUrl,
  buildQrCaptionLines
} from './verification.js';

export const SAMPLE_TAGIHAN_ROWS = [
  {
    NIS: '20260101',
    Nama_Siswa: 'Ahmad Fauzi Ramadhan',
    Kelas: 'XII DKV 1',
    Nama_Wali: 'Bapak H. Hendra Wijaya',
    Bulan_Tagihan: 'Juli - November 2026',
    SPP_Bulanan: '750000',
    Uang_Gedung: '500000',
    Biaya_PKL_Ujian: '350000',
    Total_Tagihan: '1600000',
    Jatuh_Tempo: '10 Desember 2026',
    Keterangan: 'Cicilan tahap 2'
  },
  {
    NIS: '20260102',
    Nama_Siswa: 'Siti Aisyah Putri',
    Kelas: 'XI MM 2',
    Nama_Wali: 'Ibu Hj. Siti Maryam',
    Bulan_Tagihan: 'September - November 2026',
    SPP_Bulanan: '450000',
    Uang_Gedung: '0',
    Biaya_PKL_Ujian: '250000',
    Total_Tagihan: '700000',
    Jatuh_Tempo: '10 Desember 2026',
    Keterangan: 'SPP 3 bulan + Praktik'
  },
  {
    NIS: '20260103',
    Nama_Siswa: 'Muhammad Rizky Pratama',
    Kelas: 'VIII A (SMP)',
    Nama_Wali: 'Bapak Dedi Kurniawan',
    Bulan_Tagihan: 'Oktober - November 2026',
    SPP_Bulanan: '300000',
    Uang_Gedung: '400000',
    Biaya_PKL_Ujian: '0',
    Total_Tagihan: '700000',
    Jatuh_Tempo: '10 Desember 2026',
    Keterangan: 'Unit SMP IT Al-Hawari'
  }
];

export const MAIL_MERGE_PRESETS = {
  tagihan_keuangan: {
    id: 'tagihan_keuangan',
    name: 'Tagihan Keuangan / SPP',
    badge: 'Populer',
    description: 'Surat pemberitahuan rincian tagihan biaya pendidikan wali murid dengan tabel item fleksibel & total otomatis.',
    letterTitle: 'SURAT PEMBERITAHUAN TAGIHAN KEUANGAN',
    kodeJenisSurat: 'PBR',
    useMetaRecipient: true,
    sifat: 'Penting',
    lampiran: '-',
    halTemplate: 'Pemberitahuan Rincian Kewajiban Keuangan Siswa a.n. {{Nama_Siswa}}',
    tujuanTemplate: 'Yth. Orang Tua / Wali Peserta Didik\n{{Nama_Wali}}\nOrang Tua dari {{Nama_Siswa}} ({{Kelas}})\nDi Tempat',
    openingText: 'Assalamu’alaikum Warahmatullahi Wabarakatuh.\nDengan hormat, semoga Bapak/Ibu Orang Tua/Wali peserta didik senantiasa berada dalam lindungan dan rahmat Allah SWT.\nBerdasarkan catatan administrasi bendahara sekolah sampai dengan periode {{Bulan_Tagihan}}, bersama ini kami sampaikan rincian kewajiban administrasi keuangan peserta didik sebagai berikut:',
    closingText: 'Pembayaran dapat dilakukan langsung melalui Bagian Keuangan / Tata Usaha sekolah pada jam kerja, selambat-lambatnya tanggal {{Jatuh_Tempo}}. Apabila Bapak/Ibu telah melakukan pelunasan sebelum surat ini diterima, mohon abaikan pemberitahuan ini dan konfirmasikan bukti pembayaran kepada petugas Tata Usaha.\nDemikian surat pemberitahuan ini kami sampaikan. Atas perhatian dan kerja sama Bapak/Ibu kami ucapkan terima kasih.\nWassalamu’alaikum Warahmatullahi Wabarakatuh.',
    tableConfig: {
      mode: 'breakdown_rows',
      sourceMode: 'columns',
      borderStyle: 'grid',
      headerRow: true,
      colNoHeader: 'No',
      colLabelHeader: 'Jenis Biaya / Uraian Tagihan',
      colValueHeader: 'Nominal Tagihan',
      colNoteHeader: 'Keterangan',
      showNoCol: true,
      showNoteCol: true,
      skipZeroOrEmpty: true,
      showTotalRow: true,
      totalLabel: 'JUMLAH TOTAL TAGIHAN',
      totalField: 'Total_Tagihan',
      breakdownItems: [
        { label: 'SPP / Iuran Bulanan ({{Bulan_Tagihan}})', field: 'SPP_Bulanan', format: 'currency', note: 'Wajib Bulanan' },
        { label: 'Uang Gedung / Sarana Prasarana', field: 'Uang_Gedung', format: 'currency', note: 'Pengembangan' },
        { label: 'Biaya Kegiatan / PKL / Ujian', field: 'Biaya_PKL_Ujian', format: 'currency', note: '{{Keterangan}}' }
      ],
      columns: [],
      identityRows: []
    },
    recipientField: 'Nama_Siswa',
    groupByField: '',
    unitMode: 'auto',
    signerRole: 'kepala_sekolah',
    paperSize: 'a4',
    signatureConfig: {
      showLeftAdminSig: true,
      useAdminSigImage: true,
      leftLead: '',
      leftTitle: '',
      leftName: '',
      showRightKepsekSig: true,
      rightQrMode: 'qr'
    }
  },
  undangan_personal: {
    id: 'undangan_personal',
    name: 'Undangan Wali Murid Personal',
    badge: 'Siap Pakai',
    description: 'Undangan rapat / pengambilan rapor / pertemuan wali siswa dengan jadwal & tempat berbeda tiap penerima.',
    letterTitle: 'SURAT UNDANGAN',
    kodeJenisSurat: 'UND',
    useMetaRecipient: true,
    sifat: 'Penting',
    lampiran: '-',
    halTemplate: 'Undangan Pertemuan Wali Siswa ({{Kelas}})',
    tujuanTemplate: 'Yth. {{Nama_Wali}}\nOrang Tua / Wali dari {{Nama_Siswa}}\nDi Tempat',
    openingText: 'Assalamu’alaikum Warahmatullahi Wabarakatuh.\nDengan hormat, mengharap kehadiran Bapak/Ibu Orang Tua/Wali dari ananda {{Nama_Siswa}} (Kelas {{Kelas}}) pada kegiatan sekolah yang akan dilaksanakan dengan rincian sebagai berikut:',
    closingText: 'Mengingat pentingnya agenda tersebut, kami sangat mengharapkan kehadiran Bapak/Ibu tepat pada waktunya.\nDemikian surat undangan ini kami sampaikan. Atas perhatian dan kehadirannya kami ucapkan terima kasih.',
    tableConfig: {
      mode: 'identity_kv',
      sourceMode: 'columns',
      borderStyle: 'none',
      headerRow: false,
      identityRows: [
        { label: 'Nama Peserta Didik', valueTemplate: '{{Nama_Siswa}}' },
        { label: 'Kelas', valueTemplate: '{{Kelas}}' },
        { label: 'Hari / Tanggal', valueTemplate: '{{Tanggal}}' },
        { label: 'Waktu', valueTemplate: '{{Waktu}}' },
        { label: 'Tempat / Ruang', valueTemplate: '{{Tempat}}' },
        { label: 'Agenda / Keperluan', valueTemplate: '{{Agenda}}' }
      ],
      breakdownItems: [],
      columns: []
    },
    recipientField: 'Nama_Siswa',
    groupByField: '',
    unitMode: 'auto',
    signerRole: 'kepala_sekolah',
    paperSize: 'a4',
    signatureConfig: {
      showLeftAdminSig: false,
      useAdminSigImage: true,
      leftLead: '',
      leftTitle: '',
      leftName: '',
      showRightKepsekSig: true,
      rightQrMode: 'qr'
    }
  },
  rincian_kolom_bebas: {
    id: 'rincian_kolom_bebas',
    name: 'Surat Rincian Tabel Bebas',
    badge: 'Fleksibel',
    description: 'Tabel kolom dinamis otomatis mengikuti kolom Excel atau pengelompokan beberapa baris data milik satu penerima.',
    letterTitle: 'SURAT PEMBERITAHUAN RESMI',
    kodeJenisSurat: 'PBR',
    useMetaRecipient: true,
    sifat: 'Penting',
    lampiran: '-',
    halTemplate: 'Pemberitahuan Data Administrasi ({{Nama_Siswa}})',
    tujuanTemplate: 'Yth. Orang Tua / Wali {{Nama_Siswa}}\nKelas {{Kelas}}\nDi Tempat',
    openingText: 'Dengan hormat, bersama surat ini kami sampaikan rincian data administrasi resmi sekolah atas nama {{Nama_Siswa}} sebagai berikut:',
    closingText: 'Demikian pemberitahuan ini kami sampaikan agar dapat diketahui dan ditindaklanjuti sebagaimana mestinya. Terima kasih.',
    tableConfig: {
      mode: 'columns_grid',
      sourceMode: 'columns',
      borderStyle: 'grid',
      headerRow: true,
      showTotalRow: false,
      totalLabel: 'TOTAL',
      columns: [
        { header: 'Nama Siswa', valueTemplate: '{{Nama_Siswa}}', format: 'text', align: 'left' },
        { header: 'Kelas', valueTemplate: '{{Kelas}}', format: 'text', align: 'center' },
        { header: 'Total Tagihan', valueTemplate: '{{Total_Tagihan}}', format: 'currency', align: 'right' },
        { header: 'Keterangan', valueTemplate: '{{Keterangan}}', format: 'text', align: 'left' }
      ],
      breakdownItems: [],
      identityRows: []
    },
    recipientField: 'Nama_Siswa',
    groupByField: '',
    unitMode: 'auto',
    signerRole: 'kepala_sekolah',
    paperSize: 'a4',
    signatureConfig: {
      showLeftAdminSig: true,
      useAdminSigImage: true,
      leftLead: '',
      leftTitle: '',
      leftName: '',
      showRightKepsekSig: true,
      rightQrMode: 'qr'
    }
  }
};

export function cloneMailMergeTemplate(presetOrTemplate) {
  return JSON.parse(JSON.stringify(presetOrTemplate || MAIL_MERGE_PRESETS.tagihan_keuangan));
}

export function decodeXmlEntities(str = '') {
  return String(str ?? '')
    .replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, '$1')
    .replace(/_x([0-9a-fA-F]{4})_/g, (_, hex) => {
      try { return String.fromCodePoint(parseInt(hex, 16)); } catch { return ''; }
    })
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => {
      try { return String.fromCodePoint(parseInt(hex, 16)); } catch { return ''; }
    })
    .replace(/&#(\d+);/g, (_, dec) => {
      try { return String.fromCodePoint(parseInt(dec, 10)); } catch { return ''; }
    })
    .replace(/&apos;/g, '\'')
    .replace(/&quot;/g, '"')
    .replace(/&gt;/g, '>')
    .replace(/&lt;/g, '<')
    .replace(/&amp;/g, '&');
}

function parseXmlAttr(attrStr = '', attrName = '') {
  const escName = String(attrName || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const namePattern = attrName.includes(':') ? escName : `(?:[a-z0-9_.-]+:)?${escName}`;
  const re = new RegExp(`(?:^|\\s)${namePattern}\\s*=\\s*"([^"]*)"`, 'i');
  const m = String(attrStr || '').match(re);
  if (m) return decodeXmlEntities(m[1]);
  const reSingle = new RegExp(`(?:^|\\s)${namePattern}\\s*=\\s*'([^']*)'`, 'i');
  const m2 = String(attrStr || '').match(reSingle);
  return m2 ? decodeXmlEntities(m2[1]) : '';
}

export function colLettersToIndex(letters = 'A') {
  const s = String(letters || '').toUpperCase().replace(/[^A-Z]/g, '');
  if (!s) return 0;
  let col = 0;
  for (let i = 0; i < s.length; i++) {
    col = col * 26 + (s.charCodeAt(i) - 64);
  }
  return col - 1;
}

export function indexToColLetters(index = 0) {
  let n = Math.max(0, Math.floor(Number(index) || 0));
  let res = '';
  do {
    res = String.fromCharCode(65 + (n % 26)) + res;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return res;
}

export function splitCellRef(ref = 'A1') {
  const m = String(ref || '').trim().toUpperCase().match(/^([A-Z]+)(\d+)$/);
  if (!m) return { col: 0, row: 0 };
  return {
    col: colLettersToIndex(m[1]),
    row: Math.max(0, parseInt(m[2], 10) - 1)
  };
}

const XML_NS = '(?:[a-z0-9_.-]+:)?';

function parseSharedStringsXml(xmlText = '') {
  if (!xmlText) return [];
  const list = [];
  const siRe = new RegExp(`<${XML_NS}si\\b[^>]*>([\\s\\S]*?)<\\/${XML_NS}si>`, 'gi');
  const rPhRe = new RegExp(`<${XML_NS}rPh\\b[^>]*>[\\s\\S]*?<\\/${XML_NS}rPh>`, 'gi');
  const tRe = new RegExp(`<${XML_NS}t\\b[^>]*>([\\s\\S]*?)<\\/${XML_NS}t>`, 'gi');
  let m;
  while ((m = siRe.exec(xmlText)) !== null) {
    const body = m[1].replace(rPhRe, '');
    const tParts = [];
    tRe.lastIndex = 0;
    let tm;
    while ((tm = tRe.exec(body)) !== null) {
      tParts.push(decodeXmlEntities(tm[1]));
    }
    list.push(tParts.join(''));
  }
  return list;
}

function isDateNumFmtCode(fmtCode = '') {
  const clean = String(fmtCode || '')
    .replace(/"[^"]*"/g, '')
    .replace(/\[[^\]]*\]/g, '');
  if (!clean || /#|0\.0/.test(clean)) return false;
  return /[dy]/i.test(clean) && !/\[h\]/i.test(fmtCode);
}

function parseStylesDateFlags(stylesXml = '') {
  const xfIsDate = [];
  if (!stylesXml) return xfIsDate;

  const customFmts = new Map();
  const fmtRe = new RegExp(`<${XML_NS}numFmt\\b([^>]*?)\\/?>`, 'gi');
  let fm;
  while ((fm = fmtRe.exec(stylesXml)) !== null) {
    const id = Number(parseXmlAttr(fm[1], 'numFmtId'));
    const code = parseXmlAttr(fm[1], 'formatCode');
    if (!Number.isNaN(id)) {
      customFmts.set(id, isDateNumFmtCode(code));
    }
  }

  const cellXfsMatch = stylesXml.match(new RegExp(`<${XML_NS}cellXfs\\b[^>]*>([\\s\\S]*?)<\\/${XML_NS}cellXfs>`, 'i'));
  if (!cellXfsMatch) return xfIsDate;

  const xfRe = new RegExp(`<${XML_NS}xf\\b([^>]*?)(?:\\/>|>[\\s\\S]*?<\\/${XML_NS}xf>)`, 'gi');
  let xm;
  while ((xm = xfRe.exec(cellXfsMatch[1])) !== null) {
    const numFmtId = Number(parseXmlAttr(xm[1], 'numFmtId'));
    const builtinDate = (numFmtId >= 14 && numFmtId <= 22) || (numFmtId >= 27 && numFmtId <= 36) || (numFmtId >= 45 && numFmtId <= 47);
    xfIsDate.push(builtinDate || Boolean(customFmts.get(numFmtId)));
  }
  return xfIsDate;
}

export function excelSerialToIndonesianDate(serial) {
  const n = Number(serial);
  if (!Number.isFinite(n) || n < 1 || n > 150000) return String(serial ?? '');
  const wholeDays = Math.floor(n);
  const adjustedDays = wholeDays > 60 ? wholeDays - 1 : wholeDays;
  const epochMs = Date.UTC(1899, 11, 31);
  const d = new Date(epochMs + adjustedDays * 86400000);
  if (Number.isNaN(d.getTime())) return String(serial ?? '');
  const monthsId = [
    'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
    'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'
  ];
  return `${d.getUTCDate()} ${monthsId[d.getUTCMonth()]} ${d.getUTCFullYear()}`;
}

function cleanExcelNumericString(raw = '') {
  const s = String(raw ?? '').trim();
  if (!s) return '';
  if (!/^[-+]?\d+(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(s)) return s;
  const num = Number(s);
  if (!Number.isFinite(num)) return s;
  if (Math.abs(num - Math.round(num)) < 1e-7 && s.length > 10) {
    return String(Math.round(num));
  }
  if (Math.floor(num) === num) return String(num);
  return String(Math.round(num * 10000) / 10000);
}

function parseWorksheetXml(sheetXml = '', sharedStrings = [], xfIsDate = []) {
  const rowMap = new Map();
  let maxCol = 0;

  const rowRe = new RegExp(`<${XML_NS}row\\b([^>]*)>([\\s\\S]*?)<\\/${XML_NS}row>`, 'gi');
  const cellRe = new RegExp(`<${XML_NS}c\\b([^>]*?)(?:\\/>|>([\\s\\S]*?)<\\/${XML_NS}c>)`, 'gi');
  const tRe = new RegExp(`<${XML_NS}t\\b[^>]*>([\\s\\S]*?)<\\/${XML_NS}t>`, 'gi');
  const vRe = new RegExp(`<${XML_NS}v\\b[^>]*>([\\s\\S]*?)<\\/${XML_NS}v>`, 'i');
  const isRe = new RegExp(`<${XML_NS}is\\b`, 'i');
  let rm;
  let seqRow = 0;

  while ((rm = rowRe.exec(sheetXml)) !== null) {
    const rAttr = parseXmlAttr(rm[1], 'r');
    const rowIdx = rAttr ? Math.max(0, parseInt(rAttr, 10) - 1) : seqRow;
    seqRow = rowIdx + 1;

    const rowBody = rm[2];
    const rowCells = rowMap.get(rowIdx) || [];
    let seqCol = 0;

    cellRe.lastIndex = 0;
    let cm;
    while ((cm = cellRe.exec(rowBody)) !== null) {
      const attrs = cm[1] || '';
      const inner = cm[2] || '';
      const refAttr = parseXmlAttr(attrs, 'r');
      const colIdx = refAttr ? splitCellRef(refAttr).col : seqCol;
      seqCol = colIdx + 1;
      maxCol = Math.max(maxCol, colIdx + 1);

      const cellType = parseXmlAttr(attrs, 't');
      const styleIdx = parseInt(parseXmlAttr(attrs, 's'), 10);

      let val = '';
      if (cellType === 'inlineStr' || isRe.test(inner)) {
        const tParts = [];
        tRe.lastIndex = 0;
        let tm;
        while ((tm = tRe.exec(inner)) !== null) {
          tParts.push(decodeXmlEntities(tm[1]));
        }
        val = tParts.join('');
      } else {
        const vMatch = inner.match(vRe);
        const rawV = vMatch ? decodeXmlEntities(vMatch[1]) : '';
        if (cellType === 's') {
          const idx = parseInt(rawV, 10);
          val = Number.isFinite(idx) && idx >= 0 && idx < sharedStrings.length
            ? sharedStrings[idx]
            : rawV;
        } else if (cellType === 'b') {
          val = rawV === '1' || /^true$/i.test(rawV) ? 'YA' : 'TIDAK';
        } else if (cellType === 'str' || cellType === 'e') {
          val = rawV;
        } else {
          if (rawV !== '' && !Number.isNaN(styleIdx) && xfIsDate[styleIdx]) {
            val = excelSerialToIndonesianDate(Number(rawV));
          } else {
            val = cleanExcelNumericString(rawV);
          }
        }
      }

      rowCells[colIdx] = String(val ?? '').trim();
    }

    rowMap.set(rowIdx, rowCells);
  }

  const maxRowIdx = rowMap.size > 0 ? Math.max(...rowMap.keys()) : -1;
  const grid = [];
  for (let r = 0; r <= maxRowIdx; r++) {
    const rawRow = rowMap.get(r) || [];
    const padded = Array.from({ length: maxCol }, (_, c) => String(rawRow[c] ?? '').trim());
    grid.push(padded);
  }
  return grid;
}

function normalizeZipRelPath(raw = '') {
  const parts = String(raw || '').replace(/\\/g, '/').replace(/^\/+/, '').split('/');
  const stack = [];
  for (const seg of parts) {
    if (!seg || seg === '.') continue;
    if (seg === '..') stack.pop();
    else stack.push(seg);
  }
  return stack.join('/');
}

function resolveWorkbookTargetPath(target = '') {
  const t = String(target || '').trim().replace(/\\/g, '/').replace(/^\/+/, '');
  if (!t) return '';
  if (t.startsWith('../') || t.startsWith('xl/')) {
    return normalizeZipRelPath(t.startsWith('xl/') ? t : `xl/${t}`);
  }
  return normalizeZipRelPath(`xl/${t}`);
}

function findZipEntryInsensitive(zip, targetPath = '') {
  if (!zip || !targetPath) return null;
  const norm = normalizeZipRelPath(targetPath);
  const direct = zip.file(norm) || zip.file(norm.replace(/^xl\//i, ''));
  if (direct) return direct;
  const targetLower = norm.toLowerCase();
  const altLower = targetLower.replace(/^xl\//, '');
  const keys = Object.keys(zip.files || {});
  const matchedKey = keys.find(k => {
    const kl = normalizeZipRelPath(k).toLowerCase();
    return kl === targetLower || kl === altLower;
  });
  return matchedKey ? zip.file(matchedKey) : null;
}

export async function parseXlsxArchive(data) {
  const zip = await readZipPackage(data);
  const readText = async (path) => {
    const file = findZipEntryInsensitive(zip, path);
    return file ? file.async('string') : '';
  };

  const [workbookXml, relsXml, sharedXml, stylesXml] = await Promise.all([
    readText('xl/workbook.xml'),
    readText('xl/_rels/workbook.xml.rels'),
    readText('xl/sharedStrings.xml'),
    readText('xl/styles.xml')
  ]);

  const sharedStrings = parseSharedStringsXml(sharedXml);
  const xfIsDate = parseStylesDateFlags(stylesXml);

  const relMap = new Map();
  const relRe = new RegExp(`<${XML_NS}Relationship\\b([^>]*?)\\/?>`, 'gi');
  let rm;
  while ((rm = relRe.exec(relsXml || '')) !== null) {
    const id = parseXmlAttr(rm[1], 'Id');
    const target = parseXmlAttr(rm[1], 'Target');
    if (id && target) relMap.set(id, resolveWorkbookTargetPath(target));
  }

  const sheetSpecs = [];
  const sheetRe = new RegExp(`<${XML_NS}sheet\\b([^>]*?)\\/?>`, 'gi');
  let sm;
  while ((sm = sheetRe.exec(workbookXml || '')) !== null) {
    const name = parseXmlAttr(sm[1], 'name') || `Sheet ${sheetSpecs.length + 1}`;
    const rid = parseXmlAttr(sm[1], 'r:id') || parseXmlAttr(sm[1], 'id');
    const resolvedPath = (rid && relMap.get(rid)) || `xl/worksheets/sheet${sheetSpecs.length + 1}.xml`;
    sheetSpecs.push({ name, path: resolvedPath });
  }

  const allWorksheetPaths = Object.keys(zip.files || {})
    .filter(k => /^(?:xl\/)?worksheets\/[^/]+\.xml$/i.test(normalizeZipRelPath(k)) && !zip.files[k]?.dir)
    .sort();

  if (sheetSpecs.length === 0) {
    allWorksheetPaths.forEach((p, idx) => sheetSpecs.push({ name: `Sheet ${idx + 1}`, path: p }));
  }

  const sheets = [];
  const usedPaths = new Set();
  for (let i = 0; i < sheetSpecs.length; i++) {
    const spec = sheetSpecs[i];
    let sheetXml = await readText(spec.path);
    let actualPath = spec.path;
    if (!sheetXml && allWorksheetPaths[i]) {
      actualPath = allWorksheetPaths[i];
      sheetXml = await readText(actualPath);
    }
    if (!sheetXml) continue;
    usedPaths.add(normalizeZipRelPath(actualPath).toLowerCase());
    const grid = parseWorksheetXml(sheetXml, sharedStrings, xfIsDate);
    const extracted = extractTableFromGrid(grid);
    sheets.push({
      name: spec.name,
      grid,
      ...extracted
    });
  }

  // Fallback jika ada file worksheet tambahan yang belum terdaftar oleh r:id
  for (const p of allWorksheetPaths) {
    const normP = normalizeZipRelPath(p).toLowerCase();
    if (usedPaths.has(normP)) continue;
    const sheetXml = await readText(p);
    if (!sheetXml) continue;
    const grid = parseWorksheetXml(sheetXml, sharedStrings, xfIsDate);
    const extracted = extractTableFromGrid(grid);
    if (extracted.records.length > 0) {
      sheets.push({
        name: `Sheet ${sheets.length + 1}`,
        grid,
        ...extracted
      });
    }
  }

  if (sheets.length === 0) {
    throw new Error('Tidak ditemukan worksheet yang dapat dibaca dari file Excel (.xlsx).');
  }

  return sheets;
}

export function detectDelimiter(text = '') {
  const firstLines = String(text || '')
    .replace(/^\uFEFF/, '')
    .split(/\r?\n/)
    .map(l => l.trim())
    .filter(Boolean)
    .slice(0, 6);
  if (firstLines.length === 0) return ',';

  const candidates = ['\t', ';', ','];
  let bestDelim = ',';
  let bestScore = -1;
  for (const d of candidates) {
    const counts = firstLines.map(line => line.split(d).length - 1);
    const total = counts.reduce((a, b) => a + b, 0);
    const nonZero = counts.filter(c => c > 0).length;
    const score = total * (nonZero === firstLines.length ? 2 : 1);
    if (score > bestScore && total > 0) {
      bestScore = score;
      bestDelim = d;
    }
  }
  return bestDelim;
}

export function parseDelimitedText(text = '', forcedDelimiter = null) {
  const clean = String(text || '').replace(/^\uFEFF/, '');
  const delim = forcedDelimiter || detectDelimiter(clean);
  const grid = [];
  let row = [];
  let cell = '';
  let inQuotes = false;

  for (let i = 0; i < clean.length; i++) {
    const ch = clean[i];
    const next = clean[i + 1];

    if (ch === '"') {
      if (inQuotes && next === '"') {
        cell += '"';
        i++;
      } else {
        inQuotes = !inQuotes;
      }
    } else if (ch === delim && !inQuotes) {
      row.push(cell.trim());
      cell = '';
    } else if ((ch === '\n' || (ch === '\r' && next === '\n')) && !inQuotes) {
      if (ch === '\r') i++;
      row.push(cell.trim());
      grid.push(row);
      row = [];
      cell = '';
    } else if (ch === '\r' && !inQuotes) {
      row.push(cell.trim());
      grid.push(row);
      row = [];
      cell = '';
    } else {
      cell += ch;
    }
  }
  if (cell.length > 0 || row.length > 0) {
    row.push(cell.trim());
    grid.push(row);
  }

  return grid.filter(r => r.some(c => c !== ''));
}

export function extractTableFromGrid(grid = [], forcedHeaderRowIndex = null) {
  const nonEmptyGrid = (grid || []).filter(r => Array.isArray(r) && r.some(c => String(c ?? '').trim() !== ''));
  if (nonEmptyGrid.length === 0) {
    return { headers: [], headerRowIndex: 0, records: [], rawRows: [] };
  }

  let headerIdx = 0;
  if (typeof forcedHeaderRowIndex === 'number' && forcedHeaderRowIndex >= 0 && forcedHeaderRowIndex < nonEmptyGrid.length) {
    headerIdx = forcedHeaderRowIndex;
  } else {
    let bestScore = -1;
    const scanLimit = Math.min(25, nonEmptyGrid.length);
    for (let r = 0; r < scanLimit; r++) {
      const cells = nonEmptyGrid[r].map(c => String(c ?? '').trim());
      const filled = cells.filter(Boolean);
      if (filled.length < 2) continue;
      const nonNumericCount = filled.filter(v => !/^[-+]?[\d.,Rp\s]+$/i.test(v)).length;
      const avgLen = filled.reduce((s, v) => s + v.length, 0) / filled.length;
      const lenPenalty = avgLen > 40 ? -2 : 0;
      const score = filled.length * 3 + nonNumericCount * 2 + lenPenalty - r * 0.2;
      if (score > bestScore) {
        bestScore = score;
        headerIdx = r;
      }
    }
  }

  const maxGridCols = nonEmptyGrid.reduce((mx, r) => Math.max(mx, r.length), 0);
  const headerCells = nonEmptyGrid[headerIdx] || [];
  let activeCols = [];
  const usedNames = new Map();
  for (let colIdx = 0; colIdx < Math.max(headerCells.length, maxGridCols); colIdx++) {
    const rawH = headerCells[colIdx];
    const clean = String(rawH ?? '').trim();
    const hasDataInCol = nonEmptyGrid.slice(headerIdx + 1).some(r => String(r[colIdx] ?? '').trim() !== '');
    if (!clean && !hasDataInCol) continue;
    let base = clean || `Kolom_${indexToColLetters(colIdx)}`;
    const count = usedNames.get(base) || 0;
    usedNames.set(base, count + 1);
    const uniqueName = count > 0 ? `${base}_${count + 1}` : base;
    activeCols.push({ colIdx, name: uniqueName });
  }

  if (activeCols.length === 0 && nonEmptyGrid[0]) {
    activeCols = nonEmptyGrid[0].map((val, colIdx) => ({
      colIdx,
      name: String(val || `Kolom_${colIdx + 1}`)
    }));
  }

  const headers = activeCols.map(c => c.name);
  const rawRows = nonEmptyGrid.slice(headerIdx + 1);

  const records = rawRows
    .map((cells, idx) => {
      const obj = {
        _rowId: `row_${idx + 1}`,
        _rowNum: idx + 1,
        _included: true
      };
      let nonEmptyCount = 0;
      for (const col of activeCols) {
        const val = String(cells[col.colIdx] ?? '').trim();
        if (val) nonEmptyCount++;
        obj[col.name] = val;
      }
      if (nonEmptyCount === 0) return null;
      return obj;
    })
    .filter(Boolean);

  return {
    headers,
    headerRowIndex: headerIdx,
    records,
    rawRows
  };
}

function parseSpreadsheetMlRows(xmlFragment = '') {
  const grid = [];
  const rowRe = /<(?:[a-z0-9_]+:)?Row\b[^>]*>([\s\S]*?)<\/(?:[a-z0-9_]+:)?Row>/gi;
  const cellRe = /<(?:[a-z0-9_]+:)?Cell\b([^>]*)>([\s\S]*?)<\/(?:[a-z0-9_]+:)?Cell>/gi;
  let rm;
  while ((rm = rowRe.exec(xmlFragment)) !== null) {
    const cells = [];
    let col = 0;
    cellRe.lastIndex = 0;
    let cm;
    while ((cm = cellRe.exec(rm[1])) !== null) {
      const idxAttr = parseXmlAttr(cm[1], 'Index');
      if (idxAttr) col = Math.max(0, parseInt(idxAttr, 10) - 1);
      const dataMatch = cm[2].match(/<(?:[a-z0-9_]+:)?Data\b[^>]*>([\s\S]*?)<\/(?:[a-z0-9_]+:)?Data>/i);
      const rawVal = dataMatch ? decodeXmlEntities(dataMatch[1]).replace(/<[^>]+>/g, '').trim() : '';
      cells[col] = rawVal;
      col++;
    }
    if (cells.some(c => String(c || '').trim() !== '')) {
      grid.push(cells.map(c => String(c || '').trim()));
    }
  }
  return grid;
}

function parseHtmlOrSpreadsheetMlSheets(rawText = '') {
  const text = String(rawText || '');
  // 1. Excel SpreadsheetML 2003 multi-worksheet (<Worksheet ss:Name="...">)
  if (/<(?:[a-z0-9_]+:)?Worksheet\b/i.test(text) && /<(?:[a-z0-9_]+:)?Row\b/i.test(text)) {
    const wsRe = /<(?:[a-z0-9_]+:)?Worksheet\b([^>]*)>([\s\S]*?)<\/(?:[a-z0-9_]+:)?Worksheet>/gi;
    const sheets = [];
    let wm;
    while ((wm = wsRe.exec(text)) !== null) {
      const wsName = parseXmlAttr(wm[1], 'Name') || `Sheet ${sheets.length + 1}`;
      const grid = parseSpreadsheetMlRows(wm[2]);
      if (grid.length > 0) {
        sheets.push({ name: wsName, grid });
      }
    }
    if (sheets.length > 0) return sheets;
  }

  // 2. Excel SpreadsheetML 2003 tanpa wrapper <Worksheet>
  if (/<(?:[a-z0-9_]+:)?Row\b/i.test(text) && /<(?:[a-z0-9_]+:)?Cell\b/i.test(text)) {
    const grid = parseSpreadsheetMlRows(text);
    if (grid.length > 0) return [{ name: 'Sheet1', grid }];
  }

  // 3. HTML <table> (.xls export dari web/aplikasi sekolah)
  if (/<tr\b/i.test(text) && /<t[dh]\b/i.test(text)) {
    const grid = [];
    const trRe = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi;
    const tdRe = /<t[dh]\b[^>]*>([\s\S]*?)<\/t[dh]>/gi;
    let rm;
    while ((rm = trRe.exec(text)) !== null) {
      const cells = [];
      tdRe.lastIndex = 0;
      let cm;
      while ((cm = tdRe.exec(rm[1])) !== null) {
        const cleanCell = decodeXmlEntities(cm[1].replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim());
        cells.push(cleanCell);
      }
      if (cells.some(Boolean)) grid.push(cells);
    }
    if (grid.length > 0) return [{ name: 'Sheet1', grid }];
  }

  return null;
}

function parseHtmlOrSpreadsheetMlGrid(rawText = '') {
  const sheets = parseHtmlOrSpreadsheetMlSheets(rawText);
  return sheets?.[0]?.grid || null;
}

export async function parseSpreadsheetInput(input, fileName = '') {
  const lowerName = String(fileName || input?.name || '').toLowerCase();

  if (typeof input === 'string') {
    const delim = detectDelimiter(input);
    const grid = parseDelimitedText(input, delim);
    const extracted = extractTableFromGrid(grid);
    return {
      sourceType: delim === '\t' ? 'paste' : 'csv',
      fileName: fileName || 'Data Tempelan Excel',
      sheets: [{ name: 'Sheet1', grid, ...extracted }],
      activeSheetName: 'Sheet1'
    };
  }

  const isTextTable = /\.(csv|tsv|txt)$/i.test(lowerName)
    || String(input?.type || '').toLowerCase().includes('csv')
    || String(input?.type || '').toLowerCase().includes('text');

  if (isTextTable && typeof input?.text === 'function') {
    const text = await input.text();
    const forcedDelim = /\.tsv$/i.test(lowerName) ? '\t' : null;
    const grid = parseDelimitedText(text, forcedDelim);
    const extracted = extractTableFromGrid(grid);
    return {
      sourceType: /\.tsv$/i.test(lowerName) ? 'tsv' : 'csv',
      fileName: fileName || input.name || 'data.csv',
      sheets: [{ name: 'Data CSV', grid, ...extracted }],
      activeSheetName: 'Data CSV'
    };
  }

  const buffer = typeof input?.arrayBuffer === 'function'
    ? await input.arrayBuffer()
    : input;

  try {
    const sheets = await parseXlsxArchive(buffer);
    const bestSheet = sheets.reduce(
      (best, s) => ((s.records?.length || 0) > (best?.records?.length || 0) ? s : best),
      sheets[0]
    );
    return {
      sourceType: 'xlsx',
      fileName: fileName || input?.name || 'data.xlsx',
      sheets,
      activeSheetName: bestSheet?.name || sheets[0]?.name || 'Sheet1'
    };
  } catch (xlsxErr) {
    let fallbackText = '';
    if (typeof input?.text === 'function') {
      fallbackText = await input.text().catch(() => '');
    } else if (buffer instanceof ArrayBuffer || ArrayBuffer.isView(buffer)) {
      const bytes = buffer instanceof ArrayBuffer ? new Uint8Array(buffer) : new Uint8Array(buffer.buffer, buffer.byteOffset, buffer.byteLength);
      if (!(bytes[0] === 0x50 && bytes[1] === 0x4b)) {
        fallbackText = new TextDecoder('utf-8', { fatal: false }).decode(bytes);
      }
    }
    if (fallbackText && !fallbackText.startsWith('PK')) {
      const structuredSheets = parseHtmlOrSpreadsheetMlSheets(fallbackText);
      if (Array.isArray(structuredSheets) && structuredSheets.length > 0) {
        const builtSheets = structuredSheets.map(s => ({
          name: s.name,
          grid: s.grid,
          ...extractTableFromGrid(s.grid)
        }));
        const hasAnyRecords = builtSheets.some(s => (s.headers?.length || 0) > 0 && (s.records?.length || 0) > 0);
        if (hasAnyRecords) {
          const bestSheet = builtSheets.reduce(
            (best, s) => ((s.records?.length || 0) > (best?.records?.length || 0) ? s : best),
            builtSheets[0]
          );
          return {
            sourceType: 'xls',
            fileName: fileName || input?.name || 'data.xls',
            sheets: builtSheets,
            activeSheetName: bestSheet?.name || builtSheets[0].name
          };
        }
      }
      const grid = parseHtmlOrSpreadsheetMlGrid(fallbackText) || parseDelimitedText(fallbackText);
      const extracted = extractTableFromGrid(grid);
      if (extracted.headers.length > 0 && extracted.records.length > 0) {
        return {
          sourceType: 'csv',
          fileName: fileName || input?.name || 'data.csv',
          sheets: [{ name: 'Sheet1', grid, ...extracted }],
          activeSheetName: 'Sheet1'
        };
      }
    }
    throw new Error(`Gagal membaca file spreadsheet: ${xlsxErr.message}`);
  }
}

export function normalizeFieldLookupKey(key = '') {
  return String(key || '')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
}

export function resolveRowValue(row = {}, fieldName = '') {
  if (!row || !fieldName) return '';
  if (Object.prototype.hasOwnProperty.call(row, fieldName)) {
    return String(row[fieldName] ?? '').trim();
  }
  const targetNorm = normalizeFieldLookupKey(fieldName);
  for (const [k, v] of Object.entries(row)) {
    if (k.startsWith('_')) continue;
    if (normalizeFieldLookupKey(k) === targetNorm) {
      return String(v ?? '').trim();
    }
  }
  return '';
}

export function parseNumericAmount(val) {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  let s = String(val ?? '').trim();
  if (!s || s === '-' || /^rp\.?\s*-$/i.test(s)) return 0;
  s = s.replace(/rp\.?/gi, '').replace(/\s+/g, '');

  if (/^\d{1,3}(\.\d{3})+(,\d{1,2})?$/.test(s)) {
    s = s.replace(/\./g, '').replace(',', '.');
  } else if (/^\d{1,3}(,\d{3})+(\.\d{1,2})?$/.test(s)) {
    s = s.replace(/,/g, '');
  } else if (/^\d+,\d{1,2}$/.test(s)) {
    s = s.replace(',', '.');
  } else {
    s = s.replace(/[^0-9.-]/g, '');
  }
  const n = Number(s);
  return Number.isFinite(n) ? n : 0;
}

export function formatCurrencyId(val, { prefix = 'Rp ', zeroText = 'Rp 0' } = {}) {
  const num = parseNumericAmount(val);
  if (num === 0) return zeroText;
  const absFormatted = Math.round(Math.abs(num)).toLocaleString('id-ID');
  return `${num < 0 ? '-' : ''}${prefix}${absFormatted}`;
}

export function formatCellByType(rawVal = '', format = 'text') {
  const s = String(rawVal ?? '').trim();
  if (format === 'currency') {
    if (!s) return '-';
    if (isNaN(parseNumericAmount(s)) && !/\d/.test(s)) return s;
    return formatCurrencyId(s);
  }
  if (format === 'number') {
    if (!s) return '0';
    const num = parseNumericAmount(s);
    return Math.round(num).toLocaleString('id-ID');
  }
  return s || '-';
}

function escapeHtmlBasic(str = '') {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function evaluatePlaceholderToken(token = '', row = {}, systemVars = {}) {
  const trimmed = String(token || '').trim();
  const colonIdx = trimmed.indexOf(':');
  let fn = '';
  let key = trimmed;
  if (colonIdx > 0) {
    fn = trimmed.slice(0, colonIdx).trim().toLowerCase();
    key = trimmed.slice(colonIdx + 1).trim();
  }

  let rawVal = '';
  const keyNorm = normalizeFieldLookupKey(key);
  for (const [sk, sv] of Object.entries(systemVars || {})) {
    if (normalizeFieldLookupKey(sk) === keyNorm) {
      rawVal = String(sv ?? '');
      break;
    }
  }
  if (!rawVal) {
    rawVal = resolveRowValue(row, key);
  }

  let formatted = rawVal;
  if (fn === 'rupiah' || fn === 'rp') {
    formatted = formatCurrencyId(rawVal);
  } else if (fn === 'angka' || fn === 'num') {
    formatted = formatCellByType(rawVal, 'number');
  } else if (fn === 'upper') {
    formatted = rawVal.toUpperCase();
  }

  const trimmedRaw = String(rawVal ?? '').trim();
  const isZeroOrEmpty = !trimmedRaw
    || trimmedRaw === '-'
    || ((fn === 'rupiah' || fn === 'rp' || fn === 'angka' || fn === 'num' || /^[-+Rp.\s\d,]+$/i.test(trimmedRaw)) && parseNumericAmount(trimmedRaw) === 0);

  return { rawVal, formatted, fn, key, isZeroOrEmpty };
}

export function renderTemplateText(template = '', row = {}, systemVars = {}, { htmlEscape = false } = {}) {
  const raw = String(template ?? '');
  if (!raw) return '';

  return raw.replace(/\{\{\s*([^}]+?)\s*\}\}/g, (_, token) => {
    const { formatted } = evaluatePlaceholderToken(token, row, systemVars);
    return htmlEscape ? escapeHtmlBasic(formatted) : formatted;
  });
}

/**
 * Menghapus otomatis baris <tr> pada tabel di template HTML apabila seluruh token nominal/placeholder-nya
 * bernilai Rp 0 atau kosong, lalu merapikan ulang kolom nomor urut (1, 2, 3...).
 */
export function stripZeroPlaceholderTableRows(html = '', row = {}, systemVars = {}) {
  const source = String(html ?? '');
  if (!source || !source.includes('{{') || !/<tbody/i.test(source)) return source;

  return source.replace(/(<tbody\b[^>]*>)([\s\S]*?)(<\/tbody>)/gi, (_, openTbody, tbodyInner, closeTbody) => {
    const keptRows = [];
    const trRe = /<tr\b([^>]*)>([\s\S]*?)<\/tr>/gi;
    let rm;

    while ((rm = trRe.exec(tbodyInner)) !== null) {
      const trAttrs = rm[1] || '';
      const trInner = rm[2] || '';
      const isHeaderOrTotal = /data-header\s*=\s*["']?true|<th\b|colspan\s*=|\b(jumlah\s+total|total\s+tagihan|grand\s+total)\b/i.test(`${trAttrs} ${trInner}`);

      if (!isHeaderOrTotal && /\{\{\s*[^}]+?\s*\}\}/.test(trInner)) {
        const tokens = [];
        trInner.replace(/\{\{\s*([^}]+?)\s*\}\}/g, (__, tok) => {
          tokens.push(evaluatePlaceholderToken(tok, row, systemVars));
          return '';
        });

        const hasCurrencyToken = tokens.some(t => t.fn === 'rupiah' || t.fn === 'rp' || t.fn === 'angka' || t.fn === 'num');
        const allCurrencyZero = hasCurrencyToken && tokens
          .filter(t => t.fn === 'rupiah' || t.fn === 'rp' || t.fn === 'angka' || t.fn === 'num')
          .every(t => t.isZeroOrEmpty);
        const allTokensEmpty = tokens.length > 0 && tokens.every(t => t.isZeroOrEmpty);

        if (allCurrencyZero || allTokensEmpty) {
          continue;
        }
      }

      keptRows.push(`<tr${trAttrs}>${trInner}</tr>`);
    }

    // Rapikan ulang nomor urut di sel pertama bila berisi angka urut 1, 2, 3...
    let seq = 0;
    const renumbered = keptRows.map((trHtml) => {
      const isHeaderOrTotal = /data-header\s*=\s*["']?true|<th\b|colspan\s*=/i.test(trHtml);
      if (isHeaderOrTotal) return trHtml;
      return trHtml.replace(
        /(<tr\b[^>]*>\s*<td\b[^>]*>(?:\s*<p\b[^>]*>)?\s*)(\d+)(\s*(?:<\/p>)?\s*<\/td>)/i,
        (__, before, _oldNum, after) => {
          seq++;
          return `${before}${seq}${after}`;
        }
      );
    });

    return `${openTbody}${renumbered.join('')}${closeTbody}`;
  });
}

export function buildRecipientUnits(records = [], template = {}) {
  const active = (records || []).filter(r => r && r._included !== false);
  const groupField = String(template?.groupByField || '').trim();
  if (!groupField) {
    return active.map((row, idx) => ({
      key: `${row._rowId || idx}`,
      primaryRow: row,
      rows: [row]
    }));
  }

  const groups = [];
  const byKey = new Map();
  active.forEach((row, idx) => {
    const val = resolveRowValue(row, groupField) || `__row_${idx}`;
    const norm = val.toLowerCase();
    if (!byKey.has(norm)) {
      const grp = { key: val, primaryRow: row, rows: [row] };
      byKey.set(norm, grp);
      groups.push(grp);
    } else {
      byKey.get(norm).rows.push(row);
    }
  });
  return groups;
}

export function heuristicAnalyzeColumns(headers = [], records = []) {
  const cleanHeaders = Array.isArray(headers) ? headers.filter(Boolean) : [];
  if (cleanHeaders.length === 0) return cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan);

  const findHeader = (re) => cleanHeaders.find(h => re.test(h)) || '';

  const recipientField = findHeader(/\b(nama[_\s]*(?:siswa|murid|peserta|lengkap|penerima|guru|pegawai)?|siswa|peserta|penerima)\b/i)
    || cleanHeaders.find(h => !/^(no|nomor|id|nis|nisn|kode)$/i.test(h))
    || cleanHeaders[0];
  const waliField = findHeader(/\b(wali|orang[_\s]*tua|ortu|ayah|ibu)\b/i);
  const classField = findHeader(/\b(kelas|rombel|jurusan|unit|jenjang|sekolah)\b/i);
  const periodField = findHeader(/\b(bulan|periode|semester|tahun)\b/i);
  const dueField = findHeader(/\b(jatuh[_\s]*tempo|batas|tenggat|tanggal[_\s]*bayar)\b/i);
  const noteField = findHeader(/\b(ket|keterangan|catatan|status)\b/i);
  const totalField = findHeader(/\b(total|jumlah[_\s]*(?:tagihan|biaya|bayar|semua)?|grand[_\s]*total)\b/i);

  const moneyRe = /\b(spp|uang|gedung|bangunan|tagihan|tunggakan|biaya|iuran|bayar|nominal|tarif|infak|kas|daftar[_\s]*ulang|seragam|ujian|pkl|prakerin|lks|modul|total|jumlah|sisa)\b/i;
  const isMostlyNumericCol = (h) => {
    const vals = records.slice(0, 12).map(r => resolveRowValue(r, h)).filter(Boolean);
    if (vals.length === 0) return false;
    const numericCount = vals.filter(v => /^[-+Rp.\s\d,]+$/i.test(v) && /\d/.test(v) && parseNumericAmount(v) >= 0).length;
    return numericCount >= Math.ceil(vals.length * 0.65);
  };

  const feeHeaders = cleanHeaders.filter(h =>
    h !== totalField
    && h !== recipientField
    && h !== classField
    && h !== waliField
    && !/^(no|urut|nis|nisn|nik|id|hp|wa|telepon)$/i.test(h)
    && (moneyRe.test(h) || (isMostlyNumericCol(h) && !/tahun|semester|nilai|jam|pukul/i.test(h)))
  );

  // Deteksi apakah ada beberapa baris Excel untuk 1 penerima yang sama
  let detectedGroupField = '';
  if (recipientField && records.length > 2) {
    const uniqueNames = new Set(records.map(r => resolveRowValue(r, recipientField).toLowerCase()).filter(Boolean));
    if (uniqueNames.size > 0 && uniqueNames.size <= records.length * 0.75) {
      detectedGroupField = recipientField;
    }
  }

  const isFinancial = feeHeaders.length > 0 || Boolean(totalField) || cleanHeaders.some(h => /tagihan|spp|biaya|tunggakan|nominal|pembayaran|keuangan/i.test(h));
  const isMeeting = cleanHeaders.some(h => /agenda|rapat|undangan|acara|waktu|jam|tempat/i.test(h));

  if (detectedGroupField && records.length > 0) {
    const colSpecs = cleanHeaders
      .filter(h => h !== detectedGroupField && h !== waliField && h !== classField)
      .slice(0, 5)
      .map(h => {
        const isMoney = moneyRe.test(h) || isMostlyNumericCol(h);
        return {
          header: h.replace(/_/g, ' '),
          valueTemplate: `{{${h}}}`,
          format: isMoney ? 'currency' : 'text',
          align: isMoney ? 'right' : 'left'
        };
      });
    const template = cloneMailMergeTemplate(isFinancial ? MAIL_MERGE_PRESETS.tagihan_keuangan : MAIL_MERGE_PRESETS.rincian_kolom_bebas);
    template.recipientField = recipientField;
    template.groupByField = detectedGroupField;
    template.halTemplate = isFinancial
      ? `Pemberitahuan Rincian Keuangan - {{${recipientField}}}`
      : `Pemberitahuan Data Resmi - {{${recipientField}}}`;
    template.tujuanTemplate = waliField
      ? `Yth. {{${waliField}}}\nOrang Tua / Wali dari {{${recipientField}}}${classField ? ` ({{${classField}}})` : ''}\nDi Tempat`
      : `Yth. Bapak/Ibu Orang Tua / Wali dari {{${recipientField}}}${classField ? ` ({{${classField}}})` : ''}\nDi Tempat`;
    template.tableConfig = {
      ...template.tableConfig,
      mode: 'columns_grid',
      sourceMode: 'grouped_rows',
      borderStyle: 'grid',
      headerRow: true,
      showTotalRow: Boolean(isFinancial),
      totalLabel: 'TOTAL',
      totalField: totalField || (colSpecs.find(c => c.format === 'currency')?.valueTemplate?.replace(/^\{\{|\}\}$/g, '') || ''),
      columns: colSpecs
    };
    return template;
  }

  if (isFinancial) {
    const template = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan);
    template.recipientField = recipientField;
    template.groupByField = '';
    template.halTemplate = `Pemberitahuan Rincian Keuangan Siswa a.n. {{${recipientField}}}`;
    template.tujuanTemplate = waliField
      ? `Yth. {{${waliField}}}\nOrang Tua / Wali dari {{${recipientField}}}${classField ? ` ({{${classField}}})` : ''}\nDi Tempat`
      : `Yth. Orang Tua / Wali Peserta Didik\n{{${recipientField}}}${classField ? ` ({{${classField}}})` : ''}\nDi Tempat`;

    const periodeSnippet = periodField ? ` pada periode {{${periodField}}}` : '';
    template.openingText = `Assalamu’alaikum Warahmatullahi Wabarakatuh.\nDengan hormat, semoga Bapak/Ibu Orang Tua/Wali peserta didik senantiasa berada dalam lindungan Allah SWT.\nBerdasarkan catatan administrasi bendahara sekolah${periodeSnippet}, bersama ini kami sampaikan rincian kewajiban keuangan peserta didik atas nama {{${recipientField}}}${classField ? ` (Kelas {{${classField}}})` : ''} sebagai berikut:`;

    const tempoSnippet = dueField ? ` selambat-lambatnya tanggal {{${dueField}}}` : '';
    template.closingText = `Pembayaran dapat dilakukan langsung melalui Bagian Keuangan / Tata Usaha sekolah pada jam kerja${tempoSnippet}. Apabila Bapak/Ibu telah melakukan pelunasan sebelum surat ini diterima, mohon abaikan surat ini dan konfirmasikan bukti pembayaran kepada petugas Tata Usaha.\nDemikian surat pemberitahuan ini kami sampaikan. Atas perhatian dan kerja sama Bapak/Ibu kami ucapkan terima kasih.\nWassalamu’alaikum Warahmatullahi Wabarakatuh.`;

    const itemsSource = feeHeaders.length > 0 ? feeHeaders : (totalField ? [totalField] : []);
    template.tableConfig = {
      ...template.tableConfig,
      mode: 'breakdown_rows',
      sourceMode: 'columns',
      borderStyle: 'grid',
      headerRow: true,
      colNoHeader: 'No',
      colLabelHeader: 'Jenis Biaya / Uraian Tagihan',
      colValueHeader: 'Nominal Tagihan',
      colNoteHeader: 'Keterangan',
      showNoCol: true,
      showNoteCol: Boolean(noteField),
      skipZeroOrEmpty: true,
      showTotalRow: true,
      totalLabel: 'JUMLAH TOTAL',
      totalField: totalField || '',
      breakdownItems: itemsSource.map(h => ({
        label: h.replace(/_/g, ' '),
        field: h,
        format: 'currency',
        note: noteField ? `{{${noteField}}}` : ''
      }))
    };
    return template;
  }

  if (isMeeting) {
    const template = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.undangan_personal);
    template.recipientField = recipientField;
    template.tableConfig.identityRows = cleanHeaders
      .filter(h => h !== waliField && !/^(no|urut)$/i.test(h))
      .slice(0, 7)
      .map(h => ({
        label: h.replace(/_/g, ' '),
        valueTemplate: `{{${h}}}`
      }));
    return template;
  }

  const fallback = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.rincian_kolom_bebas);
  fallback.recipientField = recipientField;
  fallback.halTemplate = `Pemberitahuan Resmi ({{${recipientField}}})`;
  fallback.tujuanTemplate = waliField
    ? `Yth. {{${waliField}}}\nWali dari {{${recipientField}}}\nDi Tempat`
    : `Yth. Bapak/Ibu / {{${recipientField}}}\nDi Tempat`;
  fallback.tableConfig = {
    ...fallback.tableConfig,
    mode: 'identity_kv',
    borderStyle: 'none',
    identityRows: cleanHeaders
      .filter(h => !/^(no|urut)$/i.test(h))
      .slice(0, 8)
      .map(h => ({
        label: h.replace(/_/g, ' '),
        valueTemplate: `{{${h}}}`
      }))
  };
  return fallback;
}

function buildDynamicTableBlock(template = {}, unitObj = {}, systemVars = {}) {
  const cfg = template?.tableConfig || {};
  const mode = cfg.mode || 'breakdown_rows';
  if (mode === 'none') return null;

  const primaryRow = unitObj?.primaryRow || {};
  const unitRows = Array.isArray(unitObj?.rows) && unitObj.rows.length > 0 ? unitObj.rows : [primaryRow];
  const borderStyle = cfg.borderStyle || (mode === 'identity_kv' ? 'none' : 'grid');

  if (mode === 'identity_kv') {
    const kvRows = (cfg.identityRows || [])
      .filter(r => r && (r.label || r.valueTemplate))
      .map(r => {
        const label = renderTemplateText(r.label || '', primaryRow, systemVars);
        const valRaw = renderTemplateText(r.valueTemplate || '', primaryRow, systemVars);
        const valFmt = r.format && r.format !== 'text'
          ? formatCellByType(valRaw, r.format)
          : (valRaw || '-');
        return { label, value: `: ${valFmt}` };
      });
    if (kvRows.length === 0) return null;
    return {
      type: 'identityTable',
      colWidthsPct: [34, 66],
      rows: kvRows
    };
  }

  if (mode === 'columns_grid') {
    const cols = (cfg.columns || []).filter(c => c && (c.header || c.valueTemplate || c.field));
    if (cols.length === 0) return null;
    const includeNo = Boolean(cfg.showNoCol);
    const dataRowsSource = cfg.sourceMode === 'grouped_rows' ? unitRows : [primaryRow];

    const headerCells = [
      ...(includeNo ? [{ text: cfg.colNoHeader || 'No', bold: true, align: 'center' }] : []),
      ...cols.map(c => ({ text: c.header || c.field || 'Kolom', bold: true, align: 'center' }))
    ];

    const tableRows = [
      { isHeader: true, cells: headerCells }
    ];

    let computedSum = 0;
    let sumColIdx = -1;
    cols.forEach((c, idx) => {
      if (sumColIdx === -1 && (c.format === 'currency' || c.format === 'number' || c.isTotalTarget)) {
        sumColIdx = idx;
      }
    });

    dataRowsSource.forEach((r, rIdx) => {
      const cells = [
        ...(includeNo ? [{ text: String(rIdx + 1), align: 'center' }] : []),
        ...cols.map((c, cIdx) => {
          const tpl = c.valueTemplate || (c.field ? `{{${c.field}}}` : '');
          const rawVal = renderTemplateText(tpl, r, systemVars);
          if (cIdx === sumColIdx) {
            computedSum += parseNumericAmount(rawVal);
          }
          const formatted = c.format && c.format !== 'text'
            ? formatCellByType(rawVal, c.format)
            : (rawVal || '-');
          return {
            text: formatted,
            align: c.align || (c.format === 'currency' || c.format === 'number' ? 'right' : 'left')
          };
        })
      ];
      tableRows.push({ cells });
    });

    if (cfg.showTotalRow && (cfg.totalField || sumColIdx !== -1)) {
      const totalRaw = cfg.totalField ? resolveRowValue(primaryRow, cfg.totalField) : '';
      const totalDisplay = totalRaw ? formatCurrencyId(totalRaw) : formatCurrencyId(computedSum);
      const totalCols = headerCells.length;
      if (totalCols >= 2) {
        const targetCol = includeNo ? sumColIdx + 1 : sumColIdx;
        if (targetCol > 0 && targetCol < totalCols) {
          const footerCells = [{ text: cfg.totalLabel || 'TOTAL', bold: true, align: 'right', colspan: targetCol }];
          footerCells.push({ text: totalDisplay, bold: true, align: 'right' });
          for (let k = targetCol + 1; k < totalCols; k++) {
            footerCells.push({ text: '', bold: true });
          }
          tableRows.push({ cells: footerCells });
        } else {
          tableRows.push({
            cells: [
              { text: cfg.totalLabel || 'TOTAL', bold: true, align: 'right', colspan: Math.max(1, totalCols - 1) },
              { text: totalDisplay, bold: true, align: 'right' }
            ]
          });
        }
      }
    }

    const colWidthsPct = includeNo
      ? [8, ...cols.map(c => Number(c.widthPct) || Math.floor(92 / cols.length))]
      : cols.map(c => Number(c.widthPct) || Math.floor(100 / cols.length));

    return {
      type: 'table',
      headerRow: true,
      borderStyle,
      colWidthsPct,
      rows: tableRows
    };
  }

  // Default: 'breakdown_rows' (Rincian multi-baris dinamis)
  if (cfg.sourceMode === 'grouped_rows' && (cfg.columns || []).length > 0) {
    return buildDynamicTableBlock(
      { ...template, tableConfig: { ...cfg, mode: 'columns_grid' } },
      unitObj,
      systemVars
    );
  }

  const items = Array.isArray(cfg.breakdownItems) ? cfg.breakdownItems : [];
  if (items.length === 0) return null;

  const showNo = cfg.showNoCol !== false;
  const showNote = cfg.showNoteCol !== false;
  const headerCells = [
    ...(showNo ? [{ text: cfg.colNoHeader || 'No', bold: true, align: 'center' }] : []),
    { text: cfg.colLabelHeader || 'Jenis Biaya / Uraian', bold: true, align: 'center' },
    { text: cfg.colValueHeader || 'Nominal', bold: true, align: 'center' },
    ...(showNote ? [{ text: cfg.colNoteHeader || 'Keterangan', bold: true, align: 'center' }] : [])
  ];

  const rows = [{ isHeader: true, cells: headerCells }];
  let sumAmount = 0;
  let seqNo = 0;

  for (const item of items) {
    if (!item) continue;
    const rawVal = item.field
      ? resolveRowValue(primaryRow, item.field)
      : renderTemplateText(item.valueTemplate || '', primaryRow, systemVars);
    const numVal = parseNumericAmount(rawVal);

    if (cfg.skipZeroOrEmpty !== false) {
      if (!rawVal || rawVal === '-' || (item.format === 'currency' && numVal === 0)) {
        continue;
      }
    }

    seqNo++;
    sumAmount += numVal;
    const labelText = renderTemplateText(item.label || item.field || '-', primaryRow, systemVars);
    const valueText = item.format === 'currency'
      ? formatCurrencyId(rawVal || 0)
      : (item.format === 'number' ? formatCellByType(rawVal, 'number') : (rawVal || '-'));
    const noteText = showNote ? renderTemplateText(item.note || '-', primaryRow, systemVars) : '';

    rows.push({
      cells: [
        ...(showNo ? [{ text: String(seqNo), align: 'center' }] : []),
        { text: labelText || '-', align: 'left' },
        { text: valueText, align: item.format === 'currency' || item.format === 'number' ? 'right' : 'left' },
        ...(showNote ? [{ text: noteText || '-', align: 'left' }] : [])
      ]
    });
  }

  if (rows.length === 1) {
    rows.push({
      cells: [
        ...(showNo ? [{ text: '1', align: 'center' }] : []),
        { text: 'Administrasi / Tagihan Terdaftar', align: 'left' },
        { text: cfg.totalField ? formatCurrencyId(resolveRowValue(primaryRow, cfg.totalField) || 0) : 'Rp 0', align: 'right' },
        ...(showNote ? [{ text: '-', align: 'left' }] : [])
      ]
    });
  }

  if (cfg.showTotalRow !== false) {
    const explicitTotal = cfg.totalField ? resolveRowValue(primaryRow, cfg.totalField) : '';
    const finalTotal = explicitTotal && parseNumericAmount(explicitTotal) > 0
      ? formatCurrencyId(explicitTotal)
      : formatCurrencyId(sumAmount);
    const labelColSpan = (showNo ? 2 : 1);
    const totalCells = [
      { text: cfg.totalLabel || 'JUMLAH TOTAL', bold: true, align: 'right', colspan: labelColSpan },
      { text: finalTotal, bold: true, align: 'right' },
      ...(showNote ? [{ text: '', bold: true }] : [])
    ];
    rows.push({ cells: totalCells });
  }

  const colWidthsPct = showNo && showNote
    ? [7, 45, 25, 23]
    : (showNo ? [8, 60, 32] : (showNote ? [48, 27, 25] : [65, 35]));

  return {
    type: 'table',
    headerRow: true,
    borderStyle,
    colWidthsPct,
    rows
  };
}

export function resolveUnitForRecipient(unitObj = {}, template = {}, fallbackUnitId = 'smk') {
  const mode = String(template?.unitMode || 'auto').toLowerCase();
  if (mode === 'smp' || mode === 'smk') return mode;

  const rowText = Object.entries(unitObj?.primaryRow || {})
    .filter(([k]) => !k.startsWith('_'))
    .map(([, v]) => String(v || ''))
    .join(' ');
  const detected = detectTargetUnitFromText(rowText, fallbackUnitId);
  return normalizeUnitId(detected || fallbackUnitId);
}

function extractPlainTitleFromHtml(html = '') {
  const hMatch = String(html || '').match(/<(?:h1|h2)[^>]*data-smart-role=["']title["'][^>]*>([\s\S]*?)<\/(?:h1|h2)>/i)
    || String(html || '').match(/<(?:h1|h2)[^>]*>([\s\S]*?)<\/(?:h1|h2)>/i);
  if (!hMatch) return '';
  return hMatch[1].replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
}

export function normalizeTemplatePageSetup(setup = {}, fallback = {}) {
  const paper = String(setup?.paperSize || fallback?.paperSize || 'a4').toLowerCase();
  const orient = String(setup?.orientation || fallback?.orientation || 'portrait').toLowerCase() === 'landscape' ? 'landscape' : 'portrait';
  const rawMargins = setup?.margins || fallback?.margins || {};
  const toCm = (v, def) => {
    const n = Number(v);
    if (!Number.isFinite(n) || n <= 0) return def;
    return Number((n > 50 ? n / 567 : n).toFixed(2));
  };
  return {
    paperSize: ['a4', 'f4', 'letter', 'legal'].includes(paper) ? paper : 'a4',
    orientation: orient,
    margins: {
      top: toCm(rawMargins.top, 2.0),
      bottom: toCm(rawMargins.bottom, 2.0),
      left: toCm(rawMargins.left, 2.5),
      right: toCm(rawMargins.right, 2.0)
    },
    fontFamily: String(setup?.fontFamily || fallback?.fontFamily || 'Times New Roman'),
    fontSize: String(setup?.fontSize || fallback?.fontSize || '12'),
    lineSpacing: String(setup?.lineSpacing || fallback?.lineSpacing || '1.15'),
    showKop: setup?.showKop !== undefined ? Boolean(setup.showKop) : (fallback?.showKop !== false)
  };
}

export function convertTemplateSourceToMailMerge({
  sourceType = 'wordpro', // 'wordpro' | 'canvas' | 'vault'
  smartDocument = null,
  canvasDocument = null,
  vaultLetter = null,
  docModelToSmartPagesFn = null,
  letterOptions = {},
  schoolProfile = {},
  currentTemplate = null
} = {}) {
  const base = cloneMailMergeTemplate(currentTemplate || MAIL_MERGE_PRESETS.tagihan_keuangan);
  let pages = [];
  let sourceTitle = base.letterTitle;
  let sourceSetup = { ...letterOptions };
  let sourceSchool = schoolProfile || {};
  let sourceLabel = 'Kanvas Word Pro';

  if (sourceType === 'wordpro' && smartDocument) {
    const rawPages = Array.isArray(smartDocument.pages) ? smartDocument.pages : [];
    pages = rawPages.map((p, idx) => ({
      id: p?.id || `mm-wp-${idx + 1}`,
      html: String(p?.html || '<p><br></p>')
    }));
    if (smartDocument.schoolProfile) sourceSchool = smartDocument.schoolProfile;
    sourceTitle = smartDocument.meta?.title || extractPlainTitleFromHtml(pages[0]?.html) || sourceTitle;
    sourceLabel = 'Dokumen Word Pro yang Sedang Dibuka';
  } else if (sourceType === 'canvas' && canvasDocument) {
    if (typeof docModelToSmartPagesFn !== 'function') {
      throw new Error('Fungsi konversi halaman tidak tersedia.');
    }
    const targetSchool = canvasDocument.letterData?.schoolProfile || sourceSchool;
    const conv = docModelToSmartPagesFn(canvasDocument, targetSchool);
    pages = (conv.pages || []).map((p, idx) => ({
      id: p?.id || `mm-cv-${idx + 1}`,
      html: String(p?.html || '<p><br></p>')
    }));
    sourceSchool = targetSchool;
    sourceSetup = {
      ...sourceSetup,
      ...(canvasDocument.pageSetup || {}),
      ...(canvasDocument.paperSize ? { paperSize: canvasDocument.paperSize } : {}),
      ...(canvasDocument.orientation ? { orientation: canvasDocument.orientation } : {}),
      ...(canvasDocument.customMargins ? { margins: canvasDocument.customMargins } : {}),
      ...(canvasDocument.fontFamily ? { fontFamily: canvasDocument.fontFamily } : {}),
      ...(canvasDocument.fontSize ? { fontSize: canvasDocument.fontSize } : {}),
      ...(canvasDocument.lineSpacing ? { lineSpacing: canvasDocument.lineSpacing } : {})
    };
    sourceTitle = canvasDocument.meta?.title || extractPlainTitleFromHtml(pages[0]?.html) || sourceTitle;
    sourceLabel = 'Dokumen Halaman Kerja yang Sedang Dibuka';
  } else if (sourceType === 'vault' && vaultLetter) {
    const snapPages = Array.isArray(vaultLetter.smartPagesSnapshot?.pages) ? vaultLetter.smartPagesSnapshot.pages : [];
    const docModel = vaultLetter.document || null;
    sourceSchool = docModel?.letterData?.schoolProfile || sourceSchool;
    if (snapPages.length > 0) {
      pages = snapPages.map((p, idx) => ({
        id: p?.id || `mm-vl-${idx + 1}`,
        html: String(p?.html || '<p><br></p>')
      }));
    } else if (docModel && typeof docModelToSmartPagesFn === 'function') {
      const conv = docModelToSmartPagesFn(docModel, sourceSchool);
      pages = (conv.pages || []).map((p, idx) => ({
        id: p?.id || `mm-vl-${idx + 1}`,
        html: String(p?.html || '<p><br></p>')
      }));
    }
    sourceSetup = {
      ...sourceSetup,
      ...(vaultLetter.smartPagesSnapshot?.letterOptions || {}),
      ...(docModel?.pageSetup || {}),
      ...(docModel?.paperSize ? { paperSize: docModel.paperSize } : {}),
      ...(docModel?.orientation ? { orientation: docModel.orientation } : {}),
      ...(docModel?.customMargins ? { margins: docModel.customMargins } : {}),
      ...(docModel?.fontFamily ? { fontFamily: docModel.fontFamily } : {}),
      ...(docModel?.fontSize ? { fontSize: docModel.fontSize } : {}),
      ...(docModel?.lineSpacing ? { lineSpacing: docModel.lineSpacing } : {})
    };
    sourceTitle = vaultLetter.title || extractPlainTitleFromHtml(pages[0]?.html) || sourceTitle;
    sourceLabel = `Gudang Surat: ${vaultLetter.title || 'Template'}`;
  }

  if (pages.length === 0) {
    throw new Error('Dokumen sumber kosong atau belum berisi halaman yang bisa dijadikan template.');
  }

  const pageSetup = normalizeTemplatePageSetup(sourceSetup, base.pageSetup || letterOptions);
  const extractedTitle = extractPlainTitleFromHtml(pages[0]?.html) || sourceTitle || base.letterTitle;
  const detectedCode = detectLetterTypeCode(`${extractedTitle} ${sourceTitle}`);

  return {
    ...base,
    id: `imported_${sourceType}`,
    name: sourceLabel,
    sourceLabel,
    masterMode: 'canvas_html',
    masterPages: pages,
    pageSetup,
    paperSize: pageSetup.paperSize,
    sourceUnitId: sourceSchool?.unitId || '',
    sourceKopImage: sourceSchool?.kopImage || '',
    letterTitle: extractedTitle,
    kodeJenisSurat: detectedCode || base.kodeJenisSurat || 'PBR',
    hideZeroTableRows: base.hideZeroTableRows !== false,
    autoSyncNomor: true
  };
}

function replaceDynamicTableMarkerInHtml(html = '', tableBlock = null, renderTableBlockHtmlFn = null) {
  let out = String(html ?? '');
  const hasMarker = /\[\[TABEL_MAIL_MERGE\]\]|data-mm-dynamic-table/i.test(out);
  if (!hasMarker) return out;
  const rendered = tableBlock && typeof renderTableBlockHtmlFn === 'function'
    ? renderTableBlockHtmlFn(tableBlock)
    : '';
  out = out.replace(/<div\b[^>]*data-mm-dynamic-table[^>]*>[\s\S]*?<\/div>/gi, rendered);
  out = out.replace(/<p\b[^>]*>\s*\[\[TABEL_MAIL_MERGE\]\]\s*<\/p>/gi, rendered);
  out = out.replace(/\[\[TABEL_MAIL_MERGE\]\]/gi, rendered);
  return out;
}

export function syncNomorInCanvasHtml(html = '', nomorSurat = '') {
  const cleanNomor = String(nomorSurat || '').replace(/^Nomor\s*:\s*/i, '').trim();
  if (!cleanNomor) return html;
  const fullNomorLine = `Nomor: ${cleanNomor}`;
  let s = String(html ?? '');
  if (/data-smart-role=["']nomor["']/i.test(s)) {
    return s.replace(
      /(<(?:p|div)\b[^>]*data-smart-role=["']nomor["'][^>]*>)([\s\S]*?)(<\/(?:p|div)>)/i,
      (_, openTag, _oldBody, closeTag) => `${openTag}${escapeHtmlBasic(fullNomorLine)}${closeTag}`
    );
  }
  return s.replace(
    /(<(?:p|div|span|strong|b)\b[^>]*>\s*)(Nomor\s*:\s*[^<]+?)(\s*<\/(?:p|div|span|strong|b)>)/i,
    (_, openTag, _old, closeTag) => `${openTag}${escapeHtmlBasic(fullNomorLine)}${closeTag}`
  );
}

function normSigWrapMode(val = '') {
  const s = String(val || '').trim().toLowerCase();
  if (s === 'front' || s === 'in_front') return 'front';
  if (s === 'behind') return 'behind';
  if (s === 'top_bottom' || s === 'top-bottom') return 'top_bottom';
  return 'in_line';
}

function buildSigSlotStyleAttr(wrapMode = 'in_line', oxCm = 0, oyCm = 0) {
  const w = normSigWrapMode(wrapMode);
  const ox = Number(oxCm) || 0;
  const oy = Number(oyCm) || 0;
  const parts = [];
  if (w !== 'in_line' || ox !== 0 || oy !== 0) {
    parts.push('position: relative', `left: ${ox}cm`, `top: ${oy}cm`);
  }
  if (w === 'behind') parts.push('z-index: 0', 'opacity: 0.88');
  else if (w === 'front') parts.push('z-index: 25');
  return parts.length ? ` style="${parts.join('; ')};"` : '';
}

export function normalizeSignatureConfig(raw = {}) {
  const src = raw && typeof raw === 'object' ? raw : {};
  const clamp = (val, min, max, def) => {
    const n = Number(val);
    return Number.isFinite(n) ? Math.max(min, Math.min(max, n)) : def;
  };
  const modeRaw = String(src.rightQrMode || '').toLowerCase();
  const rightQrMode = modeRaw === 'qr' ? 'qr' : (modeRaw === 'digital' ? 'digital' : 'manual');
  const fallbackImgW = clamp(src.sigImgWidthCm, 1.8, 5.0, 3.1);
  return {
    showLeftAdminSig: Boolean(src.showLeftAdminSig),
    useAdminSigImage: src.useAdminSigImage !== false,
    leftLead: String(src.leftLead ?? '').trim(),
    leftTitle: String(src.leftTitle ?? src.leftRoleLabel ?? '').trim(),
    leftName: String(src.leftName ?? '').trim(),
    leftNameCustom: Boolean(src.leftNameCustom),
    showRightKepsekSig: src.showRightKepsekSig !== false,
    rightQrMode,
    qrSizeCm: clamp(src.qrSizeCm, 1.6, 3.8, 2.4),
    adminSigWidthCm: clamp(src.adminSigWidthCm, 1.8, 5.0, fallbackImgW),
    kepsekSigWidthCm: clamp(src.kepsekSigWidthCm ?? src.rightSigWidthCm, 1.8, 5.0, fallbackImgW),
    sigImgWidthCm: fallbackImgW,
    sigGapPct: clamp(src.sigGapPct, 0, 32, 18),
    leftColPct: clamp(src.leftColPct, 26, 50, 38),
    adminWrapMode: normSigWrapMode(src.adminWrapMode),
    adminOffsetXCm: clamp(src.adminOffsetXCm, -20, 20, 0),
    adminOffsetYCm: clamp(src.adminOffsetYCm, -20, 20, 0),
    kepsekWrapMode: normSigWrapMode(src.kepsekWrapMode),
    kepsekOffsetXCm: clamp(src.kepsekOffsetXCm, -20, 20, 0),
    kepsekOffsetYCm: clamp(src.kepsekOffsetYCm, -20, 20, 0),
    qrWrapMode: normSigWrapMode(src.qrWrapMode),
    qrOffsetXCm: clamp(src.qrOffsetXCm, -20, 20, 0),
    qrOffsetYCm: clamp(src.qrOffsetYCm, -20, 20, 0)
  };
}

export function buildRecipientSignatureSpec(template = {}, resolvedSchool = {}, formattedDate = '', verificationEntry = null) {
  const sigCfg = normalizeSignatureConfig(template.signatureConfig);
  const isTuSigner = template.signerRole === 'tata_usaha';
  const useQr = sigCfg.showRightKepsekSig && sigCfg.rightQrMode === 'qr' && Boolean(verificationEntry?.qrDataUrl);
  const useDigitalRight = !useQr && sigCfg.showRightKepsekSig && sigCfg.rightQrMode === 'digital';
  const captions = useQr
    ? buildQrCaptionLines({
        signerRole: isTuSigner ? 'tata_usaha' : 'kepala_sekolah',
        school: resolvedSchool,
        principalName: resolvedSchool.principalName || '',
        signerName: isTuSigner ? (resolvedSchool.tuName || '') : (resolvedSchool.principalName || '')
      })
    : { line1: '', line2: '' };

  return {
    type: 'letterSignature',
    showLeftAdminSig: sigCfg.showLeftAdminSig,
    useAdminSigImage: sigCfg.useAdminSigImage,
    leftLead: sigCfg.leftLead || resolvedSchool.adminFinanceLead || 'Hormat kami',
    leftTitle: sigCfg.leftTitle || resolvedSchool.adminFinanceTitle || 'Bagian Administrasi',
    leftName: sigCfg.leftName || resolvedSchool.adminFinanceName || resolvedSchool.tuName || 'Tanti Nurkomalasari, S.Pd',
    leftSignatureImage: sigCfg.useAdminSigImage ? (resolvedSchool.adminFinanceSignatureImage || '') : '',
    showRightKepsekSig: sigCfg.showRightKepsekSig,
    city: resolvedSchool.city || 'Garut',
    date: formattedDate,
    title: isTuSigner ? (resolvedSchool.tuTitle || 'Kepala Tata Usaha') : (resolvedSchool.principalTitle || 'Kepala Sekolah'),
    name: isTuSigner ? (resolvedSchool.tuName || '-') : (resolvedSchool.principalName || 'Dian Nurhamdani, S.Pd.'),
    nip: isTuSigner ? (resolvedSchool.tuNip || '-') : (resolvedSchool.principalNip || '-'),
    rank: isTuSigner ? (resolvedSchool.tuRank || '') : (resolvedSchool.principalRank || ''),
    signerRole: isTuSigner ? 'tata_usaha' : 'kepala_sekolah',
    signatureMode: useQr ? 'qr' : (useDigitalRight ? 'digital' : 'manual'),
    qrImage: useQr ? verificationEntry.qrDataUrl : '',
    rightSignatureImage: useDigitalRight ? (resolvedSchool.principalSignatureImage || '') : '',
    qrSizeCm: sigCfg.qrSizeCm,
    adminSigWidthCm: sigCfg.adminSigWidthCm,
    kepsekSigWidthCm: sigCfg.kepsekSigWidthCm,
    rightSigWidthCm: sigCfg.kepsekSigWidthCm,
    sigGapPct: sigCfg.sigGapPct,
    leftColPct: sigCfg.leftColPct,
    adminWrapMode: sigCfg.adminWrapMode,
    adminOffsetXCm: sigCfg.adminOffsetXCm,
    adminOffsetYCm: sigCfg.adminOffsetYCm,
    kepsekWrapMode: sigCfg.kepsekWrapMode,
    kepsekOffsetXCm: sigCfg.kepsekOffsetXCm,
    kepsekOffsetYCm: sigCfg.kepsekOffsetYCm,
    qrWrapMode: sigCfg.qrWrapMode,
    qrOffsetXCm: sigCfg.qrOffsetXCm,
    qrOffsetYCm: sigCfg.qrOffsetYCm,
    verificationUrl: useQr ? (verificationEntry.verificationUrl || '') : '',
    qrCaption: useQr ? (verificationEntry.qrCaption || captions.line1 || 'Disahkan secara elektronik') : '',
    qrSubCaption: useQr ? (captions.line2 || '') : ''
  };
}

function numberToIndonesianWords(n = 0) {
  const num = Math.floor(Math.abs(Number(n) || 0));
  if (num === 0) return 'nol';
  const units = ['', 'satu', 'dua', 'tiga', 'empat', 'lima', 'enam', 'tujuh', 'delapan', 'sembilan', 'sepuluh', 'sebelas'];
  const convert = (val) => {
    if (val < 12) return units[val];
    if (val < 20) return `${units[val - 10]} belas`;
    if (val < 100) return `${units[Math.floor(val / 10)]} puluh${val % 10 ? ` ${convert(val % 10)}` : ''}`;
    if (val < 200) return `seratus${val % 100 ? ` ${convert(val % 100)}` : ''}`;
    if (val < 1000) return `${units[Math.floor(val / 100)]} ratus${val % 100 ? ` ${convert(val % 100)}` : ''}`;
    if (val < 2000) return `seribu${val % 1000 ? ` ${convert(val % 1000)}` : ''}`;
    if (val < 1000000) return `${convert(Math.floor(val / 1000))} ribu${val % 1000 ? ` ${convert(val % 1000)}` : ''}`;
    if (val < 1000000000) return `${convert(Math.floor(val / 1000000))} juta${val % 1000000 ? ` ${convert(val % 1000000)}` : ''}`;
    if (val < 1000000000000) return `${convert(Math.floor(val / 1000000000))} miliar${val % 1000000000 ? ` ${convert(val % 1000000000)}` : ''}`;
    return `${convert(Math.floor(val / 1000000000000))} triliun${val % 1000000000000 ? ` ${convert(val % 1000000000000)}` : ''}`;
  };
  return convert(num).replace(/\s+/g, ' ').trim();
}

function buildRecipientSystemVars(template = {}, unitObj = {}, {
  nomorSurat = '',
  seqNum = 1,
  formattedDate = '',
  resolvedSchool = {},
  targetUnitId = 'smk'
} = {}) {
  const seqStr = String(seqNum).padStart(3, '0');
  const primaryRow = unitObj?.primaryRow || {};
  const cfg = template?.tableConfig || {};
  const baseVars = {
    Nomor_Surat: nomorSurat,
    Nomor_Urut: seqStr,
    No_Urut: seqStr,
    Tanggal_Surat: formattedDate,
    Nama_Sekolah: resolvedSchool.schoolName || '',
    Unit_Sekolah: targetUnitId.toUpperCase(),
    Kepala_Sekolah: resolvedSchool.principalName || '',
    Nama_Kepsek: resolvedSchool.principalName || '',
    NIP_Kepsek: resolvedSchool.principalNip || '-',
    Tata_Usaha: resolvedSchool.tuName || ''
  };

  let sumAmount = 0;
  const parts = [];
  if (cfg.mode === 'breakdown_rows' && Array.isArray(cfg.breakdownItems)) {
    for (const item of cfg.breakdownItems) {
      if (!item) continue;
      const rawVal = item.field
        ? resolveRowValue(primaryRow, item.field)
        : renderTemplateText(item.valueTemplate || '', primaryRow, baseVars);
      const numVal = parseNumericAmount(rawVal);
      if (cfg.skipZeroOrEmpty !== false && (!rawVal || rawVal === '-' || (item.format === 'currency' && numVal === 0))) {
        continue;
      }
      sumAmount += numVal;
      const lbl = item.label || item.field || 'Item';
      const valTxt = item.format === 'currency' ? formatCurrencyId(rawVal || 0) : (rawVal || '-');
      parts.push(`${lbl}: ${valTxt}`);
    }
  } else if (cfg.mode === 'columns_grid' && Array.isArray(cfg.columns)) {
    const unitRows = Array.isArray(unitObj?.rows) && unitObj.rows.length > 0 ? unitObj.rows : [primaryRow];
    const numCol = cfg.columns.find(c => c.format === 'currency' || c.format === 'number' || c.isTotalTarget);
    if (numCol) {
      for (const r of unitRows) {
        const tpl = numCol.valueTemplate || (numCol.field ? `{{${numCol.field}}}` : '');
        sumAmount += parseNumericAmount(renderTemplateText(tpl, r, baseVars));
      }
    }
  }

  const explicitTotRaw = (cfg.totalField ? resolveRowValue(primaryRow, cfg.totalField) : '')
    || resolveRowValue(primaryRow, 'Total_Tagihan')
    || resolveRowValue(primaryRow, 'Total');
  const explicitTotNum = parseNumericAmount(explicitTotRaw);
  const effectiveTotalNum = explicitTotNum > 0 ? explicitTotNum : sumAmount;
  const totalFormatted = formatCurrencyId(effectiveTotalNum);
  const terbilangText = effectiveTotalNum > 0
    ? `${numberToIndonesianWords(effectiveTotalNum)} rupiah`
    : 'nol rupiah';

  return {
    ...baseVars,
    Total_Tagihan: totalFormatted,
    Total_Tagihan_Terbilang: terbilangText.charAt(0).toUpperCase() + terbilangText.slice(1),
    Rincian_Tagihan_Teks: parts.length > 0 ? parts.join('; ') : `Total Tagihan: ${totalFormatted}`
  };
}

function summarizeRecipientDetailsForQr(template = {}, unitObj = {}, renderedPages = [], systemVars = {}) {
  const primaryRow = unitObj?.primaryRow || {};
  // Jika tersedia renderedPages (canvas_html), ambil teks bersih dari tabel/paragraf penting
  if (Array.isArray(renderedPages) && renderedPages.length > 0) {
    const joinedHtml = renderedPages.map(p => p?.html || '').join(' ');
    const trMatches = [...joinedHtml.matchAll(/<tr\b[^>]*>([\s\S]*?)<\/tr>/gi)]
      .map(m => m[1].replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim())
      .filter(txt => txt && !/^(no\s+jenis|no\s+uraian)/i.test(txt) && /\d/.test(txt));
    if (trMatches.length > 0) {
      return trMatches.slice(0, 6).join(' | ').slice(0, 320);
    }
  }

  const cfg = template?.tableConfig || {};
  if (cfg.mode === 'breakdown_rows' && Array.isArray(cfg.breakdownItems)) {
    const parts = [];
    let sum = 0;
    for (const item of cfg.breakdownItems) {
      const rawVal = item?.field ? resolveRowValue(primaryRow, item.field) : renderTemplateText(item?.valueTemplate || '', primaryRow, systemVars);
      const numVal = parseNumericAmount(rawVal);
      if (cfg.skipZeroOrEmpty !== false && (!rawVal || rawVal === '-' || (item.format === 'currency' && numVal === 0))) continue;
      sum += numVal;
      const lbl = renderTemplateText(item.label || item.field || '', primaryRow, systemVars);
      const valTxt = item.format === 'currency' ? formatCurrencyId(rawVal || 0) : (rawVal || '-');
      parts.push(`${lbl}: ${valTxt}`);
    }
    const explicitTot = cfg.totalField ? resolveRowValue(primaryRow, cfg.totalField) : '';
    const totTxt = explicitTot && parseNumericAmount(explicitTot) > 0 ? formatCurrencyId(explicitTot) : formatCurrencyId(sum);
    if (cfg.showTotalRow !== false) parts.push(`${cfg.totalLabel || 'TOTAL'}: ${totTxt}`);
    if (parts.length > 0) return parts.join(' | ').slice(0, 320);
  }

  return Object.entries(primaryRow)
    .filter(([k, v]) => !k.startsWith('_') && String(v || '').trim() !== '')
    .slice(0, 6)
    .map(([k, v]) => `${k.replace(/_/g, ' ')}: ${v}`)
    .join(' | ')
    .slice(0, 320);
}

export function buildRecipientVerificationEntry(template = {}, unitObj = {}, rowIndex = 0, options = {}) {
  const {
    schoolProfile = {},
    kopGallery = [],
    fallbackUnitId = 'smk',
    startSequence = 1,
    letterDateText = '',
    dateObj = new Date(),
    existingCacheEntry = null,
    verificationOrigin = '',
    renderedPages = []
  } = options;

  const d = dateObj instanceof Date && !Number.isNaN(dateObj.getTime()) ? dateObj : new Date();
  const formattedDate = letterDateText || d.toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
  const targetUnitId = resolveUnitForRecipient(unitObj, template, fallbackUnitId);
  const resolvedSchool = resolveSchoolProfileForUnit(targetUnitId, schoolProfile, kopGallery);
  const schoolCode = getSchoolCodeFromProfile(resolvedSchool, targetUnitId);
  const typeCode = String(template.kodeJenisSurat || detectLetterTypeCode(`${template.letterTitle || ''} ${template.halTemplate || ''}`)).toUpperCase();
  const seqNum = Math.max(1, (Number(startSequence) || 1) + Number(rowIndex || 0));
  const nomorSurat = buildOrderedNomorSurat({
    typeCode,
    sequenceNumber: seqNum,
    schoolCode,
    date: d,
    numberingPattern: resolvedSchool.numberingPattern || '',
    numberingPatternCustomized: Boolean(resolvedSchool.numberingPatternCustomized)
  });

  const systemVars = buildRecipientSystemVars(template, unitObj, {
    nomorSurat,
    seqNum,
    formattedDate,
    resolvedSchool,
    targetUnitId
  });

  const primaryRow = unitObj?.primaryRow || {};
  const recipientName = template.recipientField
    ? resolveRowValue(primaryRow, template.recipientField)
    : (unitObj.key || `Penerima ${rowIndex + 1}`);
  const titleText = renderTemplateText(template.letterTitle || 'SURAT PEMBERITAHUAN', primaryRow, systemVars).trim();
  const halText = renderTemplateText(template.halTemplate || titleText, primaryRow, systemVars).trim();
  const summary = summarizeRecipientDetailsForQr(template, unitObj, renderedPages, systemVars);

  const verificationId = existingCacheEntry?.verificationId || buildVerificationId(typeCode, d.getFullYear());
  const manageToken = existingCacheEntry?.manageToken;

  const payload = buildVerificationPayload({
    entry: {
      typeCode,
      sequenceNumber: seqNum,
      year: d.getFullYear(),
      nomorSurat,
      title: titleText,
      perihal: halText || titleText,
      recipientName: recipientName || '-',
      tanggalSurat: formattedDate,
      summary,
      verificationId
    },
    school: resolvedSchool,
    signerRole: template.signerRole || 'kepala_sekolah',
    verificationId,
    manageToken,
    verificationOrigin: verificationOrigin || undefined
  });

  const qrDataUrl = existingCacheEntry?.verificationUrl === payload.verificationUrl && existingCacheEntry?.qrDataUrl
    ? existingCacheEntry.qrDataUrl
    : generateQrPngDataUrl(payload.verificationUrl);

  return {
    verificationId: payload.verificationId,
    manageToken: payload.manageToken,
    verificationUrl: payload.verificationUrl,
    qrDataUrl,
    payload,
    registered: Boolean(existingCacheEntry?.registered && existingCacheEntry?.payload?.nomorSurat === payload.nomorSurat && existingCacheEntry?.payload?.summary === payload.summary)
  };
}

const SIGNATURE_TABLE_OPEN_RE = /<table\b[^>]*(?:data-smart-role=(?:["']signature["']|signature(?:\s|>))|class=(?:["'][^"']*\bsmart-sig-table\b[^"']*["']|smart-sig-table(?:\s|>)))[^>]*>/i;
const SIGNATURE_TABLE_BLOCK_RE = new RegExp(`${SIGNATURE_TABLE_OPEN_RE.source}[\\s\\S]*?<\\/table>`, 'i');

function extractAttrVal(attrsStr = '', attrName = 'style') {
  const m = String(attrsStr || '').match(new RegExp(`\\s${attrName}=(["'])([\\s\\S]*?)\\1`, 'i'));
  return m ? m[2] : '';
}

function setTagStyleAttr(openTag = '', styleVal = '') {
  const cleanStyle = String(styleVal || '').trim();
  if (!cleanStyle) return openTag;
  if (/\sstyle=(["'])[\s\S]*?\1/i.test(openTag)) {
    return openTag.replace(/\sstyle=(["'])[\s\S]*?\1/i, ` style="${escapeHtmlBasic(cleanStyle)}"`);
  }
  return openTag.replace(/>$/, ` style="${escapeHtmlBasic(cleanStyle)}">`);
}

function buildSignatureBodySlotHtml(sigSpec = {}, resolvedSchool = {}) {
  const qrCm = Math.max(1.6, Math.min(3.8, Number(sigSpec.qrSizeCm) || 2.4));
  const imgCm = Math.max(1.8, Math.min(5.0, Number(sigSpec.rightSigWidthCm) || Number(sigSpec.kepsekSigWidthCm) || Number(sigSpec.sigImgWidthCm) || 3.1));
  const imgMaxH = Number((imgCm * 0.47).toFixed(2));
  if (sigSpec.signatureMode === 'qr' && sigSpec.qrImage) {
    const cap = escapeHtmlBasic(sigSpec.qrCaption || 'Disahkan secara elektronik');
    const qrWrap = normSigWrapMode(sigSpec.qrWrapMode);
    const qrOx = Number(sigSpec.qrOffsetXCm) || 0;
    const qrOy = Number(sigSpec.qrOffsetYCm) || 0;
    const qrStyle = buildSigSlotStyleAttr(qrWrap, qrOx, qrOy);
    return `<div class="smart-sig-qr-wrap wrap-${qrWrap}" data-sig-role="qr" data-wrap-mode="${qrWrap}" data-ox-cm="${qrOx}" data-oy-cm="${qrOy}"${qrStyle}><img src="${escapeHtmlBasic(sigSpec.qrImage)}" alt="Barcode QR Pengesahan Surat" class="smart-sig-qr-img" data-sig-role="qr" data-qr-cm="${qrCm}" style="width: ${qrCm}cm; height: ${qrCm}cm;" /><div class="smart-sig-qr-cap">${cap}</div></div>`;
  }
  if (sigSpec.signatureMode === 'digital') {
    const imgUrl = sigSpec.rightSignatureImage || resolvedSchool?.principalSignatureImage || '';
    const kWrap = normSigWrapMode(sigSpec.kepsekWrapMode);
    const kOx = Number(sigSpec.kepsekOffsetXCm) || 0;
    const kOy = Number(sigSpec.kepsekOffsetYCm) || 0;
    const kStyle = buildSigSlotStyleAttr(kWrap, kOx, kOy);
    return imgUrl
      ? `<div class="smart-sig-kepsek-wrap wrap-${kWrap}" data-sig-role="kepsek" data-wrap-mode="${kWrap}" data-ox-cm="${kOx}" data-oy-cm="${kOy}"${kStyle}><img src="${escapeHtmlBasic(imgUrl)}" alt="TTD Digital Kepala Sekolah" class="smart-sig-kepsek-img" data-sig-role="kepsek" data-kepsek-cm="${imgCm}" style="width: ${imgCm}cm; max-height: ${imgMaxH}cm;" /></div>`
      : `<div class="smart-sig-kepsek-placeholder">[Belum Upload TTD Digital Kepsek di Profil]</div>`;
  }
  return '<div class="smart-sig-manual-space"><br><br><br></div>';
}

function buildAdminSlotHtml(sigSpec = {}, resolvedSchool = {}) {
  const imgCm = Math.max(1.8, Math.min(5.0, Number(sigSpec.adminSigWidthCm) || Number(sigSpec.sigImgWidthCm) || 3.1));
  const imgMaxH = Number((imgCm * 0.47).toFixed(2));
  const leftImg = sigSpec.useAdminSigImage !== false ? (sigSpec.leftSignatureImage || resolvedSchool?.adminFinanceSignatureImage || '') : '';
  const aWrap = normSigWrapMode(sigSpec.adminWrapMode);
  const aOx = Number(sigSpec.adminOffsetXCm) || 0;
  const aOy = Number(sigSpec.adminOffsetYCm) || 0;
  const aStyle = buildSigSlotStyleAttr(aWrap, aOx, aOy);
  return leftImg
    ? `<div class="smart-sig-admin-wrap wrap-${aWrap}" data-sig-role="admin" data-wrap-mode="${aWrap}" data-ox-cm="${aOx}" data-oy-cm="${aOy}"${aStyle}><img src="${escapeHtmlBasic(leftImg)}" alt="TTD Administrasi" class="smart-sig-admin-img" data-sig-role="admin" data-admin-cm="${imgCm}" style="width: ${imgCm}cm; max-height: ${imgMaxH}cm;" /></div>`
    : '<div class="smart-sig-manual-space"><br><br><br></div>';
}

const RIGHT_SIG_SLOT_RE = /(?:<div\b[^>]*class=(?:["'][^"']*\bsmart-sig-qr-wrap\b[^"']*["']|smart-sig-qr-wrap\b)[^>]*>(?:(?!<\/div>)[\s\S])*(?:<div\b[^>]*>[\s\S]*?<\/div>(?:(?!<\/div>)[\s\S])*)?<\/div>|<div\b[^>]*class=(?:["'][^"']*\bsmart-sig-(?:kepsek-wrap|kepsek-placeholder|manual-space)\b[^"']*["']|smart-sig-(?:kepsek-wrap|kepsek-placeholder|manual-space)\b)[^>]*>[\s\S]*?<\/div>)/i;
const LEFT_SIG_SLOT_RE = /<div\b[^>]*class=(?:["'][^"']*\bsmart-sig-(?:admin-wrap|manual-space)\b[^"']*["']|smart-sig-(?:admin-wrap|manual-space)\b)[^>]*>[\s\S]*?<\/div>/i;

function syncTdWidthStyle(openTag = '', pct = 38) {
  const existingStyle = extractAttrVal(openTag, 'style');
  const nextStyle = existingStyle
    ? (/\bwidth\s*:/i.test(existingStyle)
        ? existingStyle.replace(/\bwidth\s*:\s*[^;]+;?/i, `width: ${pct}%;`)
        : `width: ${pct}%; ${existingStyle}`)
    : `width: ${pct}%;`;
  return setTagStyleAttr(openTag, nextStyle);
}

function updateLeftCellTextsInPlace(tdBody = '', sigSpec = {}) {
  const slotMatch = tdBody.match(LEFT_SIG_SLOT_RE);
  if (!slotMatch) return tdBody;
  const slotIdx = slotMatch.index;
  let beforeSlot = tdBody.slice(0, slotIdx);
  const slotHtml = slotMatch[0];
  let afterSlot = tdBody.slice(slotIdx + slotHtml.length);

  if (sigSpec.leftLead) {
    const cleanLead = escapeHtmlBasic(sigSpec.leftLead);
    if (/<strong\b[^>]*>[\s\S]*?<\/strong>/i.test(beforeSlot)) {
      beforeSlot = beforeSlot.replace(/<strong\b[^>]*>[\s\S]*?<\/strong>/i, `<strong>${cleanLead}</strong>`);
    } else {
      beforeSlot = `<strong>${cleanLead}</strong><br>${beforeSlot}`;
    }
  }
  if (sigSpec.leftTitle) {
    const cleanTitle = escapeHtmlBasic(sigSpec.leftTitle);
    if (/<span\b[^>]*>[\s\S]*?<\/span>/i.test(beforeSlot)) {
      beforeSlot = beforeSlot.replace(/<span\b[^>]*>[\s\S]*?<\/span>/i, `<span>${cleanTitle}</span>`);
    }
  }
  if (sigSpec.leftName) {
    const cleanName = escapeHtmlBasic(sigSpec.leftName);
    if (/<strong>\s*<u>[\s\S]*?<\/u>\s*<\/strong>/i.test(afterSlot)) {
      afterSlot = afterSlot.replace(/<strong>\s*<u>[\s\S]*?<\/u>\s*<\/strong>/i, `<strong><u>${cleanName}</u></strong>`);
    } else if (/<u>[\s\S]*?<\/u>/i.test(afterSlot)) {
      afterSlot = afterSlot.replace(/<u>[\s\S]*?<\/u>/i, `<u>${cleanName}</u>`);
    } else {
      afterSlot = `<div><strong><u>${cleanName}</u></strong></div>${afterSlot}`;
    }
  }
  return `${beforeSlot}${slotHtml}${afterSlot}`;
}

function updateRightCellTextsInPlace(tdBody = '', sigSpec = {}) {
  const slotMatch = tdBody.match(RIGHT_SIG_SLOT_RE);
  if (!slotMatch) return tdBody;
  const slotIdx = slotMatch.index;
  let beforeSlot = tdBody.slice(0, slotIdx);
  const slotHtml = slotMatch[0];
  let afterSlot = tdBody.slice(slotIdx + slotHtml.length);

  if (sigSpec.title) {
    const cleanTitle = escapeHtmlBasic(sigSpec.title);
    const leading = (beforeSlot.match(/^(\s*(?:<br\s*\/?>\s*)*)/i) || ['', ''])[1];
    const trailing = (beforeSlot.match(/(\s*(?:<br\s*\/?>\s*)*)$/i) || ['', '<br>'])[1] || '<br>';
    const lines = beforeSlot.split(/<br\s*\/?>/i).filter(s => s.trim() !== '');
    if (lines.length >= 2) {
      beforeSlot = `${leading}${lines[0]}<br>${cleanTitle}${trailing}`;
    } else if (lines.length === 1) {
      beforeSlot = `${leading}${escapeHtmlBasic(`${sigSpec.city || 'Garut'}, ${sigSpec.date || ''}`)}<br>${cleanTitle}${trailing}`;
    }
  }
  if (sigSpec.name) {
    const cleanName = escapeHtmlBasic(sigSpec.name);
    if (/<strong>\s*<u>[\s\S]*?<\/u>\s*<\/strong>/i.test(afterSlot)) {
      afterSlot = afterSlot.replace(/<strong>\s*<u>[\s\S]*?<\/u>\s*<\/strong>/i, `<strong><u>${cleanName}</u></strong>`);
    } else if (/<u>[\s\S]*?<\/u>/i.test(afterSlot)) {
      afterSlot = afterSlot.replace(/<u>[\s\S]*?<\/u>/i, `<u>${cleanName}</u>`);
    }
  }
  return `${beforeSlot}${slotHtml}${afterSlot}`;
}

function mergeCanvasSignatureTableHtml(existingTableHtml = '', freshSigHtml = '', { preserveLayout = true, updateRightSigner = false, sigSpec = null, resolvedSchool = null } = {}) {
  if (!existingTableHtml || !freshSigHtml) return freshSigHtml;
  const oldOpen = existingTableHtml.match(/^<table\b[^>]*>/i)?.[0] || '';
  const oldTableStyle = extractAttrVal(oldOpen, 'style');

  const oldHasLeft = /smart-sig-left|data-sig-left/i.test(existingTableHtml);
  const wantLeft = Boolean(sigSpec?.showLeftAdminSig);
  const oldHasRight = /smart-sig-cell/i.test(existingTableHtml);
  const wantRight = sigSpec ? sigSpec.showRightKepsekSig !== false : true;

  // Bila layout kiri/kanan masih sama dan user sudah merapikan teks/spasi/posisi di Edit Kanvas Word,
  // pertahankan seluruh struktur, gaya, indentasi, dan posisi user — hanya perbarui gambar/ukuran/lebar/teks sel!
  if (preserveLayout && sigSpec && oldHasLeft === wantLeft && (!wantRight || oldHasRight)) {
    let out = existingTableHtml;
    const qrCm = Math.max(1.6, Math.min(3.8, Number(sigSpec.qrSizeCm) || 2.4));
    const adminCm = Math.max(1.8, Math.min(5.0, Number(sigSpec.adminSigWidthCm) || Number(sigSpec.sigImgWidthCm) || 3.1));
    const kepsekCm = Math.max(1.8, Math.min(5.0, Number(sigSpec.rightSigWidthCm) || Number(sigSpec.kepsekSigWidthCm) || Number(sigSpec.sigImgWidthCm) || 3.1));
    const gapPct = Math.max(0, Math.min(32, Number(sigSpec.sigGapPct) || 0));
    const leftPct = wantLeft ? Math.max(26, Math.min(50, Number(sigSpec.leftColPct) || 38)) : Math.max(42, Math.min(68, 42 + gapPct));
    const dualGapPct = (wantLeft && wantRight) ? Math.min(gapPct, Math.max(0, 72 - leftPct)) : 0;
    const rightPct = wantLeft ? Math.max(28, 100 - leftPct - dualGapPct) : Math.max(30, 100 - leftPct);

    const aWrap = normSigWrapMode(sigSpec.adminWrapMode);
    const aOx = Number(sigSpec.adminOffsetXCm) || 0;
    const aOy = Number(sigSpec.adminOffsetYCm) || 0;
    const kWrap = normSigWrapMode(sigSpec.kepsekWrapMode);
    const kOx = Number(sigSpec.kepsekOffsetXCm) || 0;
    const kOy = Number(sigSpec.kepsekOffsetYCm) || 0;
    const qWrap = normSigWrapMode(sigSpec.qrWrapMode);
    const qOx = Number(sigSpec.qrOffsetXCm) || 0;
    const qOy = Number(sigSpec.qrOffsetYCm) || 0;

    out = out.replace(/^<table\b[^>]*>/i, tag => {
      let updated = tag
        .replace(/\sdata-qr-cm=(["'])[\s\S]*?\1/i, '')
        .replace(/\sdata-sig-img-cm=(["'])[\s\S]*?\1/i, '')
        .replace(/\sdata-admin-cm=(["'])[\s\S]*?\1/i, '')
        .replace(/\sdata-kepsek-cm=(["'])[\s\S]*?\1/i, '')
        .replace(/\sdata-left-col-pct=(["'])[\s\S]*?\1/i, '')
        .replace(/\sdata-gap-pct=(["'])[\s\S]*?\1/i, '')
        .replace(/\sdata-(?:admin|kepsek|qr)-(?:wrap|ox|oy)=(["'])[\s\S]*?\1/gi, '');
      return updated.replace(
        />$/,
        ` data-left-col-pct="${leftPct}" data-gap-pct="${wantLeft ? dualGapPct : gapPct}" data-qr-cm="${qrCm}" data-admin-cm="${adminCm}" data-kepsek-cm="${kepsekCm}" data-admin-wrap="${aWrap}" data-admin-ox="${aOx}" data-admin-oy="${aOy}" data-kepsek-wrap="${kWrap}" data-kepsek-ox="${kOx}" data-kepsek-oy="${kOy}" data-qr-wrap="${qWrap}" data-qr-ox="${qOx}" data-qr-oy="${qOy}">`
      );
    });

    out = out.replace(/<td\b[^>]*class=(?:["'][^"']*\bsmart-sig-(?:left|spacer)\b[^"']*["'])[^>]*>/i, tdOpen => syncTdWidthStyle(tdOpen, leftPct));
    out = out.replace(/<td\b[^>]*class=(?:["'][^"']*\bsmart-sig-gap\b[^"']*["'])[^>]*>/i, tdOpen => syncTdWidthStyle(tdOpen, wantLeft ? dualGapPct : 0));

    if (wantRight) {
      const rightSlotHtml = buildSignatureBodySlotHtml(sigSpec, resolvedSchool);
      out = out.replace(/(<td\b[^>]*class=(?:["'][^"']*\bsmart-sig-cell\b[^"']*["']|smart-sig-cell\b)[^>]*>)([\s\S]*?)(<\/td>)/i, (_, tdOpen, tdBody, tdClose) => {
        const nextOpen = syncTdWidthStyle(tdOpen, rightPct);
        let nextBody = tdBody;
        if (RIGHT_SIG_SLOT_RE.test(nextBody)) {
          nextBody = nextBody.replace(RIGHT_SIG_SLOT_RE, rightSlotHtml);
        } else if (/(?:<br\s*\/?>\s*){2,}/i.test(nextBody)) {
          nextBody = nextBody.replace(/(?:<br\s*\/?>\s*){2,}/i, rightSlotHtml);
        } else {
          nextBody = `${nextBody}${rightSlotHtml}`;
        }
        if (updateRightSigner) {
          nextBody = updateRightCellTextsInPlace(nextBody, sigSpec);
        }
        return `${nextOpen}${nextBody}${tdClose}`;
      });
    }

    if (wantLeft) {
      const adminSlotHtml = buildAdminSlotHtml(sigSpec, resolvedSchool);
      out = out.replace(/(<td\b[^>]*class=(?:["'][^"']*\bsmart-sig-left\b[^"']*["']|smart-sig-left\b)[^>]*>)([\s\S]*?)(<\/td>)/i, (_, tdOpen, tdBody, tdClose) => {
        const nextOpen = syncTdWidthStyle(tdOpen, leftPct);
        let nextBody = tdBody;
        if (LEFT_SIG_SLOT_RE.test(nextBody)) {
          nextBody = nextBody.replace(LEFT_SIG_SLOT_RE, adminSlotHtml);
        } else if (/(?:<br\s*\/?>\s*){2,}/i.test(nextBody)) {
          nextBody = nextBody.replace(/(?:<br\s*\/?>\s*){2,}/i, adminSlotHtml);
        }
        nextBody = updateLeftCellTextsInPlace(nextBody, sigSpec);
        return `${nextOpen}${nextBody}${tdClose}`;
      });
    }
    return out;
  }

  let merged = freshSigHtml;
  if (oldTableStyle) {
    merged = merged.replace(/^<table\b[^>]*>/i, tag => setTagStyleAttr(tag, oldTableStyle));
  }
  return merged;
}

function replaceOrInjectSignatureInCanvasHtml(html = '', sigHtml = '', { allowAppendIfMissing = false, preserveLayout = true, updateRightSigner = false, sigSpec = null, resolvedSchool = null } = {}) {
  const src = String(html ?? '');
  const match = src.match(SIGNATURE_TABLE_BLOCK_RE);
  if (match) {
    const finalSig = sigHtml ? mergeCanvasSignatureTableHtml(match[0], sigHtml, { preserveLayout, updateRightSigner, sigSpec, resolvedSchool }) : '';
    return { html: src.replace(SIGNATURE_TABLE_BLOCK_RE, finalSig), replaced: true };
  }
  if (allowAppendIfMissing && sigHtml) {
    return { html: `${src}\n${sigHtml}`, replaced: true };
  }
  return { html: src, replaced: false };
}

/**
 * Menghapus seluruh elemen QR Code (inline, blok tanda tangan, maupun slot QR) dari HTML
 * ketika dokumen/batch BELUM disahkan secara resmi.
 */
export function stripUnauthorizedQrFromHtml(html = '') {
  let out = String(html || '');
  if (!out) return out;
  out = out.replace(
    /<div\b[^>]*class=(?:["'][^"']*\bsmart-sig-qr-wrap\b[^"']*["']|smart-sig-qr-wrap\b)[^>]*>(?:(?!<\/div>)[\s\S])*(?:<div\b[^>]*>[\s\S]*?<\/div>(?:(?!<\/div>)[\s\S])*)?<\/div>/gi,
    '<div class="smart-sig-manual-space"><br><br><br></div>'
  );
  out = out.replace(
    /<div\b[^>]*class=(?:["'][^"']*\bfloating-qr-box\b[^"']*["'])[^>]*>[\s\S]*?<\/div>/gi,
    ''
  );
  out = out.replace(
    /<img\b[^>]*(?:class=["'][^"']*\bsmart-sig-qr-img\b[^"']*["']|data-sig-role=["']qr["']|alt=["'][^"']*Barcode\s*QR[^"']*["'])[^>]*\/?>/gi,
    ''
  );
  out = out.replace(
    /<p\b[^>]*data-qr-slot=["']?true["']?[^>]*>[\s\S]*?<\/p>/gi,
    ''
  );
  return out;
}

/**
 * Menyinkronkan blok TTD & preview Barcode/TTD langsung ke halaman kanvas editable Word Pro Mail Merge,
 * supaya TTD Admin Kiri, QR/TTD Kepsek Kanan, posisi & ukurannya dapat langsung diatur di Edit Kanvas Word.
 */
export function syncSignatureInCanvasPages(pages = [], template = {}, resolvedSchool = {}, {
  renderSignatureTableHtmlFn = null,
  formattedDate = '{{Tanggal_Surat}}',
  previewQrDataUrl = '',
  preserveLayout = true,
  updateRightSigner = false,
  allowAppend = true
} = {}) {
  if (!Array.isArray(pages) || pages.length === 0 || typeof renderSignatureTableHtmlFn !== 'function') {
    return Array.isArray(pages) ? pages : [];
  }
  const sigCfg = normalizeSignatureConfig(template?.signatureConfig);
  const fakeVerification = (sigCfg.showRightKepsekSig && sigCfg.rightQrMode === 'qr' && previewQrDataUrl)
    ? { qrDataUrl: previewQrDataUrl, qrCaption: 'Disahkan secara elektronik' }
    : null;
  const sigSpec = buildRecipientSignatureSpec(template, resolvedSchool, formattedDate, fakeVerification);
  const hasSigTableInAnyPage = pages.some(p => SIGNATURE_TABLE_OPEN_RE.test(p?.html || ''));
  const sigHtml = (!sigCfg.showLeftAdminSig && !sigCfg.showRightKepsekSig)
    ? ''
    : renderSignatureTableHtmlFn(sigSpec, resolvedSchool);

  return pages.map((p, idx) => {
    let html = String(p?.html || '<p><br></p>');
    if (!fakeVerification) {
      html = stripUnauthorizedQrFromHtml(html);
    }
    const hasHere = SIGNATURE_TABLE_OPEN_RE.test(html);
    const isLast = idx === pages.length - 1;
    if (!hasHere && !(allowAppend && isLast && !hasSigTableInAnyPage && (sigCfg.showLeftAdminSig || sigCfg.showRightKepsekSig))) {
      return { ...p, html };
    }
    const { html: nextHtml } = replaceOrInjectSignatureInCanvasHtml(html, sigHtml, {
      allowAppendIfMissing: allowAppend && isLast && !hasSigTableInAnyPage,
      preserveLayout,
      updateRightSigner,
      sigSpec,
      resolvedSchool
    });
    return { ...p, html: fakeVerification ? nextHtml : stripUnauthorizedQrFromHtml(nextHtml) };
  });
}

export function renderHtmlTemplateForRecipient(template = {}, unitObj = {}, rowIndex = 0, options = {}) {
  const {
    schoolProfile = {},
    kopGallery = [],
    fallbackUnitId = 'smk',
    startSequence = 1,
    letterDateText = '',
    dateObj = new Date(),
    renderTableBlockHtmlFn = null,
    renderSignatureTableHtmlFn = null,
    verificationEntry = null
  } = options;

  const d = dateObj instanceof Date && !Number.isNaN(dateObj.getTime()) ? dateObj : new Date();
  const formattedDate = letterDateText || d.toLocaleDateString('id-ID', {
    day: 'numeric',
    month: 'long',
    year: 'numeric'
  });

  const targetUnitId = resolveUnitForRecipient(unitObj, template, fallbackUnitId);
  const resolvedSchool = resolveSchoolProfileForUnit(targetUnitId, schoolProfile, kopGallery);
  const sourceUnit = template.sourceUnitId ? normalizeUnitId(template.sourceUnitId) : null;
  const isForcedUnit = template.unitMode === 'smp' || template.unitMode === 'smk';
  if (template.sourceKopImage && (!sourceUnit || sourceUnit === targetUnitId) && !isForcedUnit) {
    resolvedSchool.kopImage = template.sourceKopImage;
  } else if (template.sourceKopImage && sourceUnit && sourceUnit === targetUnitId) {
    resolvedSchool.kopImage = template.sourceKopImage;
  }

  const schoolCode = getSchoolCodeFromProfile(resolvedSchool, targetUnitId);
  const typeCode = String(
    template.kodeJenisSurat || detectLetterTypeCode(`${template.letterTitle || ''} ${template.halTemplate || ''}`)
  ).toUpperCase();

  const seqNum = Math.max(1, (Number(startSequence) || 1) + Number(rowIndex || 0));
  const nomorSurat = buildOrderedNomorSurat({
    typeCode,
    sequenceNumber: seqNum,
    schoolCode,
    date: d,
    numberingPattern: resolvedSchool.numberingPattern || '',
    numberingPatternCustomized: Boolean(resolvedSchool.numberingPatternCustomized)
  });

  const systemVars = buildRecipientSystemVars(template, unitObj, {
    nomorSurat,
    seqNum,
    formattedDate,
    resolvedSchool,
    targetUnitId
  });

  const primaryRow = unitObj?.primaryRow || {};
  const dynamicTableBlock = buildDynamicTableBlock(template, unitObj, systemVars);
  const shouldAdaptUnitText = Boolean((sourceUnit && targetUnitId !== sourceUnit) || isForcedUnit || (template.unitMode === 'auto' && targetUnitId === 'smp'));
  const masterPages = Array.isArray(template.masterPages) ? template.masterPages : [];

  const preliminaryPages = masterPages.map((p, pIdx) => {
    let html = String(p?.html || '<p><br></p>');
    html = replaceDynamicTableMarkerInHtml(html, dynamicTableBlock, renderTableBlockHtmlFn);
    if (template.hideZeroTableRows !== false) {
      html = stripZeroPlaceholderTableRows(html, primaryRow, systemVars);
    }
    html = renderTemplateText(html, primaryRow, systemVars, { htmlEscape: true });
    if (shouldAdaptUnitText) {
      const sigMasks = [];
      html = html.replace(new RegExp(SIGNATURE_TABLE_BLOCK_RE.source, 'gi'), (m) => {
        const tok = `__MM_SIG_PROTECT_${sigMasks.length}__`;
        sigMasks.push({ tok, m });
        return tok;
      });
      // Lindungi nomorSurat yang baru dibentuk dari pola Pengaturan agar adaptTextForSchoolUnit tidak menimpa awalan kustom (mis. 421.3 -> 421.2)
      const nomorProtectToken = nomorSurat ? '__MM_NOMOR_CUSTOM_PROTECT__' : '';
      if (nomorProtectToken) {
        html = html.split(nomorSurat).join(nomorProtectToken);
      }
      html = html.replace(/>([^<]+)</g, (_, txt) => `>${adaptTextForSchoolUnit(txt, targetUnitId)}<`);
      if (nomorProtectToken) {
        html = html.split(nomorProtectToken).join(nomorSurat);
      }
      for (const { tok, m } of sigMasks) {
        html = html.split(tok).join(m);
      }
      if (resolvedSchool.kopImage) {
        html = html.replace(
          /(<img\b[^>]*class=["'][^"']*sheet-kop-image[^"']*["'][^>]*\bsrc=["'])([^"']+)(["'])/i,
          `$1${resolvedSchool.kopImage}$3`
        );
      }
    }
    if (pIdx === 0 && template.autoSyncNomor !== false) {
      html = syncNomorInCanvasHtml(html, nomorSurat);
    }
    return {
      id: p?.id || `mm-merged-p-${rowIndex + 1}-${pIdx + 1}`,
      html,
      isManualBreak: Boolean(p?.isManualBreak)
    };
  });

  const sigCfg = normalizeSignatureConfig(template.signatureConfig);
  const allowAutoQr = !options.requireExplicitVerification;
  const effectiveVerification = (sigCfg.rightQrMode === 'qr' && sigCfg.showRightKepsekSig)
    ? (verificationEntry || (allowAutoQr
      ? buildRecipientVerificationEntry(template, unitObj, rowIndex, {
          schoolProfile,
          kopGallery,
          fallbackUnitId,
          startSequence,
          letterDateText: formattedDate,
          dateObj: d,
          renderedPages: preliminaryPages
        })
      : null))
    : null;

  const sigSpec = buildRecipientSignatureSpec(template, resolvedSchool, formattedDate, effectiveVerification);
  const hasSigTableInAnyPage = preliminaryPages.some(p => SIGNATURE_TABLE_OPEN_RE.test(p.html));
  const needsSignatureRewrite = sigCfg.showLeftAdminSig
    || !sigCfg.showRightKepsekSig
    || sigCfg.rightQrMode === 'qr'
    || sigCfg.rightQrMode === 'digital'
    || hasSigTableInAnyPage
    || (sourceUnit && targetUnitId !== sourceUnit);

  const renderedPages = preliminaryPages.map((p, pIdx) => {
    const mustStripQr = Boolean(options.requireExplicitVerification && !effectiveVerification?.qrDataUrl);
    if (!needsSignatureRewrite || typeof renderSignatureTableHtmlFn !== 'function') {
      return mustStripQr ? { ...p, html: stripUnauthorizedQrFromHtml(p.html) } : p;
    }
    const isLastPage = pIdx === preliminaryPages.length - 1;
    const sigHtml = (!sigCfg.showLeftAdminSig && !sigCfg.showRightKepsekSig)
      ? ''
      : renderSignatureTableHtmlFn(sigSpec, resolvedSchool);
    const { html: nextHtml } = replaceOrInjectSignatureInCanvasHtml(p.html, sigHtml, {
      allowAppendIfMissing: isLastPage && !hasSigTableInAnyPage && (sigCfg.showLeftAdminSig || sigCfg.rightQrMode === 'qr' || sigCfg.rightQrMode === 'digital'),
      preserveLayout: true,
      updateRightSigner: shouldAdaptUnitText,
      sigSpec,
      resolvedSchool
    });
    return { ...p, html: mustStripQr ? stripUnauthorizedQrFromHtml(nextHtml) : nextHtml };
  });

  const recipientName = template.recipientField
    ? resolveRowValue(primaryRow, template.recipientField)
    : (unitObj.key || `Penerima ${rowIndex + 1}`);
  const pageSetup = normalizeTemplatePageSetup(template.pageSetup, { paperSize: template.paperSize || 'a4' });
  const titleText = renderTemplateText(
    extractPlainTitleFromHtml(renderedPages[0]?.html) || template.letterTitle || 'SURAT KHUSUS',
    primaryRow,
    systemVars
  ).trim();

  return {
    pages: renderedPages,
    targetUnitId,
    resolvedSchool,
    nomorSurat,
    formattedDate,
    recipientName: recipientName || '-',
    titleText,
    pageSetup,
    verificationEntry: effectiveVerification
  };
}

export function buildRecipientDocModel(template = {}, unitObj = {}, rowIndex = 0, options = {}) {
  const {
    schoolProfile = {},
    kopGallery = [],
    fallbackUnitId = 'smk',
    startSequence = 1,
    letterDateText = '',
    dateObj = new Date(),
    buildDocModelFromPages = null,
    renderTableBlockHtmlFn = null,
    renderSignatureTableHtmlFn = null,
    verificationEntry = null
  } = options;

  const pageSetup = normalizeTemplatePageSetup(template.pageSetup, { paperSize: template.paperSize || 'a4' });
  const sigCfg = normalizeSignatureConfig(template.signatureConfig);

  if (template.masterMode === 'canvas_html' && Array.isArray(template.masterPages) && template.masterPages.length > 0 && typeof buildDocModelFromPages === 'function') {
    const merged = renderHtmlTemplateForRecipient(template, unitObj, rowIndex, {
      schoolProfile,
      kopGallery,
      fallbackUnitId,
      startSequence,
      letterDateText,
      dateObj,
      renderTableBlockHtmlFn,
      renderSignatureTableHtmlFn,
      requireExplicitVerification: Boolean(options.requireExplicitVerification),
      verificationEntry
    });
    const docModel = buildDocModelFromPages({
      pages: merged.pages,
      schoolProfile: merged.resolvedSchool,
      letterOptions: pageSetup,
      meta: {
        title: `${merged.titleText} - ${merged.recipientName}`,
        nomorSurat: merged.nomorSurat
      }
    });
    if (merged.resolvedSchool?.kopImage && Array.isArray(docModel.blocks)) {
      const kopBlk = docModel.blocks.find(b => b?.type === 'letterKop');
      if (kopBlk) {
        kopBlk.image = merged.resolvedSchool.kopImage;
        kopBlk.school = merged.resolvedSchool;
      }
    }
    docModel.profile = pageSetup.paperSize === 'f4' ? 'suratDinasF4' : 'suratDinas';
    docModel.targetUnitId = merged.targetUnitId;
    docModel.paperSize = pageSetup.paperSize;
    docModel.orientation = pageSetup.orientation;
    docModel.customMargins = pageSetup.margins;
    docModel.fontFamily = pageSetup.fontFamily;
    docModel.fontSize = pageSetup.fontSize;
    docModel.lineSpacing = pageSetup.lineSpacing;
    docModel.pageSetup = pageSetup;
    docModel.letterData = {
      ...(docModel.letterData || {}),
      templateId: `mail_merge_${template.id || 'canvas'}`,
      schoolProfile: merged.resolvedSchool,
      kopImage: merged.resolvedSchool?.kopImage || docModel.letterData?.kopImage || '',
      options: pageSetup,
      formData: {
        ...(docModel.letterData?.formData || {}),
        nomorSurat: merged.nomorSurat,
        tanggalSurat: merged.formattedDate,
        perihal: merged.titleText,
        recipientName: merged.recipientName
      }
    };
    return docModel;
  }

  const d = dateObj instanceof Date && !Number.isNaN(dateObj.getTime()) ? dateObj : new Date();
  const formattedDate = letterDateText || d.toLocaleDateString('id-ID', {
    day: 'numeric',
    month: 'long',
    year: 'numeric'
  });

  const targetUnitId = resolveUnitForRecipient(unitObj, template, fallbackUnitId);
  const resolvedSchool = resolveSchoolProfileForUnit(targetUnitId, schoolProfile, kopGallery);
  const schoolCode = getSchoolCodeFromProfile(resolvedSchool, targetUnitId);
  const typeCode = String(
    template.kodeJenisSurat || detectLetterTypeCode(`${template.letterTitle || ''} ${template.halTemplate || ''}`)
  ).toUpperCase();

  const seqNum = Math.max(1, (Number(startSequence) || 1) + Number(rowIndex || 0));
  const nomorSurat = buildOrderedNomorSurat({
    typeCode,
    sequenceNumber: seqNum,
    schoolCode,
    date: d,
    numberingPattern: resolvedSchool.numberingPattern || '',
    numberingPatternCustomized: Boolean(resolvedSchool.numberingPatternCustomized)
  });

  const systemVars = buildRecipientSystemVars(template, unitObj, {
    nomorSurat,
    seqNum,
    formattedDate,
    resolvedSchool,
    targetUnitId
  });

  const primaryRow = unitObj?.primaryRow || {};
  const shouldAdaptStructuredText = template.unitMode === 'smp' || template.unitMode === 'smk' || (template.unitMode === 'auto' && targetUnitId === 'smp');
  const adaptMaybe = (txt) => (shouldAdaptStructuredText ? adaptTextForSchoolUnit(String(txt || ''), targetUnitId) : String(txt || ''));
  const titleText = adaptMaybe(renderTemplateText(template.letterTitle || 'SURAT PEMBERITAHUAN', primaryRow, systemVars).trim());
  const halText = adaptMaybe(renderTemplateText(template.halTemplate || titleText, primaryRow, systemVars).trim());
  const tujuanRaw = adaptMaybe(renderTemplateText(template.tujuanTemplate || 'Yth. Bapak/Ibu\nDi Tempat', primaryRow, systemVars));
  const tujuanLines = tujuanRaw.split(/\r?\n/).map(l => l.trim()).filter(Boolean);

  const metaRecipient = template.useMetaRecipient === false
    ? null
    : {
        metaRows: [
          { label: 'Sifat', value: template.sifat || 'Penting' },
          ...(template.lampiran && template.lampiran !== '-' ? [{ label: 'Lampiran', value: adaptMaybe(renderTemplateText(template.lampiran, primaryRow, systemVars)) }] : []),
          { label: 'Perihal', value: halText }
        ],
        recipientLines: tujuanLines.length > 0 ? tujuanLines : ['Yth. Bapak/Ibu', 'Di Tempat']
      };

  const blocks = [
    {
      type: 'letterKop',
      school: resolvedSchool,
      ...(resolvedSchool?.kopImage ? { image: resolvedSchool.kopImage } : {})
    },
    {
      type: 'letterTitle',
      title: titleText,
      nomor: `Nomor: ${nomorSurat}`,
      ...(metaRecipient ? { metaRecipient } : {})
    }
  ];

  const openingLines = adaptMaybe(renderTemplateText(template.openingText || '', primaryRow, systemVars))
    .split(/\r?\n/)
    .map(l => l.trim())
    .filter(Boolean);

  openingLines.forEach((line) => {
    blocks.push({
      type: 'paragraph',
      style: 'letterBody',
      alignment: 'both',
      runs: [{ text: line }]
    });
  });

  const tableBlock = buildDynamicTableBlock(template, unitObj, systemVars);
  if (tableBlock) {
    blocks.push(tableBlock);
  }

  const closingLines = adaptMaybe(renderTemplateText(template.closingText || '', primaryRow, systemVars))
    .split(/\r?\n/)
    .map(l => l.trim())
    .filter(Boolean);

  closingLines.forEach((line) => {
    blocks.push({
      type: 'paragraph',
      style: 'letterBody',
      alignment: 'both',
      runs: [{ text: line }]
    });
  });

  const allowAutoQr = !options.requireExplicitVerification;
  const effectiveVerification = (sigCfg.showRightKepsekSig && sigCfg.rightQrMode === 'qr')
    ? (verificationEntry || (allowAutoQr
      ? buildRecipientVerificationEntry(template, unitObj, rowIndex, {
          schoolProfile,
          kopGallery,
          fallbackUnitId,
          startSequence,
          letterDateText: formattedDate,
          dateObj: d
        })
      : null))
    : null;
  const sigSpec = buildRecipientSignatureSpec(template, resolvedSchool, formattedDate, effectiveVerification);
  if (sigSpec.showLeftAdminSig || sigSpec.showRightKepsekSig) {
    blocks.push(sigSpec);
  }

  const recipientName = template.recipientField
    ? resolveRowValue(primaryRow, template.recipientField)
    : (unitObj.key || `Penerima ${rowIndex + 1}`);

  return {
    profile: pageSetup.paperSize === 'f4' ? 'suratDinasF4' : 'suratDinas',
    targetUnitId,
    paperSize: pageSetup.paperSize,
    orientation: pageSetup.orientation,
    customMargins: pageSetup.margins,
    fontFamily: pageSetup.fontFamily,
    fontSize: pageSetup.fontSize,
    lineSpacing: pageSetup.lineSpacing,
    pageSetup,
    meta: {
      title: `${titleText} - ${recipientName || `#${rowIndex + 1}`}`
    },
    letterData: {
      templateId: `mail_merge_${template.id || 'custom'}`,
      schoolProfile: resolvedSchool,
      kopImage: resolvedSchool?.kopImage || '',
      options: pageSetup,
      formData: {
        nomorSurat,
        tanggalSurat: formattedDate,
        perihal: halText,
        recipientName: recipientName || '-'
      }
    },
    blocks
  };
}

export function buildCombinedMailMergeDocModel(template = {}, recipientUnits = [], options = {}) {
  const units = Array.isArray(recipientUnits) ? recipientUnits : [];
  if (units.length === 0) {
    throw new Error('Tidak ada baris data penerima aktif yang dipilih untuk digabungkan.');
  }

  const allBlocks = [];
  let firstDoc = null;

  units.forEach((unitObj, idx) => {
    const unitOpts = {
      ...options,
      ...(options.verificationEntries ? { verificationEntry: options.verificationEntries[idx] || null } : {})
    };
    const doc = buildRecipientDocModel(template, unitObj, idx, unitOpts);
    if (idx === 0) firstDoc = doc;
    if (idx > 0) {
      allBlocks.push({ type: 'pageBreak' });
    }
    allBlocks.push(...(doc.blocks || []));
  });

  const pageSetup = firstDoc?.pageSetup || normalizeTemplatePageSetup(template.pageSetup, { paperSize: template.paperSize || 'a4' });

  return {
    profile: firstDoc?.profile || (pageSetup.paperSize === 'f4' ? 'suratDinasF4' : 'suratDinas'),
    targetUnitId: firstDoc?.targetUnitId || options.fallbackUnitId || 'smk',
    paperSize: pageSetup.paperSize,
    orientation: pageSetup.orientation,
    customMargins: pageSetup.margins,
    fontFamily: pageSetup.fontFamily,
    fontSize: pageSetup.fontSize,
    lineSpacing: pageSetup.lineSpacing,
    pageSetup,
    meta: {
      title: `${template.letterTitle || 'Mail Merge'} (${units.length} Surat)`
    },
    letterData: firstDoc?.letterData || {},
    blocks: allBlocks
  };
}

function escapeXmlSimple(str = '') {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

export async function buildSampleXlsxBytes(rows = SAMPLE_TAGIHAN_ROWS, outputType = 'uint8array') {
  const list = Array.isArray(rows) && rows.length > 0 ? rows : SAMPLE_TAGIHAN_ROWS;
  const headers = Object.keys(list[0]).filter(k => !k.startsWith('_'));

  const buildRowXml = (values, rNum) => {
    const cellsXml = values.map((val, cIdx) => {
      const ref = `${indexToColLetters(cIdx)}${rNum}`;
      const isPureNum = typeof val === 'number' || (rNum > 1 && /^\d+$/.test(String(val || '').trim()) && !/^(NIS|NISN)/i.test(headers[cIdx] || ''));
      if (isPureNum) {
        return `<c r="${ref}"><v>${escapeXmlSimple(String(val))}</v></c>`;
      }
      return `<c r="${ref}" t="inlineStr"><is><t>${escapeXmlSimple(String(val ?? ''))}</t></is></c>`;
    }).join('');
    return `<row r="${rNum}">${cellsXml}</row>`;
  };

  const sheetRowsXml = [
    buildRowXml(headers, 1),
    ...list.map((row, i) => buildRowXml(headers.map(h => row[h] ?? ''), i + 2))
  ].join('');

  const files = {
    '[Content_Types].xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>`,
    '_rels/.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
    'xl/_rels/workbook.xml.rels': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`,
    'xl/workbook.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Tagihan_Keuangan" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>`,
    'xl/worksheets/sheet1.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/package/2006/main">
  <sheetData>${sheetRowsXml}</sheetData>
</worksheet>`
  };

  return createZipPackage(files, outputType);
}

/**
 * Menggabungkan & menormalisasi hasil analisa AI ke konfigurasi template Mail Merge
 * dengan skema tabel fleksibel (breakdown_rows | columns_grid | identity_kv | none).
 */
export function normalizeAiMailMergeResult(rawAi = {}, headers = [], fallbackTemplate = null) {
  const base = cloneMailMergeTemplate(fallbackTemplate || MAIL_MERGE_PRESETS.tagihan_keuangan);
  if (!rawAi || typeof rawAi !== 'object') return { template: base, analysisNote: '' };

  const findMatchedHeader = (candidate) => {
    const raw = String(candidate || '').trim();
    if (!raw) return '';
    if (headers.includes(raw)) return raw;
    const norm = normalizeFieldLookupKey(raw);
    return headers.find(h => normalizeFieldLookupKey(h) === norm) || raw;
  };

  const validModes = ['breakdown_rows', 'columns_grid', 'identity_kv', 'none'];
  const aiTbl = rawAi.tableConfig && typeof rawAi.tableConfig === 'object' ? rawAi.tableConfig : {};
  const resolvedMode = validModes.includes(aiTbl.mode) ? aiTbl.mode : (base.tableConfig?.mode || 'breakdown_rows');
  const resolvedBorder = ['grid', 'sppd', 'none'].includes(aiTbl.borderStyle)
    ? aiTbl.borderStyle
    : (resolvedMode === 'identity_kv' ? 'none' : 'grid');

  const breakdownItems = Array.isArray(aiTbl.breakdownItems) && aiTbl.breakdownItems.length > 0
    ? aiTbl.breakdownItems
        .filter(it => it && (it.label || it.field || it.valueTemplate))
        .map(it => ({
          label: String(it.label || it.field || 'Item').trim(),
          field: findMatchedHeader(it.field || ''),
          valueTemplate: String(it.valueTemplate || '').trim(),
          format: ['currency', 'number', 'text'].includes(it.format) ? it.format : 'text',
          note: String(it.note ?? '').trim()
        }))
    : (base.tableConfig?.breakdownItems || []);

  const columns = Array.isArray(aiTbl.columns) && aiTbl.columns.length > 0
    ? aiTbl.columns
        .filter(c => c && (c.header || c.field || c.valueTemplate))
        .map(c => {
          const matchedField = findMatchedHeader(c.field || '');
          const fmt = ['currency', 'number', 'text'].includes(c.format) ? c.format : 'text';
          return {
            header: String(c.header || matchedField || 'Kolom').trim(),
            field: matchedField,
            valueTemplate: String(c.valueTemplate || (matchedField ? `{{${matchedField}}}` : '')).trim(),
            format: fmt,
            align: ['left', 'center', 'right'].includes(c.align) ? c.align : (fmt === 'currency' || fmt === 'number' ? 'right' : 'left')
          };
        })
    : (base.tableConfig?.columns || []);

  const identityRows = Array.isArray(aiTbl.identityRows) && aiTbl.identityRows.length > 0
    ? aiTbl.identityRows
        .filter(r => r && (r.label || r.valueTemplate))
        .map(r => ({
          label: String(r.label || 'Keterangan').trim(),
          valueTemplate: String(r.valueTemplate || '-').trim(),
          format: ['currency', 'number', 'text'].includes(r.format) ? r.format : 'text'
        }))
    : (base.tableConfig?.identityRows || []);

  const nextTemplate = {
    ...base,
    id: String(rawAi.presetId || base.id || 'ai_custom'),
    name: String(rawAi.templateName || base.name || 'Surat Khusus AI').trim(),
    letterTitle: String(rawAi.letterTitle || base.letterTitle || 'SURAT PEMBERITAHUAN').trim().toUpperCase(),
    kodeJenisSurat: String(rawAi.kodeJenisSurat || base.kodeJenisSurat || 'PBR').trim().toUpperCase(),
    useMetaRecipient: rawAi.useMetaRecipient !== undefined ? Boolean(rawAi.useMetaRecipient) : base.useMetaRecipient !== false,
    sifat: String(rawAi.sifat || base.sifat || 'Penting').trim(),
    lampiran: String(rawAi.lampiran || base.lampiran || '-').trim(),
    halTemplate: String(rawAi.halTemplate || base.halTemplate || '').trim(),
    tujuanTemplate: String(rawAi.tujuanTemplate || base.tujuanTemplate || '').trim(),
    openingText: String(rawAi.openingText || base.openingText || '').trim(),
    closingText: String(rawAi.closingText || base.closingText || '').trim(),
    recipientField: findMatchedHeader(rawAi.recipientField || base.recipientField || headers[0] || ''),
    groupByField: findMatchedHeader(rawAi.groupByField ?? base.groupByField ?? ''),
    unitMode: ['auto', 'smk', 'smp'].includes(String(rawAi.unitMode || '').toLowerCase())
      ? String(rawAi.unitMode).toLowerCase()
      : (base.unitMode || 'auto'),
    signerRole: rawAi.signerRole === 'tata_usaha' ? 'tata_usaha' : (base.signerRole || 'kepala_sekolah'),
    tableConfig: {
      ...base.tableConfig,
      mode: resolvedMode,
      sourceMode: aiTbl.sourceMode === 'grouped_rows' || Boolean(rawAi.groupByField) ? 'grouped_rows' : 'columns',
      borderStyle: resolvedBorder,
      headerRow: aiTbl.headerRow !== undefined ? Boolean(aiTbl.headerRow) : resolvedMode !== 'identity_kv',
      colNoHeader: String(aiTbl.colNoHeader || base.tableConfig?.colNoHeader || 'No').trim(),
      colLabelHeader: String(aiTbl.colLabelHeader || base.tableConfig?.colLabelHeader || 'Uraian').trim(),
      colValueHeader: String(aiTbl.colValueHeader || base.tableConfig?.colValueHeader || 'Nominal / Nilai').trim(),
      colNoteHeader: String(aiTbl.colNoteHeader || base.tableConfig?.colNoteHeader || 'Keterangan').trim(),
      showNoCol: aiTbl.showNoCol !== undefined ? Boolean(aiTbl.showNoCol) : (base.tableConfig?.showNoCol !== false),
      showNoteCol: aiTbl.showNoteCol !== undefined ? Boolean(aiTbl.showNoteCol) : Boolean(base.tableConfig?.showNoteCol),
      skipZeroOrEmpty: aiTbl.skipZeroOrEmpty !== undefined ? Boolean(aiTbl.skipZeroOrEmpty) : (base.tableConfig?.skipZeroOrEmpty !== false),
      showTotalRow: aiTbl.showTotalRow !== undefined ? Boolean(aiTbl.showTotalRow) : Boolean(base.tableConfig?.showTotalRow),
      totalLabel: String(aiTbl.totalLabel || base.tableConfig?.totalLabel || 'JUMLAH TOTAL').trim(),
      totalField: findMatchedHeader(aiTbl.totalField ?? base.tableConfig?.totalField ?? ''),
      breakdownItems,
      columns,
      identityRows
    }
  };

  return {
    template: nextTemplate,
    analysisNote: String(rawAi.analysisNote || '').trim()
  };
}

const IDENTITY_LABEL_RE = /\b(nama|siswa|peserta|murid|nis|nisn|kelas|rombel|jurusan|unit|jenjang|ttl|tempat|tanggal\s*lahir|alamat|orang\s*tua|wali|ayah|ibu|telepon|hp|wa|email|jabatan|nip|nuptk|periode|bulan|tahun\s*ajaran|semester)\b/i;
const CURRENCY_HINT_RE = /\b(spp|dsp|uang|biaya|total|tagihan|nominal|gedung|bayar|pkl|prakerin|seragam|map|raport|rapor|jumlah|uts|pts|uas|pas|pat|ujian|daftar\s*ulang|buku|lks|kegiatan|ekskul|kas|infak|infaq|tunggakan|sisa|cicilan|angsuran|rp|rupiah|harga|tarif|iuran)\b/i;

const HEADER_SYNONYMS = [
  ['nama', 'nama_siswa', 'nama siswa', 'peserta didik', 'murid', 'siswa', 'penerima', 'nama lengkap'],
  ['wali', 'orang tua', 'orang_tua', 'ortu', 'nama wali', 'nama_wali', 'ayah', 'ibu', 'nama orang tua'],
  ['kelas', 'rombel', 'tingkat', 'kelas_jurusan', 'kelas jurusan'],
  ['jurusan', 'kompetensi', 'prodi', 'program keahlian'],
  ['nis', 'no induk', 'nomor induk'],
  ['nisn'],
  ['spp', 'iuran bulanan', 'uang sekolah', 'biaya spp'],
  ['dsp', 'gedung', 'uang gedung', 'uang bangunan', 'uang pangkal', 'pembangunan', 'sumbangan gedung'],
  ['seragam', 'baju', 'atribut'],
  ['pkl', 'prakerin', 'magang', 'praktik kerja'],
  ['ujian', 'uts', 'pts', 'uas', 'pas', 'pat', 'asesmen', 'sumatif'],
  ['buku', 'lks', 'modul', 'raport', 'rapor', 'map'],
  ['daftar ulang', 'herregistrasi', 'registrasi'],
  ['total', 'jumlah', 'jumlah total', 'total tagihan', 'grand total', 'keseluruhan'],
  ['keterangan', 'catatan', 'status', 'ket'],
  ['bulan', 'periode', 'bulan tagihan', 'bulan_tagihan'],
  ['unit', 'jenjang', 'sekolah', 'unit sekolah'],
  ['alamat', 'domisili', 'tempat tinggal'],
  ['ttl', 'tempat tanggal lahir', 'tanggal lahir']
];

function normalizeMatchTokens(str = '') {
  const stopWords = new Set(['biaya', 'uang', 'pembayaran', 'tagihan', 'siswa', 'sekolah']);
  const allTokens = String(str || '')
    .toLowerCase()
    .replace(/\{\{[^}]+\}\}/g, ' ')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim()
    .split(/\s+/)
    .filter(Boolean);
  const meaningful = allTokens.filter(t => !stopWords.has(t));
  return meaningful.length > 0 ? meaningful : allTokens;
}

function getSynonymGroupIndices(normText = '') {
  const groups = new Set();
  const clean = ` ${String(normText || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim()} `;
  HEADER_SYNONYMS.forEach((synList, idx) => {
    for (const s of synList) {
      const sNorm = s.replace(/[^a-z0-9]+/g, ' ').trim();
      if (sNorm && clean.includes(` ${sNorm} `)) {
        groups.add(idx);
        break;
      }
    }
  });
  return groups;
}

/**
 * Mencocokkan label baris/kolom di tabel kanvas (mis. "SPP Kelas X", "Nama Siswa", "Jumlah Total")
 * terhadap header Excel yang tersedia dengan skor kemiripan + kamus sinonim Bahasa Indonesia.
 */
export function matchBestExcelHeader(labelText = '', headers = [], { excludeHeaders = null, preferTotal = false } = {}) {
  const cleanLabel = String(labelText || '').replace(/[:*]/g, ' ').replace(/\s+/g, ' ').trim();
  const list = (Array.isArray(headers) ? headers : []).filter(h => h && (!excludeHeaders || !excludeHeaders.has(h)));
  if (!cleanLabel || list.length === 0) return '';

  const labelNorm = cleanLabel.toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
  const labelCompact = labelNorm.replace(/\s+/g, '');
  const labelTokens = new Set(normalizeMatchTokens(labelNorm));
  const labelGroups = getSynonymGroupIndices(labelNorm);

  let bestHeader = '';
  let bestScore = 0;

  for (const h of list) {
    const hNorm = String(h).toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
    const hCompact = hNorm.replace(/\s+/g, '');
    if (!hNorm) continue;

    let score = 0;
    if (hNorm === labelNorm || hCompact === labelCompact) {
      score = 100;
    } else if (labelNorm.includes(hNorm) && hNorm.length >= 3) {
      score = 72 + Math.min(20, hNorm.length * 2);
    } else if (hNorm.includes(labelNorm) && labelNorm.length >= 3) {
      score = 68 + Math.min(20, labelNorm.length * 2);
    } else {
      const hTokens = normalizeMatchTokens(hNorm);
      const meaningfulOverlap = hTokens.filter(t => t.length >= 2 && labelTokens.has(t));
      if (meaningfulOverlap.length > 0) {
        const unionSize = new Set([...labelTokens, ...hTokens]).size || 1;
        score = 35 + Math.round((meaningfulOverlap.length / unionSize) * 45) + meaningfulOverlap.length * 6;
      }
      const hGroups = getSynonymGroupIndices(hNorm);
      for (const g of labelGroups) {
        if (hGroups.has(g)) {
          score = Math.max(score, 58) + 14;
        }
      }
    }

    if (preferTotal && /\b(total|jumlah)\b/i.test(hNorm)) {
      score += 20;
    }
    if (!preferTotal && /\b(total|jumlah)\b/i.test(hNorm) && !/\b(total|jumlah)\b/i.test(labelNorm)) {
      score -= 35;
    }

    if (score > bestScore) {
      bestScore = score;
      bestHeader = h;
    }
  }

  return bestScore >= 42 ? bestHeader : '';
}

function getAstTableRows(tableNode) {
  const rows = [];
  const collect = (node) => {
    if (!node || node.type !== 'element') return;
    if (node.tag === 'tr') {
      rows.push(node);
      return;
    }
    if (node.tag === 'thead' || node.tag === 'tbody' || node.tag === 'tfoot' || node.tag === 'table') {
      for (const ch of (node.children || [])) collect(ch);
    }
  };
  collect(tableNode);
  return rows;
}

function getAstRowCells(trNode) {
  return (trNode?.children || []).filter(c => c && c.type === 'element' && (c.tag === 'td' || c.tag === 'th'));
}

function isProtectedNonDataTable(tableNode) {
  const attrs = tableNode?.attrs || {};
  const cls = String(attrs.class || '');
  const role = String(attrs['data-smart-role'] || '');
  if (/signature|meta-recipient/i.test(role)) return true;
  if (/smart-sig-table|smart-meta-table/i.test(cls)) return true;
  return false;
}

function classifyCanvasTableNode(tableNode) {
  const attrs = tableNode?.attrs || {};
  const cls = String(attrs.class || '');
  const role = String(attrs['data-smart-role'] || '');
  const rows = getAstTableRows(tableNode);
  if (rows.length === 0) return { kind: 'empty', rows: [], headers: [], totalLabel: '' };

  const matrix = rows.map(tr => getAstRowCells(tr).map(c => ({
    tag: c.tag,
    text: getNodePlainText(c).replace(/\s+/g, ' ').trim(),
    colspan: parseInt(c.attrs?.colspan || '1', 10) || 1
  })));

  // 1. Cek Identity KV Table (Nama | : | ... atau class smart-identity-table)
  const colonRows = matrix.filter(r => r.length >= 3 && r[1]?.text === ':').length;
  const hasTh = matrix[0]?.some(c => c.tag === 'th');
  const idLabelRows = matrix.filter(r => r[0] && IDENTITY_LABEL_RE.test(r[0].text)).length;
  const firstRowText = (matrix[0] || []).map(c => c.text).join(' ');
  const looksLikeHeaderRow = hasTh || /\b(no\.?|uraian|jenis|rincian|nominal|jumlah|keterangan|biaya|nilai|mata\s*pelajaran)\b/i.test(firstRowText);

  if (
    /identity/i.test(role) ||
    /smart-identity-table/i.test(cls) ||
    (colonRows >= Math.max(1, Math.ceil(matrix.length * 0.5)) && !hasTh) ||
    (!looksLikeHeaderRow && matrix.every(r => r.length <= 3) && idLabelRows >= Math.max(2, Math.ceil(matrix.length * 0.6)))
  ) {
    return {
      kind: 'identity_kv',
      rows: matrix,
      headers: [],
      totalLabel: ''
    };
  }

  const headerCells = (matrix[0] || []).map(c => c.text).filter(Boolean);
  const lastRow = matrix[matrix.length - 1] || [];
  const lastRowText = lastRow.map(c => c.text).join(' ').trim();
  const hasTotalRow = /\b(total|jumlah)\b/i.test(lastRowText);
  const totalLabel = hasTotalRow
    ? lastRowText.replace(/\{\{[^}]+\}\}|Rp\s*[\d.,]+/gi, '').trim().slice(0, 48)
    : '';

  // 2. Breakdown vertical table (No | Jenis/Uraian | Nominal | [Ket]) vs Horizontal columns grid
  const headerJoin = headerCells.join(' ').toLowerCase();
  const isBreakdownByHeader = /\b(jenis|uraian|rincian|item|komponen|biaya|tagihan|pembayaran|keterangan)\b/.test(headerJoin)
    && /\b(nominal|jumlah|biaya|tarif|harga|nilai|rp|besar)\b/.test(headerJoin);
  const hasMoneyValuesInCol = matrix.slice(1).some(r => r.some(c => /Rp\s*[\d.,]+|\{\{\s*rupiah:/i.test(c.text)));

  if (isBreakdownByHeader || (hasTotalRow && headerCells.length <= 4) || (hasMoneyValuesInCol && headerCells.length <= 4 && /^(no\.?|#)$/i.test(headerCells[0] || ''))) {
    return {
      kind: 'breakdown_rows',
      rows: matrix,
      headers: headerCells,
      totalLabel
    };
  }

  return {
    kind: 'columns_grid',
    rows: matrix,
    headers: headerCells,
    totalLabel
  };
}

/**
 * Menginspeksi seluruh tabel data (non-TTD & non-meta) di HTML kanvas untuk dikirim ringkas ke AI
 * agar AI menimpa sel-sel tabel yang sudah ada secara in-place tanpa pernah membuat tabel baru.
 */
export function inspectCanvasTablesForAi(html = '') {
  const ast = parseHtmlNodes(String(html || ''));
  const tables = [];
  const walk = (nodes) => {
    for (const n of (nodes || [])) {
      if (!n || n.type !== 'element') continue;
      if (n.tag === 'table') {
        if (!isProtectedNonDataTable(n)) {
          const info = classifyCanvasTableNode(n);
          tables.push({
            tableIndex: tables.length,
            kind: info.kind,
            headers: info.headers,
            totalLabel: info.totalLabel,
            rows: info.rows.slice(0, 20).map((r, rIdx) => ({
              rowIndex: rIdx,
              cells: r.map((c, cIdx) => ({
                colIndex: cIdx,
                text: c.text.slice(0, 80),
                isHeader: c.tag === 'th'
              }))
            }))
          });
        }
        continue;
      }
      walk(n.children);
    }
  };
  walk(ast);
  return tables;
}

function inspectDetailTableInCanvasHtml(html = '') {
  const tableMatches = [...String(html || '').matchAll(/<table\b([^>]*)>([\s\S]*?)<\/table>/gi)];
  for (const m of tableMatches) {
    const attrs = m[1] || '';
    if (/data-smart-role=["'](?:signature|meta-recipient|identity)["']|smart-sig-table|smart-meta-table|smart-identity-table/i.test(attrs)) {
      continue;
    }
    const parsed = parseHtmlNodes(m[0]);
    const tblNode = parsed.find(n => n?.type === 'element' && n.tag === 'table');
    if (!tblNode) continue;
    const classified = classifyCanvasTableNode(tblNode);
    if (classified.kind === 'identity_kv' || classified.kind === 'empty') {
      continue;
    }
    return {
      fullMatch: m[0],
      attrs,
      kind: classified.kind,
      headers: classified.headers,
      totalLabel: classified.totalLabel
    };
  }
  return null;
}

function setCellTextPreservingInlineStyle(cellNode, nextText = '') {
  if (!cellNode) return;
  const txt = String(nextText ?? '');
  const children = cellNode.children || [];
  // Pertahankan wrapper tunggal seperti <strong>, <b>, <em>, <p>, <span> jika ada
  if (children.length === 1 && children[0]?.type === 'element' && /^(p|strong|b|em|i|u|span)$/i.test(children[0].tag)) {
    const inner = children[0];
    if (inner.children?.length === 1 && inner.children[0]?.type === 'element' && /^(strong|b|em|i|u|span)$/i.test(inner.children[0].tag)) {
      inner.children[0].children = [{ type: 'text', text: txt }];
      return;
    }
    inner.children = [{ type: 'text', text: txt }];
    return;
  }
  cellNode.children = [{ type: 'text', text: txt }];
}

function sanitizeAiPlaceholderReplacement(rawVal = '', validHeadersSet = new Set()) {
  const s = String(rawVal || '').trim();
  if (!s) return '';
  const ALLOWED_SYS = new Set(['Nomor_Surat', 'Nomor_Urut', 'Tanggal_Surat', 'Nama_Sekolah', 'Unit_Sekolah', 'Kepala_Sekolah', 'Tata_Usaha']);
  const tokens = [...s.matchAll(/\{\{\s*(?:([a-zA-Z_]+)\s*:\s*)?([^}]+?)\s*\}\}/g)];
  if (tokens.length === 0) return '';
  for (const m of tokens) {
    const field = String(m[2] || '').trim();
    if (!validHeadersSet.has(field) && !ALLOWED_SYS.has(field)) {
      // Coba pencocokan case-insensitive terhadap header valid
      const ci = [...validHeadersSet].find(h => h.toLowerCase() === field.toLowerCase());
      if (!ci) return '';
    }
  }
  return s;
}

/**
 * Memetakan kolom Excel secara presisi langsung MENIMPA sel-sel pada tabel yang SUDAH ADA
 * (Identity KV, Breakdown Rincian Vertikal, maupun Grid Horizontal) tanpa pernah membuat tabel baru.
 */
export function mapExistingTablesInPlace(html = '', {
  headers = [],
  sampleRows = [],
  tableConfig = null,
  aiCellMappings = []
} = {}) {
  const cleanHeaders = Array.isArray(headers) ? headers.filter(Boolean) : [];
  if (!html || cleanHeaders.length === 0) return { html, mappedCells: 0, tablesCount: 0 };

  const ast = parseHtmlNodes(String(html));
  const dataTables = [];
  const collectTables = (nodes) => {
    for (const n of (nodes || [])) {
      if (!n || n.type !== 'element') continue;
      if (n.tag === 'table') {
        if (!isProtectedNonDataTable(n)) {
          dataTables.push(n);
        }
        continue;
      }
      collectTables(n.children);
    }
  };
  collectTables(ast);
  if (dataTables.length === 0) {
    return { html, mappedCells: 0, tablesCount: 0 };
  }

  const validHeadersSet = new Set(cleanHeaders);
  const currencyCols = new Set();
  for (const item of (tableConfig?.breakdownItems || [])) {
    if (item?.field && item.format === 'currency') currencyCols.add(item.field);
  }
  if (tableConfig?.totalField) currencyCols.add(tableConfig.totalField);
  for (const h of cleanHeaders) {
    if (CURRENCY_HINT_RE.test(h)) currencyCols.add(h);
  }

  const formatPlaceholder = (headerName) => (
    currencyCols.has(headerName) ? `{{rupiah:${headerName}}}` : `{{${headerName}}}`
  );

  let mappedCells = 0;
  const touchedCells = new Set();

  // 1. Terapkan pemetaan sel eksplisit dari AI terlebih dahulu (jika valid terhadap header Excel)
  for (const m of (Array.isArray(aiCellMappings) ? aiCellMappings : [])) {
    const tIdx = Number(m?.tableIndex);
    const rIdx = Number(m?.rowIndex);
    const cIdx = Number(m?.colIndex);
    if (!Number.isInteger(tIdx) || !Number.isInteger(rIdx) || !Number.isInteger(cIdx)) continue;
    const tbl = dataTables[tIdx];
    if (!tbl) continue;
    const rows = getAstTableRows(tbl);
    const tr = rows[rIdx];
    if (!tr) continue;
    const cells = getAstRowCells(tr);
    const cell = cells[cIdx];
    if (!cell || cell.tag === 'th') continue;
    const safeRep = sanitizeAiPlaceholderReplacement(m.replace, validHeadersSet);
    if (!safeRep) continue;
    setCellTextPreservingInlineStyle(cell, safeRep);
    touchedCells.add(`${tIdx}:${rIdx}:${cIdx}`);
    mappedCells++;
  }

  // 2. Pemetaan cerdas in-place untuk setiap tabel yang sudah ada (menjaga 100% struktur & gaya tabel)
  dataTables.forEach((tbl, tIdx) => {
    const info = classifyCanvasTableNode(tbl);
    const rows = getAstTableRows(tbl);
    if (rows.length === 0) return;

    if (info.kind === 'identity_kv') {
      rows.forEach((tr, rIdx) => {
        const cells = getAstRowCells(tr);
        if (cells.length < 2) return;
        const labelText = getNodePlainText(cells[0]).trim();
        const isColonSep = cells.length >= 3 && getNodePlainText(cells[1]).trim() === ':';
        const valIdx = isColonSep ? 2 : 1;
        const valCell = cells[valIdx];
        if (!valCell || touchedCells.has(`${tIdx}:${rIdx}:${valIdx}`)) return;
        const curVal = getNodePlainText(valCell).trim();
        if (/\{\{[^}]+\}\}/.test(curVal)) return;
        const matched = matchBestExcelHeader(labelText, cleanHeaders);
        if (matched) {
          setCellTextPreservingInlineStyle(valCell, formatPlaceholder(matched));
          touchedCells.add(`${tIdx}:${rIdx}:${valIdx}`);
          mappedCells++;
        }
      });
      return;
    }

    if (info.kind === 'breakdown_rows') {
      const headerRow = info.rows[0] || [];
      const hasNoCol = headerRow.length >= 3 && /^(no\.?|#)$/i.test(headerRow[0]?.text || '');
      const labelColIdx = hasNoCol ? 1 : 0;
      const valueColIdx = hasNoCol ? 2 : 1;
      const noteColIdx = hasNoCol ? (headerRow.length >= 4 ? 3 : -1) : (headerRow.length >= 3 ? 2 : -1);

      const usedHeaders = new Set();
      let totalRowIdx = -1;
      let sampleItemTr = null;
      let sampleItemParent = null;

      // Temukan parent <tbody> (atau <table>) untuk menimpa / melengkapi baris di DALAM tabel yang sama
      const tbodyNode = (tbl.children || []).find(c => c?.type === 'element' && c.tag === 'tbody') || tbl;
      const bodyRows = getAstTableRows(tbodyNode);
      const headerInBody = tbodyNode === tbl || (bodyRows[0] && getAstRowCells(bodyRows[0]).some(c => c.tag === 'th'));
      const startBodyIdx = headerInBody ? 1 : 0;

      const bodyDataRows = [];
      for (let bi = startBodyIdx; bi < bodyRows.length; bi++) {
        const tr = bodyRows[bi];
        const cells = getAstRowCells(tr);
        const rowText = cells.map(c => getNodePlainText(c).trim()).join(' ');
        if (/\b(total|jumlah)\b/i.test(rowText) && (cells.some(c => (parseInt(c.attrs?.colspan || '1', 10) || 1) > 1) || bi === bodyRows.length - 1)) {
          totalRowIdx = bi;
          // Petakan sel nominal pada baris Total
          const totalValCell = cells[cells.length - 1];
          const totalField = tableConfig?.totalField || matchBestExcelHeader('JUMLAH TOTAL', cleanHeaders, { preferTotal: true });
          if (totalValCell && totalField) {
            setCellTextPreservingInlineStyle(totalValCell, `{{rupiah:${totalField}}}`);
            mappedCells++;
          }
          continue;
        }
        if (!sampleItemTr && cells.length >= valueColIdx + 1) {
          sampleItemTr = tr;
          sampleItemParent = tbodyNode;
        }
        bodyDataRows.push({ bi, tr, cells });
      }

      // Petakan baris rincian yang sudah ada secara in-place
      for (const { tr, cells } of bodyDataRows) {
        if (cells.length <= valueColIdx) continue;
        const labelText = getNodePlainText(cells[labelColIdx]).trim();
        const curValText = getNodePlainText(cells[valueColIdx]).trim();
        const existingMatch = curValText.match(/\{\{\s*(?:rupiah:)?([^}]+?)\s*\}\}/i);
        if (existingMatch && validHeadersSet.has(existingMatch[1].trim())) {
          usedHeaders.add(existingMatch[1].trim());
          continue;
        }
        const matched = matchBestExcelHeader(labelText, cleanHeaders, { excludeHeaders: usedHeaders });
        if (matched) {
          usedHeaders.add(matched);
          setCellTextPreservingInlineStyle(cells[valueColIdx], formatPlaceholder(matched));
          mappedCells++;
        }
      }

      // Jika Excel memiliki kolom rincian biaya tambahan yang belum tertulis di contoh tabel,
      // sisipkan baris baru di DALAM tabel yang sama (kloning gaya <tr> asli tepat sebelum baris Total)
      // — TIDAK pernah membuat tabel kedua!
      const desiredItems = (tableConfig?.breakdownItems || []).filter(item => item?.field && validHeadersSet.has(item.field) && !usedHeaders.has(item.field));
      if (desiredItems.length > 0 && sampleItemTr && sampleItemParent) {
        const parentKids = sampleItemParent.children || [];
        const totalTrNode = totalRowIdx >= 0 ? bodyRows[totalRowIdx] : null;
        const insertBeforeIdx = totalTrNode ? parentKids.indexOf(totalTrNode) : parentKids.length;

        // Jika baris contoh awal belum cocok dengan kolom Excel mana pun, timpa baris contoh tsb terlebih dahulu!
        const unmatchedExisting = bodyDataRows.filter(({ cells }) => {
          const v = getNodePlainText(cells[valueColIdx] || null).trim();
          return !/\{\{[^}]+\}\}/.test(v);
        });

        let seqNum = bodyDataRows.length - unmatchedExisting.length;
        const extraTrNodes = [];

        for (const item of desiredItems) {
          const targetExisting = unmatchedExisting.shift();
          const ph = item.format === 'currency' || currencyCols.has(item.field)
            ? `{{rupiah:${item.field}}}`
            : `{{${item.field}}}`;
          const niceLabel = item.label || String(item.field).replace(/_/g, ' ');
          if (targetExisting) {
            seqNum++;
            if (hasNoCol && targetExisting.cells[0]) setCellTextPreservingInlineStyle(targetExisting.cells[0], String(seqNum));
            if (targetExisting.cells[labelColIdx]) setCellTextPreservingInlineStyle(targetExisting.cells[labelColIdx], niceLabel);
            if (targetExisting.cells[valueColIdx]) setCellTextPreservingInlineStyle(targetExisting.cells[valueColIdx], ph);
            if (noteColIdx >= 0 && targetExisting.cells[noteColIdx] && item.note) {
              setCellTextPreservingInlineStyle(targetExisting.cells[noteColIdx], item.note);
            }
            usedHeaders.add(item.field);
            mappedCells++;
          } else {
            seqNum++;
            const clonedTr = cloneAstNode(sampleItemTr);
            const cCells = getAstRowCells(clonedTr);
            if (hasNoCol && cCells[0]) setCellTextPreservingInlineStyle(cCells[0], String(seqNum));
            if (cCells[labelColIdx]) setCellTextPreservingInlineStyle(cCells[labelColIdx], niceLabel);
            if (cCells[valueColIdx]) setCellTextPreservingInlineStyle(cCells[valueColIdx], ph);
            if (noteColIdx >= 0 && cCells[noteColIdx]) {
              setCellTextPreservingInlineStyle(cCells[noteColIdx], item.note || '-');
            }
            extraTrNodes.push(clonedTr);
            usedHeaders.add(item.field);
            mappedCells++;
          }
        }

        if (extraTrNodes.length > 0) {
          const pos = insertBeforeIdx >= 0 ? insertBeforeIdx : parentKids.length;
          parentKids.splice(pos, 0, ...extraTrNodes);
        }

        // Rapikan penomoran urut di kolom No pada seluruh baris item
        if (hasNoCol) {
          let nSeq = 0;
          for (const tr of getAstTableRows(sampleItemParent)) {
            if (tr === totalTrNode) continue;
            const cs = getAstRowCells(tr);
            if (cs.length === 0 || cs.some(c => c.tag === 'th')) continue;
            if (cs[0] && /^\d+$/.test(getNodePlainText(cs[0]).trim())) {
              nSeq++;
              setCellTextPreservingInlineStyle(cs[0], String(nSeq));
            }
          }
        }
      }
      return;
    }

    // 3. Horizontal columns_grid table: petakan header kolom -> timpa baris contoh pertama in-place
    if (info.kind === 'columns_grid' && rows.length >= 2) {
      const headerCells = getAstRowCells(rows[0]).map(c => getNodePlainText(c).trim());
      const firstDataRow = rows[1];
      const dataCells = getAstRowCells(firstDataRow);
      headerCells.forEach((hText, colIdx) => {
        const cell = dataCells[colIdx];
        if (!cell || touchedCells.has(`${tIdx}:1:${colIdx}`)) return;
        if (/^(no\.?|#)$/i.test(hText)) {
          setCellTextPreservingInlineStyle(cell, '1');
          return;
        }
        const curVal = getNodePlainText(cell).trim();
        if (/\{\{[^}]+\}\}/.test(curVal)) return;
        const matched = matchBestExcelHeader(hText, cleanHeaders);
        if (matched) {
          setCellTextPreservingInlineStyle(cell, formatPlaceholder(matched));
          touchedCells.add(`${tIdx}:1:${colIdx}`);
          mappedCells++;
        }
      });
    }
  });

  return {
    html: serializeHtmlNodes(ast),
    mappedCells,
    tablesCount: dataTables.length
  };
}

/**
 * Menghapus sementara blok tanda tangan, kop, dan string Base64 gambar dari HTML kanvas
 * agar payload AI ramping (ribuan byte menjadi ratusan byte) dan anti-timeout.
 */
export function extractAndMaskCanvasForAi(masterHtml = '') {
  let masked = String(masterHtml || '');
  const keptBlocks = [];
  const keptImages = [];

  const keepBlock = (prefix, blockHtml) => {
    const idx = keptBlocks.length;
    const token = `<div data-ai-keep="${prefix}-${idx}"></div>`;
    keptBlocks.push({ token, html: blockHtml });
    return token;
  };

  masked = masked.replace(
    /<table\b[^>]*(?:data-smart-role=(?:["']signature["']|signature(?:\s|>))|class=(?:["'][^"']*\bsmart-sig-table\b[^"']*["']|smart-sig-table(?:\s|>)))[^>]*>[\s\S]*?<\/table>/gi,
    m => keepBlock('sig', m)
  );
  masked = masked.replace(
    /<div\b[^>]*class=["'][^"']*sheet-kop-container[^"']*["'][^>]*>[\s\S]*?<\/div>/gi,
    m => keepBlock('kop', m)
  );
  masked = masked.replace(/data:image\/[^"'\s<>]+/gi, (uri) => {
    const idx = keptImages.length;
    const token = `__AI_IMG_${idx}__`;
    keptImages.push({ token, uri });
    return token;
  });

  const detailTable = inspectDetailTableInCanvasHtml(masked);
  const existingTables = inspectCanvasTablesForAi(masked);
  return {
    maskedHtml: masked,
    maskMap: { keptBlocks, keptImages },
    detailTable,
    existingTables
  };
}

function escapeRegExpSafe(str = '') {
  return String(str || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function replaceTextOutsideHtmlTags(html = '', findText = '', replaceWith = '') {
  const needle = String(findText || '').trim();
  if (!needle || needle.includes('{{') || needle.includes('[[')) return html;
  const escapedParts = needle.split(/\s+/).map(escapeRegExpSafe);
  const re = new RegExp(escapedParts.join('\\s+'), 'g');
  return String(html || '')
    .split(/(<[^>]+>)/g)
    .map(part => {
      if (!part || part.startsWith('<')) return part;
      if (part.includes(replaceWith)) return part;
      return part.replace(re, replaceWith);
    })
    .join('');
}

export function applyCanvasMappingPatch({
  maskedHtml = '',
  maskMap = null,
  textReplacements = [],
  cellMappings = [],
  headers = [],
  sampleRows = [],
  useDynamicTable = false,
  preserveExistingTable = true,
  tableConfig = null,
  syncNomor = true
} = {}) {
  let out = String(maskedHtml || '');
  const sortedRepls = (Array.isArray(textReplacements) ? textReplacements : [])
    .filter(r => r && r.find && r.replace && String(r.find).trim().length >= 2)
    .sort((a, b) => String(b.find).length - String(a.find).length);

  for (const item of sortedRepls) {
    out = replaceTextOutsideHtmlTags(out, item.find, item.replace);
  }

  if (syncNomor && !/\{\{\s*Nomor_Surat\s*\}\}/i.test(out)) {
    out = out.replace(
      /(<(?:p|div)\b[^>]*data-smart-role=["']nomor["'][^>]*>)([\s\S]*?)(<\/(?:p|div)>)/i,
      '$1Nomor: {{Nomor_Surat}}$3'
    );
  }

  const hasExplicitDynamicMarker = /\[\[TABEL_MAIL_MERGE\]\]|data-mm-dynamic-table/i.test(out);
  const existingTables = inspectCanvasTablesForAi(out);

  if (existingTables.length > 0 && preserveExistingTable !== false && !hasExplicitDynamicMarker) {
    // PRIORITAS UTAMA: Timpa sel-sel di dalam tabel yang SUDAH ADA (in-place) — DILARANG membuat tabel baru!
    const inPlace = mapExistingTablesInPlace(out, {
      headers,
      sampleRows,
      tableConfig,
      aiCellMappings: cellMappings
    });
    out = inPlace.html;
  } else if (useDynamicTable && !hasExplicitDynamicMarker && preserveExistingTable === false) {
    const mode = tableConfig?.mode || 'breakdown_rows';
    if (mode === 'breakdown_rows' || mode === 'columns_grid') {
      const targetTable = inspectDetailTableInCanvasHtml(out);
      if (targetTable?.fullMatch) {
        out = out.replace(targetTable.fullMatch, '<p>[[TABEL_MAIL_MERGE]]</p>');
      }
    }
  } else if (existingTables.length > 0 && !hasExplicitDynamicMarker) {
    const inPlace = mapExistingTablesInPlace(out, {
      headers,
      sampleRows,
      tableConfig,
      aiCellMappings: cellMappings
    });
    out = inPlace.html;
  }

  if (maskMap) {
    for (const img of (maskMap.keptImages || [])) {
      out = out.split(img.token).join(img.uri);
    }
    for (const blk of (maskMap.keptBlocks || [])) {
      out = out.split(blk.token).join(blk.html);
    }
  }

  return out;
}

/**
 * Pemetaan lokal instan (fallback & pra-pencocokan) antara HTML kanvas Word dengan kolom Excel.
 * Menjaga kop, catatan kaki, blok tanda tangan, serta MENIMPA tabel yang sudah ada secara in-place
 * tanpa pernah membuat tabel baru/duplikat.
 */
export function heuristicMapCanvasWithExcel({
  masterHtml = '',
  headers = [],
  sampleRows = [],
  currentTemplate = null,
  preserveExistingTable = true
} = {}) {
  const cleanHeaders = Array.isArray(headers) ? headers.filter(Boolean) : [];
  const analyzed = heuristicAnalyzeColumns(cleanHeaders, sampleRows);
  const { maskedHtml, maskMap, detailTable, existingTables } = extractAndMaskCanvasForAi(masterHtml);

  const tableConfig = {
    ...(analyzed.tableConfig || {})
  };
  if (detailTable?.headers?.length >= 2) {
    const hList = detailTable.headers;
    const hasNo = /^(no\.?|#)$/i.test(hList[0]);
    if (hasNo && hList.length >= 3) {
      tableConfig.showNoCol = true;
      tableConfig.colNoHeader = hList[0];
      tableConfig.colLabelHeader = hList[1];
      tableConfig.colValueHeader = hList[2];
      if (hList[3]) tableConfig.colNoteHeader = hList[3];
    } else {
      tableConfig.colLabelHeader = hList[0];
      tableConfig.colValueHeader = hList[1];
    }
  }
  if (detailTable?.totalLabel) {
    tableConfig.totalLabel = detailTable.totalLabel;
  }

  const replacements = [];
  const currencyCols = new Set(
    (tableConfig.breakdownItems || []).filter(i => i.format === 'currency').map(i => i.field)
  );
  if (tableConfig.totalField) currencyCols.add(tableConfig.totalField);
  for (const h of cleanHeaders) {
    if (CURRENCY_HINT_RE.test(h)) {
      currencyCols.add(h);
    }
  }

  for (const row of (sampleRows || []).slice(0, 3)) {
    for (const h of cleanHeaders) {
      const val = String(row?.[h] ?? '').trim();
      if (!val || val.length < 2 || /^(0|-|Rp\s*0)$/i.test(val)) continue;
      if (currencyCols.has(h) && /^\d+$/.test(val)) {
        const formatted = formatCurrencyId(val);
        replacements.push({ find: formatted, replace: `{{rupiah:${h}}}` });
        replacements.push({ find: formatted.replace(/^Rp\s+/i, 'Rp'), replace: `{{rupiah:${h}}}` });
      } else {
        replacements.push({ find: val, replace: `{{${h}}}` });
      }
    }
  }

  const hasExistingTable = existingTables.length > 0;
  const keepTableInPlace = preserveExistingTable !== false && hasExistingTable && !/\[\[TABEL_MAIL_MERGE\]\]/i.test(maskedHtml);
  const useDynTable = !keepTableInPlace && (
    Boolean(detailTable && (tableConfig.mode === 'breakdown_rows' || tableConfig.mode === 'columns_grid'))
    || /\[\[TABEL_MAIL_MERGE\]\]/i.test(maskedHtml)
  );

  const html = applyCanvasMappingPatch({
    maskedHtml,
    maskMap,
    textReplacements: replacements,
    headers: cleanHeaders,
    sampleRows,
    useDynamicTable: useDynTable,
    preserveExistingTable: keepTableInPlace,
    tableConfig,
    syncNomor: currentTemplate?.autoSyncNomor !== false
  });

  return {
    html,
    recipientField: analyzed.recipientField,
    groupByField: analyzed.groupByField,
    tableConfig,
    analysisNote: keepTableInPlace
      ? `Pemetaan presisi selesai: ${cleanHeaders.length} kolom Excel dipetakan langsung menimpa tabel yang sudah ada (tanpa membuat tabel baru).`
      : `Pemetaan otomatis menyelaraskan ${cleanHeaders.length} kolom Excel & tabel dinamis [[TABEL_MAIL_MERGE]].`
  };
}

/**
 * Mengalihkan sesi Mail Merge secara menyeluruh antara Jenjang Auto / SMK / SMP:
 * memperbarui Kop surat, nama Kepala Sekolah, TU/Admin Keuangan, kode nomor (SMKITA <-> SMPITA),
 * serta menormalisasi isi teks pada template & halaman kanvas editable secara otomatis.
 */
export function adaptMailMergeSessionToUnit(session = {}, nextUnitId = 'auto', {
  schoolProfile = {},
  kopGallery = [],
  renderSignatureTableHtmlFn = null
} = {}) {
  const mode = ['smk', 'smp'].includes(String(nextUnitId || '').toLowerCase())
    ? String(nextUnitId).toLowerCase()
    : 'auto';
  const prevTpl = session?.template && typeof session.template === 'object' ? session.template : {};
  const sigCfg = normalizeSignatureConfig(prevTpl.signatureConfig);

  let nextTemplate = {
    ...prevTpl,
    unitMode: mode
  };

  if (mode === 'smk' || mode === 'smp') {
    const targetSchool = resolveSchoolProfileForUnit(mode, schoolProfile, kopGallery);
    const defaultLeftNames = [
      'tanti nurkomalasari',
      'yoga yudistira'
    ];
    if (!sigCfg.leftNameCustom && sigCfg.leftName && defaultLeftNames.some(n => sigCfg.leftName.toLowerCase().includes(n))) {
      sigCfg.leftName = targetSchool.adminFinanceName || targetSchool.tuName || '';
    }
    nextTemplate = {
      ...nextTemplate,
      sourceUnitId: mode,
      sourceKopImage: targetSchool.kopImage || '',
      letterTitle: adaptTextForSchoolUnit(prevTpl.letterTitle || '', mode),
      halTemplate: adaptTextForSchoolUnit(prevTpl.halTemplate || '', mode),
      tujuanTemplate: adaptTextForSchoolUnit(prevTpl.tujuanTemplate || '', mode),
      openingText: adaptTextForSchoolUnit(prevTpl.openingText || '', mode),
      closingText: adaptTextForSchoolUnit(prevTpl.closingText || '', mode),
      signatureConfig: sigCfg
    };

    if (Array.isArray(prevTpl.masterPages) && prevTpl.masterPages.length > 0) {
      let nextPages = prevTpl.masterPages.map((p) => {
        let h = String(p?.html || '<p><br></p>');
        const sigMasks = [];
        h = h.replace(new RegExp(SIGNATURE_TABLE_BLOCK_RE.source, 'gi'), (m) => {
          const tok = `__MM_SIG_PROTECT_${sigMasks.length}__`;
          sigMasks.push({ tok, m });
          return tok;
        });
        h = h.replace(/>([^<]+)</g, (_, txt) => `>${adaptTextForSchoolUnit(txt, mode)}<`);
        for (const { tok, m } of sigMasks) {
          h = h.split(tok).join(m);
        }
        if (targetSchool.kopImage) {
          h = h.replace(
            /(<img\b[^>]*class=["'][^"']*sheet-kop-image[^"']*["'][^>]*\bsrc=["'])([^"']+)(["'])/i,
            `$1${targetSchool.kopImage}$3`
          );
        }
        return { ...p, html: h };
      });
      if (typeof renderSignatureTableHtmlFn === 'function') {
        nextPages = syncSignatureInCanvasPages(nextPages, nextTemplate, targetSchool, {
          renderSignatureTableHtmlFn,
          preserveLayout: true,
          updateRightSigner: true,
          allowAppend: false
        });
      }
      nextTemplate.masterPages = nextPages;
    }
  }

  return {
    ...session,
    template: nextTemplate,
    verificationCache: {},
    verificationCertified: false
  };
}

/**
 * Mengekstrak string data:image/... berulang (Kop, TTD, logo) pada gabungan halaman Mail Merge
 * ke kamus sharedMedia agar tersimpan sangat ringan di IndexedDB & Cloud Surat Keluar.
 */
export function compactCombinedMailMergeMedia(pages = []) {
  const list = Array.isArray(pages) ? pages : [];
  const tokenByData = new Map();
  const sharedMedia = {};
  let seq = 0;

  const tokenizeDataUri = (uri) => {
    if (typeof uri !== 'string' || !uri.startsWith('data:image/') || uri.length < 256) return uri;
    let tok = tokenByData.get(uri);
    if (!tok) {
      tok = `__MM_MEDIA_${seq++}__`;
      tokenByData.set(uri, tok);
      sharedMedia[tok] = uri;
    }
    return tok;
  };

  const compactedPages = list.map((p) => {
    const rawHtml = String(p?.html || '');
    const compactedHtml = rawHtml.replace(/data:image\/[a-z0-9.+-]+(?:;charset=[^;,"'\s]+)?;[^"'\s)]+/gi, (match) => {
      return tokenizeDataUri(match);
    });
    const out = {
      ...p,
      html: compactedHtml
    };
    if (p?.kopImage) {
      out.kopImage = tokenizeDataUri(String(p.kopImage));
    }
    return out;
  });

  return { pages: compactedPages, sharedMedia };
}

/**
 * Mengembalikan token __MM_MEDIA_X__ menjadi URL data:image/... asli saat menampilkan/mencetak/mengunduh
 * arsip Surat Keluar gabungan Mail Merge.
 */
export function hydrateCombinedMailMergeMedia(pages = [], sharedMedia = {}) {
  const list = Array.isArray(pages) ? pages : [];
  const dict = sharedMedia && typeof sharedMedia === 'object' ? sharedMedia : {};
  const keys = Object.keys(dict);
  if (keys.length === 0) return list;

  return list.map((p) => {
    let html = String(p?.html || '');
    let kopImage = p?.kopImage ? String(p.kopImage) : p?.kopImage;
    for (const k of keys) {
      if (html.includes(k)) {
        html = html.split(k).join(dict[k]);
      }
      if (typeof kopImage === 'string' && kopImage.includes(k)) {
        kopImage = kopImage.split(k).join(dict[k]);
      }
    }
    return {
      ...p,
      html,
      ...(kopImage !== undefined ? { kopImage } : {})
    };
  });
}

/**
 * Membersihkan placeholder mentah ({{NAMA}}, dll.) dari perihal saat arsip gabungan
 * Mail Merge dicatat ke Surat Keluar.
 */
export function cleanMailMergePerihal(halTemplate = '', baseTitle = 'SURAT MAIL MERGE', recipientCount = 1, firstBuiltPerihal = '') {
  const count = Math.max(1, Number(recipientCount) || 1);
  if (count === 1 && firstBuiltPerihal && !/\{\{[^}]+\}\}/.test(String(firstBuiltPerihal))) {
    return String(firstBuiltPerihal).trim();
  }
  const raw = String(halTemplate || baseTitle || 'SURAT MAIL MERGE').trim();
  if (!/\{\{[^}]+\}\}/.test(raw)) {
    return raw || String(baseTitle || 'SURAT MAIL MERGE').trim();
  }
  let cleaned = raw;
  if (count > 1) {
    cleaned = cleaned.replace(/\s*\b(?:a\.?n\.?|atas\s+nama|kepada(?:\s+yth\.?)?|untuk|siswa)\s*\{\{[^}]+\}\}/gi, ` (${count} Penerima)`);
  }
  cleaned = cleaned
    .replace(/\{\{[^}]+\}\}/g, '')
    .replace(/\s{2,}/g, ' ')
    .replace(/[\s,:\-–]+$/g, '')
    .trim();
  return cleaned || String(baseTitle || 'SURAT MAIL MERGE').trim();
}

/**
 * Meringkas daftar verifikasi QR per penerima Mail Merge menjadi metadata ringan
 * (tanpa gambar PNG dataURL) untuk arsip Surat Keluar.
 */
export function buildMailMergeVerificationSummaryList(entries = [], fallbackUnitId = 'smk') {
  const list = Array.isArray(entries) ? entries : [];
  return list
    .map((v, idx) => {
      if (!v) return null;
      const vId = v.verificationId || v.payload?.verificationId || '';
      if (!vId) return null;
      return {
        index: idx + 1,
        verificationId: vId,
        verificationUrl: v.verificationUrl || v.payload?.verificationUrl || '',
        nomorSurat: v.payload?.nomorSurat || '',
        recipientName: v.payload?.recipientName || `Penerima ${idx + 1}`,
        unitId: v.payload?.unitId || fallbackUnitId,
        registered: Boolean(v.registered)
      };
    })
    .filter(Boolean);
}
