/**
 * js/letters/generalDocs.js - Helper Domain Gudang Dokumen Massal (Non-Persuratan)
 * Mendukung penyimpanan, klasifikasi, auto-rename per jenis (kecuali ZIP), kompresibilitas,
 * pencarian typo-tolerant, penomoran kode dokumen, dan validasi berkas semua ukuran.
 */

import { TEN_MB_BYTES, uint8ArrayToBase64 } from './fileCompressor.js';

const ROMAN_MONTHS = ['I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX', 'X', 'XI', 'XII'];

export const MAX_GENERAL_DOC_RAW_BYTES = TEN_MB_BYTES; // Tetap dipertahankan untuk kompatibilitas referensi/test
export const MAX_GENERAL_DOC_BASE64_LEN = Math.ceil((MAX_GENERAL_DOC_RAW_BYTES * 4) / 3) + 16384;
export const UNLIMITED_GENERAL_DOC_SIZE = true;
export const GENERAL_DOC_AUTO_COMPRESS_THRESHOLD_BYTES = 2 * 1024 * 1024; // 2 MB ambang kompresi preset hemat/ekstra kecil
export const DEFAULT_STORAGE_CAPACITY_GB = 15;
export const BYTES_PER_GB = 1024 * 1024 * 1024;
export const STORAGE_CAPACITY_PRESETS_GB = Object.freeze([15, 100, 200, 400, 1024, 2048, 5120]);

export const GENERAL_DOC_CATEGORIES = Object.freeze([
  'Akreditasi & Mutu',
  'Kurikulum & RPP',
  'Keuangan & BOS',
  'Kesiswaan & Nilai',
  'Kepegawaian / GTK',
  'Sarana Prasarana',
  'Laporan & Kegiatan',
  'Umum / Lainnya'
]);

export const GENERAL_DOC_TYPE_GROUPS = Object.freeze({
  documents: {
    id: 'documents',
    label: 'Dokumen',
    defaultFolder: 'Dokumen_Kantor',
    shortSuffix: 'Dokumen',
    extensions: ['.pdf', '.docx', '.doc', '.odt', '.rtf', '.xlsx', '.xls', '.csv', '.tsv', '.ods', '.pptx', '.ppt', '.odp']
  },
  images: {
    id: 'images',
    label: 'Gambar & Foto',
    defaultFolder: 'Gambar_Foto',
    shortSuffix: 'Gambar',
    extensions: ['.png', '.jpg', '.jpeg', '.webp', '.gif', '.bmp', '.svg', '.avif', '.heic']
  },
  media: {
    id: 'media',
    label: 'Audio & Video',
    defaultFolder: 'Audio_Video',
    shortSuffix: 'Media',
    extensions: ['.mp4', '.webm', '.mov', '.mkv', '.avi', '.mp3', '.wav', '.ogg', '.m4a']
  },
  archives: {
    id: 'archives',
    label: 'Arsip & File Lain',
    defaultFolder: 'Arsip_File_Lain',
    shortSuffix: 'Arsip',
    extensions: ['.zip', '.rar', '.7z', '.tar', '.gz', '.txt', '.md', '.json', '.xml', '.html', '.htm']
  }
});

export const BLOCKED_GENERAL_DOC_EXTENSIONS = Object.freeze([
  '.exe', '.bat', '.cmd', '.msi', '.scr', '.com', '.pif',
  '.vbs', '.vbe', '.js', '.jse', '.ps1', '.sh', '.dll',
  '.reg', '.hta', '.jar', '.apk'
]);

export const ALLOWED_GENERAL_DOC_EXTENSIONS = Object.freeze([
  '.pdf',
  '.docx',
  '.doc',
  '.odt',
  '.rtf',
  '.xlsx',
  '.xls',
  '.csv',
  '.tsv',
  '.ods',
  '.pptx',
  '.ppt',
  '.odp',
  '.txt'
]);

export function formatGeneralDocSize(bytes = 0) {
  const n = Number(bytes) || 0;
  if (n <= 0) return '-';
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
  if (n < 1024 * 1024 * 1024) return `${(n / (1024 * 1024)).toFixed(2)} MB`;
  if (n < 1024 * 1024 * 1024 * 1024) return `${(n / (1024 * 1024 * 1024)).toFixed(2)} GB`;
  return `${(n / (1024 * 1024 * 1024 * 1024)).toFixed(2)} TB`;
}

/**
 * Memformat ukuran kapasitas penyimpanan (termasuk 0 -> '0 B', serta memangkas '.00' pada angka bulat GB/TB seperti '15 GB' atau '1 TB').
 */
export function formatStorageCapacitySize(bytes = 0) {
  const n = Number(bytes);
  if (!Number.isFinite(n) || n <= 0) return '0 B';
  if (n < 1024) return `${Math.round(n)} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
  if (n < BYTES_PER_GB) return `${(n / (1024 * 1024)).toFixed(2)} MB`;
  const tbBytes = BYTES_PER_GB * 1024;
  if (n < tbBytes) {
    const gb = n / BYTES_PER_GB;
    return `${gb.toFixed(2).replace(/\.00$/, '')} GB`;
  }
  const tb = n / tbBytes;
  return `${tb.toFixed(2).replace(/\.00$/, '')} TB`;
}

export function detectGeneralDocFileKind(fileName = '', mimeType = '') {
  const mime = String(mimeType || '').toLowerCase().trim();
  const name = String(fileName || '').toLowerCase().trim();
  const extMatch = name.match(/(\.[a-z0-9]+)$/i);
  const ext = extMatch ? extMatch[1] : '';

  if (ext && BLOCKED_GENERAL_DOC_EXTENSIONS.includes(ext)) {
    return 'blocked';
  }
  if (ext === '.pdf' || (!ext && mime.includes('pdf')) || mime === 'application/pdf') {
    return 'pdf';
  }
  if (
    ext === '.docx'
    || ext === '.doc'
    || ext === '.odt'
    || ext === '.rtf'
    || (!ext && (mime.includes('wordprocessingml') || mime.includes('msword') || mime.includes('opendocument.text')))
  ) {
    return 'word';
  }
  if (
    ext === '.xlsx'
    || ext === '.xls'
    || ext === '.csv'
    || ext === '.tsv'
    || ext === '.ods'
    || (!ext && (mime.includes('spreadsheetml') || mime.includes('ms-excel') || mime.includes('text/csv') || mime.includes('opendocument.spreadsheet')))
  ) {
    return 'excel';
  }
  if (
    ext === '.pptx'
    || ext === '.ppt'
    || ext === '.odp'
    || (!ext && (mime.includes('presentationml') || mime.includes('ms-powerpoint') || mime.includes('opendocument.presentation')))
  ) {
    return 'ppt';
  }
  if (
    ['.png', '.jpg', '.jpeg', '.webp', '.gif', '.bmp', '.svg', '.avif', '.heic'].includes(ext)
    || (!ext && mime.startsWith('image/'))
  ) {
    return 'image';
  }
  return 'other';
}

/**
 * Mengelompokkan berkas ke 4 kategori besar penyimpanan:
 * 'documents' | 'images' | 'media' | 'archives'
 */
export function detectGeneralDocTypeGroup(fileName = '', mimeType = '', fileKind = '') {
  const kind = fileKind || detectGeneralDocFileKind(fileName, mimeType);
  if (kind === 'pdf' || kind === 'word' || kind === 'excel' || kind === 'ppt') {
    return 'documents';
  }
  if (kind === 'image') {
    return 'images';
  }
  const lowerName = String(fileName || '').toLowerCase();
  const mime = String(mimeType || '').toLowerCase();
  if (
    /\.(mp4|webm|mov|mkv|avi|mp3|wav|ogg|m4a)$/i.test(lowerName)
    || mime.startsWith('video/')
    || mime.startsWith('audio/')
  ) {
    return 'media';
  }
  return 'archives';
}

export function isAllowedGeneralDocFile(fileName = '', mimeType = '') {
  return detectGeneralDocFileKind(fileName, mimeType) !== 'blocked';
}

export function isZipFileName(fileName = '', mimeType = '') {
  const name = String(fileName || '').toLowerCase().trim();
  const extMatch = name.match(/(\.[a-z0-9]{1,8})$/i);
  const ext = extMatch ? extMatch[1] : '';
  if (ext === '.zip') return true;
  if (!ext && /zip/i.test(String(mimeType || ''))) return true;
  return false;
}

export function isCompressibleGeneralDoc(fileName = '', mimeType = '', fileKind = '') {
  if (isZipFileName(fileName, mimeType)) return false;
  const kind = fileKind || detectGeneralDocFileKind(fileName, mimeType);
  const ext = getGeneralDocExt(fileName, mimeType);
  const mime = String(mimeType || '').toLowerCase();
  if (kind === 'pdf' || ext === '.pdf' || mime === 'application/pdf') {
    return true;
  }
  if (kind === 'image' || mime.startsWith('image/')) {
    if (ext === '.svg' || ext === '.gif' || mime.includes('svg') || mime.includes('gif')) {
      return false;
    }
    return true;
  }
  return false;
}

export function getAutoRenameTypePrefix(fileName = '', mimeType = '', fileKind = '') {
  const kind = fileKind || detectGeneralDocFileKind(fileName, mimeType);
  if (kind === 'pdf') return 'PDF';
  if (kind === 'word') return 'WORD';
  if (kind === 'excel') return 'EXCEL';
  if (kind === 'ppt') return 'PPT';
  if (kind === 'image') return 'FOTO';

  const ext = getGeneralDocExt(fileName, mimeType);
  const mime = String(mimeType || '').toLowerCase();
  if (/\.(mp4|webm|mov|mkv|avi|m4v|3gp)$/i.test(ext) || mime.startsWith('video/')) {
    return 'VIDEO';
  }
  if (/\.(mp3|wav|ogg|m4a|aac|flac)$/i.test(ext) || mime.startsWith('audio/')) {
    return 'AUDIO';
  }
  if (/\.(rar|7z|tar|gz|bz2|xz)$/i.test(ext)) {
    return 'ARSIP';
  }
  return 'DOK';
}

export function autoRenameGeneralDocFile(fileName = '', {
  mimeType = '',
  fileKind = '',
  title = '',
  enabled = true
} = {}) {
  const originalName = String(fileName || '').trim() || `dokumen_${Date.now()}`;
  const cleanTitle = String(title || '').trim();
  const fallbackTitle = cleanTitle || deriveGeneralDocTitle(originalName);

  // Aturan mutlak: file .zip TIDAK pernah di-auto-rename
  if (isZipFileName(originalName, mimeType)) {
    return {
      fileName: originalName,
      title: fallbackTitle,
      wasRenamed: false,
      skippedZip: true,
      prefix: ''
    };
  }

  if (!enabled) {
    return {
      fileName: originalName,
      title: fallbackTitle,
      wasRenamed: false,
      skippedZip: false,
      prefix: ''
    };
  }

  const extMatch = originalName.match(/(\.[a-z0-9]{1,8})$/i);
  const rawExt = extMatch ? extMatch[1].toLowerCase() : getGeneralDocExt(originalName, mimeType);
  const ext = rawExt || '';
  const rawStem = extMatch ? originalName.slice(0, -extMatch[1].length) : originalName;
  const prefix = getAutoRenameTypePrefix(originalName, mimeType, fileKind);

  const basis = cleanTitle || rawStem || 'Dokumen';
  let cleanStem = basis
    .normalize('NFKD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-zA-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .replace(/_+/g, '_');

  const prefixRegex = new RegExp(`^${prefix}(?:_|$)`, 'i');
  let finalBase = '';
  if (!cleanStem) {
    finalBase = `${prefix}_Dokumen`;
  } else if (prefixRegex.test(cleanStem)) {
    // Hindari duplikasi prefix mis. PDF_PDF_Laporan
    const rest = cleanStem.slice(prefix.length).replace(/^_+/, '');
    finalBase = rest ? `${prefix}_${rest}` : prefix;
  } else {
    finalBase = `${prefix}_${cleanStem}`;
  }

  finalBase = finalBase.slice(0, 72).replace(/_+$/, '') || `${prefix}_Dokumen`;
  const renamed = `${finalBase}${ext}`;

  return {
    fileName: renamed,
    title: fallbackTitle,
    wasRenamed: renamed !== originalName,
    skippedZip: false,
    prefix
  };
}

export function getGeneralDocExt(fileName = '', mimeType = '') {
  const name = String(fileName || '').toLowerCase().trim();
  const extMatch = name.match(/(\.[a-z0-9]{1,8})$/i);
  if (extMatch) {
    return extMatch[1];
  }
  const kind = detectGeneralDocFileKind(fileName, mimeType);
  const m = String(mimeType || '').toLowerCase();
  if (kind === 'pdf') return '.pdf';
  if (kind === 'word') {
    if (m.includes('opendocument.text')) return '.odt';
    if (m.includes('msword') && !m.includes('wordprocessingml')) return '.doc';
    return '.docx';
  }
  if (kind === 'excel') {
    if (m.includes('csv')) return '.csv';
    if (m.includes('opendocument.spreadsheet')) return '.ods';
    if (m.includes('ms-excel') && !m.includes('spreadsheetml')) return '.xls';
    return '.xlsx';
  }
  if (kind === 'ppt') {
    if (m.includes('opendocument.presentation')) return '.odp';
    if (m.includes('ms-powerpoint') && !m.includes('presentationml')) return '.ppt';
    return '.pptx';
  }
  if (kind === 'image') {
    if (m.includes('png')) return '.png';
    if (m.includes('webp')) return '.webp';
    return '.jpg';
  }
  if (m.includes('text/plain')) return '.txt';
  if (m.includes('zip')) return '.zip';
  return '';
}

export function getGeneralDocMimeFromName(fileName = '', fallbackMime = '') {
  const ext = getGeneralDocExt(fileName, fallbackMime);
  if (ext === '.pdf') return 'application/pdf';
  if (ext === '.docx') return 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  if (ext === '.doc') return 'application/msword';
  if (ext === '.odt') return 'application/vnd.oasis.opendocument.text';
  if (ext === '.rtf') return 'application/rtf';
  if (ext === '.xlsx') return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  if (ext === '.xls') return 'application/vnd.ms-excel';
  if (ext === '.csv') return 'text/csv';
  if (ext === '.tsv') return 'text/tab-separated-values';
  if (ext === '.ods') return 'application/vnd.oasis.opendocument.spreadsheet';
  if (ext === '.pptx') return 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
  if (ext === '.ppt') return 'application/vnd.ms-powerpoint';
  if (ext === '.odp') return 'application/vnd.oasis.opendocument.presentation';
  if (ext === '.png') return 'image/png';
  if (ext === '.jpg' || ext === '.jpeg') return 'image/jpeg';
  if (ext === '.webp') return 'image/webp';
  if (ext === '.gif') return 'image/gif';
  if (ext === '.bmp') return 'image/bmp';
  if (ext === '.svg') return 'image/svg+xml';
  if (ext === '.avif') return 'image/avif';
  if (ext === '.heic') return 'image/heic';
  if (ext === '.mp4') return 'video/mp4';
  if (ext === '.webm') return 'video/webm';
  if (ext === '.mov') return 'video/quicktime';
  if (ext === '.mkv') return 'video/x-matroska';
  if (ext === '.avi') return 'video/x-msvideo';
  if (ext === '.mp3') return 'audio/mpeg';
  if (ext === '.wav') return 'audio/wav';
  if (ext === '.ogg') return 'audio/ogg';
  if (ext === '.m4a') return 'audio/mp4';
  if (ext === '.txt' || ext === '.md' || ext === '.log') return 'text/plain';
  if (ext === '.html' || ext === '.htm') return 'text/html';
  if (ext === '.json') return 'application/json';
  if (ext === '.xml') return 'application/xml';
  if (ext === '.zip') return 'application/zip';
  if (ext === '.rar') return 'application/vnd.rar';
  if (ext === '.7z') return 'application/x-7z-compressed';
  if (ext === '.tar') return 'application/x-tar';
  if (ext === '.gz') return 'application/gzip';
  return fallbackMime || 'application/octet-stream';
}

export function getGeneralDocTypeMeta(fileKind = '', fileName = '') {
  const kind = ['pdf', 'word', 'excel', 'ppt', 'image', 'other', 'blocked'].includes(fileKind)
    ? fileKind
    : detectGeneralDocFileKind(fileName, '');
  const ext = getGeneralDocExt(fileName, '').replace('.', '').toUpperCase();
  if (kind === 'pdf') {
    return { kind: 'pdf', label: 'PDF', badgeClass: 'is-pdf', extLabel: ext || 'PDF' };
  }
  if (kind === 'word') {
    return { kind: 'word', label: 'Word', badgeClass: 'is-word', extLabel: ext || 'DOCX' };
  }
  if (kind === 'excel') {
    return { kind: 'excel', label: 'Excel', badgeClass: 'is-excel', extLabel: ext || 'XLSX' };
  }
  if (kind === 'ppt') {
    return { kind: 'ppt', label: 'PPT', badgeClass: 'is-ppt', extLabel: ext || 'PPTX' };
  }
  if (kind === 'image') {
    return { kind: 'image', label: 'Gambar', badgeClass: 'is-image', extLabel: ext || 'IMG' };
  }
  if (kind === 'blocked') {
    return { kind: 'blocked', label: 'Diblokir', badgeClass: 'is-blocked', extLabel: ext || 'BLOCKED' };
  }
  return { kind: 'other', label: 'Dokumen', badgeClass: 'is-other', extLabel: ext || 'FILE' };
}

export function formatGeneralDocCode({ sequenceNumber = 1, date = new Date(), prefix = 'DOK' } = {}) {
  const d = date instanceof Date && !Number.isNaN(date.getTime()) ? date : new Date();
  const seq = String(Math.max(1, Number(sequenceNumber) || 1)).padStart(3, '0');
  const roman = ROMAN_MONTHS[d.getMonth()] || 'I';
  const year = d.getFullYear();
  return `${prefix}-${seq}/${roman}/${year}`;
}

export function getNextGeneralDocSequence(list = [], year = new Date().getFullYear()) {
  const targetYear = String(year);
  const maxSeq = (Array.isArray(list) ? list : [])
    .filter(item => String(item?.year || '') === targetYear || !item?.year)
    .reduce((max, item) => Math.max(max, Number(item?.sequenceNumber) || 0), 0);
  return maxSeq + 1;
}

export function deriveGeneralDocTitle(fileName = '') {
  const base = String(fileName || '')
    .replace(/\.[^/.]+$/, '')
    .replace(/[_\-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  return base || 'Dokumen Sekolah';
}

export function normalizeGeneralDocTags(raw) {
  const arr = Array.isArray(raw)
    ? raw
    : String(raw || '').split(',');
  const out = [];
  const seen = new Set();
  for (const part of arr) {
    const clean = String(part || '').trim().replace(/\s+/g, ' ').slice(0, 32);
    if (!clean) continue;
    const key = clean.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    out.push(clean);
    if (out.length >= 10) break;
  }
  return out;
}

function damerauLevenshteinLocal(a, b) {
  const m = a.length;
  const n = b.length;
  if (m === 0) return n;
  if (n === 0) return m;
  const dp = Array.from({ length: m + 1 }, () => new Array(n + 1).fill(0));
  for (let i = 0; i <= m; i++) dp[i][0] = i;
  for (let j = 0; j <= n; j++) dp[0][j] = j;
  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      dp[i][j] = Math.min(dp[i - 1][j] + 1, dp[i][j - 1] + 1, dp[i - 1][j - 1] + cost);
      if (i > 1 && j > 1 && a[i - 1] === b[j - 2] && a[i - 2] === b[j - 1]) {
        dp[i][j] = Math.min(dp[i][j], dp[i - 2][j - 2] + cost);
      }
    }
  }
  return dp[m][n];
}

export function scoreGeneralDocMatch(item = {}, query = '') {
  const q = String(query || '').trim().toLowerCase();
  if (!q) return 1;

  const kode = String(item.kodeDokumen || '').toLowerCase();
  const judul = String(item.judul || '').toLowerCase();
  const fileName = String(item.fileName || '').toLowerCase();
  const folder = String(item.folder || '').toLowerCase();
  const kategori = String(item.kategori || '').toLowerCase();
  const tags = Array.isArray(item.tags) ? item.tags.join(' ').toLowerCase() : String(item.tags || '').toLowerCase();
  const catatan = String(item.catatan || '').toLowerCase();
  const createdBy = String(item.createdByName || item.createdBy || '').toLowerCase();
  const fileKind = String(item.fileKind || '').toLowerCase();

  const combined = `${kode} ${judul} ${fileName} ${folder} ${kategori} ${tags} ${catatan} ${createdBy} ${fileKind}`;
  if (combined.includes(q)) {
    if (kode.includes(q) || judul.includes(q)) return 100;
    return 82;
  }

  const tokens = q.split(/\s+/).filter(Boolean);
  const words = combined.split(/[\s\/.,\-_()]+/).filter(Boolean);
  let matched = 0;
  let scoreSum = 0;

  for (const tok of tokens) {
    let best = 0;
    for (const w of words) {
      if (w.includes(tok)) {
        best = 1;
        break;
      }
      const maxLen = Math.max(tok.length, w.length);
      if (maxLen >= 3) {
        const dist = damerauLevenshteinLocal(tok, w);
        const tol = tok.length <= 4 ? 1 : tok.length <= 8 ? 2 : 3;
        if (dist <= tol) {
          best = Math.max(best, 1 - dist / maxLen);
        }
      }
    }
    if (best >= 0.45) {
      matched += 1;
      scoreSum += best;
    }
  }

  if (matched === 0) return 0;
  return (matched / tokens.length) * 55 + scoreSum * 10;
}

export function filterAndSortGeneralDocs(list = [], {
  query = '',
  typeGroup = 'all',
  fileKind = 'all',
  kategori = 'all',
  folder = 'all',
  year = 'all',
  sortBy = 'newest'
} = {}) {
  const safeList = Array.isArray(list) ? list : [];
  const q = String(query || '').trim();
  const wantGroup = String(typeGroup || 'all').toLowerCase();
  const wantKind = String(fileKind || 'all').toLowerCase();
  const wantCat = String(kategori || 'all');
  const wantFolder = String(folder || 'all');
  const wantYear = String(year || 'all');

  const filtered = [];
  for (const item of safeList) {
    if (!item || !item.id) continue;
    if (wantGroup && wantGroup !== 'all') {
      const itemGroup = item.typeGroup || detectGeneralDocTypeGroup(item.fileName, item.mimeType, item.fileKind);
      if (itemGroup !== wantGroup) continue;
    }
    if (wantKind && wantKind !== 'all' && String(item.fileKind || '').toLowerCase() !== wantKind) continue;
    if (wantCat && wantCat !== 'all' && String(item.kategori || '') !== wantCat) continue;
    if (wantFolder && wantFolder !== 'all') {
      const itemFolder = String(item.folder || '').trim() || 'Umum';
      if (wantFolder === '__none__' ? Boolean(String(item.folder || '').trim()) : itemFolder !== wantFolder) continue;
    }
    if (wantYear && wantYear !== 'all' && String(item.year || '') !== wantYear) continue;

    if (q) {
      const score = scoreGeneralDocMatch(item, q);
      if (score <= 0) continue;
      filtered.push({ item, score });
    } else {
      filtered.push({ item, score: 1 });
    }
  }

  filtered.sort((a, b) => {
    if (q && b.score !== a.score) return b.score - a.score;
    const docA = a.item;
    const docB = b.item;
    if (sortBy === 'oldest') {
      return new Date(docA.uploadedAt || docA.createdAt || 0).getTime()
        - new Date(docB.uploadedAt || docB.createdAt || 0).getTime();
    }
    if (sortBy === 'title_asc') {
      return String(docA.judul || '').localeCompare(String(docB.judul || ''), 'id');
    }
    if (sortBy === 'size_desc') {
      return (Number(docB.fileSizeBytes) || 0) - (Number(docA.fileSizeBytes) || 0);
    }
    // newest
    const tDiff = new Date(docB.uploadedAt || docB.createdAt || 0).getTime()
      - new Date(docA.uploadedAt || docA.createdAt || 0).getTime();
    if (tDiff !== 0) return tDiff;
    return (Number(docB.sequenceNumber) || 0) - (Number(docA.sequenceNumber) || 0);
  });

  return filtered.map(entry => entry.item);
}

export function computeGeneralDocsStats(list = []) {
  const safeList = Array.isArray(list) ? list : [];
  let pdfCount = 0;
  let wordCount = 0;
  let excelCount = 0;
  let pptCount = 0;
  let imageCount = 0;
  let otherCount = 0;
  let totalBytes = 0;
  let driveSyncedCount = 0;
  const groupCounts = { documents: 0, images: 0, media: 0, archives: 0 };
  const folderSet = new Set();

  for (const item of safeList) {
    if (!item) continue;
    if (item.fileKind === 'pdf') pdfCount += 1;
    else if (item.fileKind === 'word') wordCount += 1;
    else if (item.fileKind === 'excel') excelCount += 1;
    else if (item.fileKind === 'ppt') pptCount += 1;
    else if (item.fileKind === 'image') imageCount += 1;
    else otherCount += 1;
    const grp = item.typeGroup || detectGeneralDocTypeGroup(item.fileName, item.mimeType, item.fileKind);
    if (groupCounts[grp] !== undefined) groupCounts[grp] += 1;
    else groupCounts.archives += 1;
    totalBytes += Number(item.fileSizeBytes) || 0;
    if (item.driveSynced) driveSyncedCount += 1;
    const f = String(item.folder || '').trim();
    if (f) folderSet.add(f);
  }

  return {
    total: safeList.length,
    pdfCount,
    wordCount,
    excelCount,
    pptCount,
    imageCount,
    otherCount,
    groupCounts,
    totalBytes,
    driveSyncedCount,
    folders: [...folderSet].sort((a, b) => a.localeCompare(b, 'id'))
  };
}

/**
 * Menghitung metrik pemakaian penyimpanan vs ruang kosong vs kapasitas total Gudang File (+ Surat Masuk),
 * mengutamakan kuota asli akun Google Drive tertaut bila tersedia (`liveDriveQuota`).
 */
export function computeStorageCapacityMetrics({
  generalDocs = [],
  incomingLetters = [],
  totalCapacityBytes = DEFAULT_STORAGE_CAPACITY_GB * BYTES_PER_GB,
  liveDriveQuota = null
} = {}) {
  const fallbackCap = DEFAULT_STORAGE_CAPACITY_GB * BYTES_PER_GB;
  const liveLimit = Number(liveDriveQuota?.limitBytes);
  const isLiveDriveQuota = Boolean(liveDriveQuota && Number.isFinite(liveLimit) && liveLimit > 0);
  const rawCap = isLiveDriveQuota ? liveLimit : Number(totalCapacityBytes);
  const safeTotalCap = Number.isFinite(rawCap) && rawCap > 0 ? rawCap : fallbackCap;

  const usedByGroupBytes = {
    documents: 0,
    images: 0,
    media: 0,
    archives: 0,
    incoming: 0,
    otherDrive: 0
  };

  let vaultUsedBytes = 0;
  for (const doc of Array.isArray(generalDocs) ? generalDocs : []) {
    if (!doc) continue;
    const sz = Math.max(0, Number(doc.fileSizeBytes) || 0);
    vaultUsedBytes += sz;
    const grp = doc.typeGroup || detectGeneralDocTypeGroup(doc.fileName, doc.mimeType, doc.fileKind);
    if (usedByGroupBytes[grp] !== undefined) usedByGroupBytes[grp] += sz;
    else usedByGroupBytes.archives += sz;
  }

  let incomingUsedBytes = 0;
  for (const inc of Array.isArray(incomingLetters) ? incomingLetters : []) {
    if (!inc) continue;
    const sz = Math.max(0, Number(inc.fileSizeBytes) || 0);
    incomingUsedBytes += sz;
  }
  usedByGroupBytes.incoming = incomingUsedBytes;

  const appUsedBytes = vaultUsedBytes + incomingUsedBytes;
  const liveUsedBytes = isLiveDriveQuota ? Math.max(0, Number(liveDriveQuota.usedBytes) || 0) : 0;
  const usedBytes = isLiveDriveQuota ? Math.max(liveUsedBytes, appUsedBytes) : appUsedBytes;
  const otherDriveUsedBytes = isLiveDriveQuota ? Math.max(0, usedBytes - appUsedBytes) : 0;
  usedByGroupBytes.otherDrive = otherDriveUsedBytes;

  const freeBytes = isLiveDriveQuota && Number.isFinite(Number(liveDriveQuota.freeBytes)) && liveUsedBytes >= appUsedBytes
    ? Math.max(0, Number(liveDriveQuota.freeBytes))
    : Math.max(0, safeTotalCap - usedBytes);
  const usedPercent = safeTotalCap > 0 ? Math.min(100, (usedBytes / safeTotalCap) * 100) : 0;
  const freePercent = Math.max(0, 100 - usedPercent);

  let usedPercentLabel = '0%';
  if (usedBytes > 0) {
    usedPercentLabel = usedPercent < 0.1
      ? '< 0.1%'
      : `${usedPercent.toFixed(usedPercent >= 10 ? 1 : 2)}%`;
  }

  let statusLevel = 'healthy';
  if (usedPercent >= 90) statusLevel = 'critical';
  else if (usedPercent >= 75) statusLevel = 'warning';

  const segmentsMeta = [
    { id: 'documents', label: 'Dokumen', colorClass: 'is-documents' },
    { id: 'images', label: 'Gambar & Foto', colorClass: 'is-images' },
    { id: 'media', label: 'Audio & Video', colorClass: 'is-media' },
    { id: 'archives', label: 'Arsip & Lain', colorClass: 'is-archives' },
    { id: 'incoming', label: 'Surat Masuk', colorClass: 'is-incoming' },
    { id: 'otherDrive', label: 'File Drive Lain', colorClass: 'is-other-drive' }
  ];
  const segments = segmentsMeta.map((seg) => {
    const bytes = usedByGroupBytes[seg.id] || 0;
    const pct = safeTotalCap > 0 ? Math.min(100, (bytes / safeTotalCap) * 100) : 0;
    return { ...seg, bytes, pct };
  });

  return {
    vaultUsedBytes,
    incomingUsedBytes,
    appUsedBytes,
    otherDriveUsedBytes,
    usedBytes,
    freeBytes,
    totalCapacityBytes: safeTotalCap,
    usedPercent,
    freePercent,
    usedPercentLabel,
    statusLevel,
    isLiveDriveQuota,
    driveAccountEmail: String(liveDriveQuota?.accountEmail || ''),
    quotaFetchedAt: String(liveDriveQuota?.fetchedAt || ''),
    usedByGroupBytes,
    segments
  };
}

/**
 * Menormalkan nama folder agar kompatibel 100% dengan `sanitizeFileSlug` pada Google Apps Script (`code.gs`).
 */
export function sanitizeDriveCompatibleFolderName(name = '', fallback = '') {
  const cleaned = String(name || fallback || '')
    .replace(/[^a-zA-Z0-9_\-\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .slice(0, 48)
    .trim();
  return cleaned || String(fallback || '');
}

/**
 * Menghasilkan nama folder penyimpanan sesuai pengelompokan jenis untuk langsung menjadi subfolder Drive di `05_Gudang_Dokumen/<Slug>`.
 */
export function buildAutoGroupedDriveFolderName({
  folder = '',
  typeGroup = 'documents',
  autoGroupByType = false
} = {}) {
  const baseClean = sanitizeDriveCompatibleFolderName(folder, '');
  const groupMeta = GENERAL_DOC_TYPE_GROUPS[typeGroup] || GENERAL_DOC_TYPE_GROUPS.archives;
  if (!autoGroupByType) {
    return baseClean;
  }
  if (!baseClean) {
    return groupMeta.defaultFolder;
  }
  const suffix = ` - ${groupMeta.shortSuffix}`;
  const trimmedBase = baseClean.slice(0, Math.max(8, 48 - suffix.length)).trim();
  return `${trimmedBase}${suffix}`;
}

/**
 * Menggabungkan folder kustom (termasuk folder kosong) dengan daftar dokumen aktual untuk menampilkan Folder Explorer + tautan Drive.
 */
export function buildGeneralDocFolderSummaries(docs = [], customFolders = []) {
  const map = new Map();

  const ensureEntry = (rawName, meta = {}) => {
    const cleanName = sanitizeDriveCompatibleFolderName(rawName, '');
    if (!cleanName) return null;
    const key = cleanName.toLowerCase();
    if (!map.has(key)) {
      map.set(key, {
        id: meta.id || `fld-${key.replace(/[^a-z0-9]+/g, '-')}`,
        name: cleanName,
        driveSlug: cleanName.replace(/\s+/g, '_'),
        group: meta.group || 'documents',
        kategori: meta.kategori || 'Umum / Lainnya',
        description: meta.description || '',
        color: meta.color || '',
        createdAt: meta.createdAt || '',
        driveFolderUrl: meta.driveFolderUrl || '',
        isCustom: Boolean(meta.isCustom),
        count: 0,
        totalBytes: 0,
        syncedCount: 0,
        byGroup: { documents: 0, images: 0, media: 0, archives: 0 },
        lastUploadedAt: ''
      });
    } else if (meta.isCustom) {
      const cur = map.get(key);
      cur.isCustom = true;
      if (meta.id) cur.id = meta.id;
      if (meta.group) cur.group = meta.group;
      if (meta.kategori) cur.kategori = meta.kategori;
      if (meta.description) cur.description = meta.description;
      if (meta.color) cur.color = meta.color;
      if (!cur.driveFolderUrl && meta.driveFolderUrl) cur.driveFolderUrl = meta.driveFolderUrl;
    }
    return map.get(key);
  };

  for (const cf of Array.isArray(customFolders) ? customFolders : []) {
    if (!cf || !cf.name) continue;
    ensureEntry(cf.name, { ...cf, isCustom: true });
  }

  for (const doc of Array.isArray(docs) ? docs : []) {
    if (!doc) continue;
    const fName = String(doc.folder || '').trim();
    if (!fName) continue;
    const entry = ensureEntry(fName, {
      kategori: doc.kategori || 'Umum / Lainnya',
      group: doc.typeGroup || detectGeneralDocTypeGroup(doc.fileName, doc.mimeType, doc.fileKind)
    });
    if (!entry) continue;
    entry.count += 1;
    entry.totalBytes += Number(doc.fileSizeBytes) || 0;
    if (doc.driveSynced) entry.syncedCount += 1;
    if (!entry.driveFolderUrl && doc.driveFolderUrl) {
      entry.driveFolderUrl = String(doc.driveFolderUrl).trim();
    }
    const grp = doc.typeGroup || detectGeneralDocTypeGroup(doc.fileName, doc.mimeType, doc.fileKind);
    if (entry.byGroup[grp] !== undefined) entry.byGroup[grp] += 1;
    else entry.byGroup.archives += 1;
    const upAt = String(doc.uploadedAt || doc.createdAt || '');
    if (upAt && (!entry.lastUploadedAt || upAt > entry.lastUploadedAt)) {
      entry.lastUploadedAt = upAt;
    }
  }

  return [...map.values()].sort((a, b) => a.name.localeCompare(b.name, 'id'));
}

export function base64ToUint8Array(base64 = '') {
  const clean = String(base64 || '').replace(/^data:[^;]+;base64,/, '').trim();
  if (!clean) return new Uint8Array(0);
  if (typeof atob === 'function') {
    const bin = atob(clean);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) {
      bytes[i] = bin.charCodeAt(i);
    }
    return bytes;
  }
  return new Uint8Array(Buffer.from(clean, 'base64'));
}

export async function readGeneralDocFileToBase64(fileOrBlob, { maxBytes = Infinity } = {}) {
  if (!fileOrBlob) throw new Error('Berkas belum dipilih.');
  const fileName = fileOrBlob.name || `dokumen_${Date.now()}`;
  const mimeType = getGeneralDocMimeFromName(fileName, fileOrBlob.type || '');
  const fileKind = detectGeneralDocFileKind(fileName, mimeType);
  if (fileKind === 'blocked') {
    throw new Error(`Format berkas eksekusi/skrip "${fileName}" diblokir demi keamanan.`);
  }
  const hasLimit = Number.isFinite(maxBytes) && maxBytes > 0;
  const sizeBytes = Number(fileOrBlob.size || 0);
  if (hasLimit && sizeBytes > maxBytes) {
    throw new Error(`Ukuran "${fileName}" (${formatGeneralDocSize(sizeBytes)}) melebihi batas ${formatGeneralDocSize(maxBytes)} per berkas.`);
  }
  const buf = typeof fileOrBlob.arrayBuffer === 'function'
    ? new Uint8Array(await fileOrBlob.arrayBuffer())
    : null;
  if (!buf) {
    throw new Error('Gagal membaca isi berkas dari browser.');
  }
  if (hasLimit && buf.byteLength > maxBytes) {
    throw new Error(`Ukuran "${fileName}" (${formatGeneralDocSize(buf.byteLength)}) melebihi batas ${formatGeneralDocSize(maxBytes)} per berkas.`);
  }
  const fileBase64 = uint8ArrayToBase64(buf);
  return {
    fileName,
    mimeType,
    fileKind,
    typeGroup: detectGeneralDocTypeGroup(fileName, mimeType, fileKind),
    fileSizeBytes: buf.byteLength,
    fileBase64
  };
}

const CATEGORY_KEYWORD_RULES = [
  {
    category: 'Akreditasi & Mutu',
    folderBase: 'Akreditasi & Mutu',
    keywords: ['akreditasi', 'mutu', 'bansm', 'ban-sm', 'eds', 'evaluasi diri', 'iso', 'audit', 'borang', 'instrumen', 'visi', 'misi', 'struktur organisasi']
  },
  {
    category: 'Kurikulum & RPP',
    folderBase: 'Kurikulum & RPP',
    keywords: ['kurikulum', 'rpp', 'modul ajar', 'silabus', 'prota', 'promes', 'atp', 'kosp', 'ktsp', 'jadwal pelajaran', 'kalender pendidikan', 'bahan ajar', 'lkpd', 'soal', 'ujian', 'asesmen', 'pts', 'pas', 'pat']
  },
  {
    category: 'Keuangan & BOS',
    folderBase: 'Keuangan & BOS',
    keywords: ['bos', 'bop', 'keuangan', 'anggaran', 'rkas', 'rapbs', 'lpj', 'spj', 'kwitansi', 'kuitansi', 'nota', 'faktur', 'pajak', 'rekening', 'gaji', 'honor', 'pembayaran', 'tagihan', 'dana']
  },
  {
    category: 'Kesiswaan & Nilai',
    folderBase: 'Kesiswaan & Nilai',
    keywords: ['siswa', 'peserta didik', 'ppdb', 'rapor', 'nilai', 'ijazah', 'skl', 'transkrip', 'absensi', 'kehadiran', 'ekstrakurikuler', 'osis', 'pramuka', 'beasiswa', 'kip', 'pip', 'mutasi', 'nisn', 'alumni']
  },
  {
    category: 'Kepegawaian / GTK',
    folderBase: 'Kepegawaian GTK',
    keywords: ['gtk', 'guru', 'pegawai', 'tendik', 'pengangkatan', 'nuptk', 'nip', 'sertifikasi', 'cuti', 'tugas', 'spt', 'sppd', 'kgb', 'pangkat', 'kinerja', 'pkg', 'ktp', 'npwp', 'yayasan']
  },
  {
    category: 'Sarana Prasarana',
    folderBase: 'Sarana Prasarana',
    keywords: ['sarpras', 'sarana', 'prasarana', 'inventaris', 'aset', 'barang', 'gedung', 'ruang', 'lab', 'komputer', 'perawatan', 'rehab', 'pengadaan', 'tanah', 'bangunan']
  },
  {
    category: 'Laporan & Kegiatan',
    folderBase: 'Laporan & Kegiatan',
    keywords: ['laporan', 'kegiatan', 'proposal', 'dokumentasi', 'acara', 'rapat', 'notulen', 'berita acara', 'lomba', 'upacara', 'kunjungan', 'pkl', 'prakerin', 'studi']
  }
];

function normalizeFolderMatchText(value = '') {
  return String(value || '')
    .toLowerCase()
    .replace(/[^a-z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Mendeteksi kategori dokumen otomatis dari daftar nama berkas / judul / path relatif.
 */
export function detectGeneralDocCategory(files = []) {
  const list = Array.isArray(files) ? files : [files];
  const combinedText = list
    .map((f) => `${f?.name || f?.fileName || ''} ${f?.title || ''} ${f?.webkitRelativePath || ''}`)
    .join(' ')
    .toLowerCase()
    .replace(/[_-]+/g, ' ');

  let bestCategory = 'Umum / Lainnya';
  let bestScore = 0;

  for (const rule of CATEGORY_KEYWORD_RULES) {
    let score = 0;
    for (const kw of rule.keywords) {
      if (combinedText.includes(kw)) {
        score += kw.includes(' ') ? 2 : 1;
      }
    }
    if (score > bestScore) {
      bestScore = score;
      bestCategory = rule.category;
    }
  }

  return bestCategory;
}

/**
 * Memilih kategori & folder yang paling sesuai:
 * - Jika ada folder existing yang cocok, gunakan nama folder yang sudah ada.
 * - Jika belum ada yang cocok, buat nama folder baru yang rapi sesuai kategori & tahun.
 */
export function suggestCategoryAndFolderForFiles(files = [], existingFolders = [], year = new Date().getFullYear()) {
  const list = Array.isArray(files) ? files : [files];
  const category = detectGeneralDocCategory(list);
  const cleanYear = String(year || new Date().getFullYear()).trim() || String(new Date().getFullYear());
  const folderNames = (Array.isArray(existingFolders) ? existingFolders : [])
    .map((f) => (typeof f === 'string' ? f : f?.name))
    .map((s) => String(s || '').trim())
    .filter(Boolean);

  // 1. Jika user mengunggah 1 folder lokal (webkitRelativePath), cek kecocokan nama folder lokal dengan folder existing
  const relDirs = list
    .map((f) => String(f?.webkitRelativePath || '').split('/').filter(Boolean))
    .filter((parts) => parts.length >= 2)
    .map((parts) => parts[0].trim());
  const uniqueRelDir = relDirs.length > 0 && new Set(relDirs.map(d => d.toLowerCase())).size === 1
    ? relDirs[0]
    : '';

  if (uniqueRelDir) {
    const normRel = normalizeFolderMatchText(uniqueRelDir);
    const matchedRel = folderNames.find((fn) => normalizeFolderMatchText(fn) === normRel);
    if (matchedRel) {
      return { category, folder: matchedRel, isExistingFolder: true };
    }
  }

  // 2. Cek kecocokan folder existing dengan kategori yang terdeteksi
  const rule = CATEGORY_KEYWORD_RULES.find((r) => r.category === category);
  if (rule) {
    const ruleBaseNorm = normalizeFolderMatchText(rule.folderBase);
    const matchedExisting = folderNames.find((fn) => {
      const fnNorm = normalizeFolderMatchText(fn);
      if (!fnNorm) return false;
      if (fnNorm.includes(ruleBaseNorm) || ruleBaseNorm.includes(fnNorm)) return true;
      return rule.keywords.some((kw) => kw.length >= 3 && fnNorm.includes(kw));
    });
    if (matchedExisting) {
      return { category, folder: matchedExisting, isExistingFolder: true };
    }
    return {
      category,
      folder: `${rule.folderBase} ${cleanYear}`,
      isExistingFolder: false
    };
  }

  // 3. Fallback untuk kategori Umum / Lainnya
  const matchedGeneral = folderNames.find((fn) => {
    const fnNorm = normalizeFolderMatchText(fn);
    return fnNorm.includes('umum') || fnNorm.includes('lainnya') || fnNorm.includes('arsip');
  });
  if (matchedGeneral) {
    return { category, folder: matchedGeneral, isExistingFolder: true };
  }
  return {
    category,
    folder: `Arsip Umum ${cleanYear}`,
    isExistingFolder: false
  };
}

/**
 * Mengenali kategori apa yang direpresentasikan oleh sebuah nama folder.
 */
export function detectFolderCategory(folderName = '') {
  const clean = String(folderName || '').split('/')[0].trim();
  if (!clean) return '';
  return detectGeneralDocCategory([{ name: clean }]);
}

/**
 * Memindai seluruh dokumen di Gudang File untuk mendeteksi anomali:
 * 1. Berkas belum memiliki folder atau berada di folder kategori yang tidak sesuai isinya.
 * 2. Kategori berkas tidak sesuai dengan isi/judul dokumen.
 * 3. Nama berkas belum terstandar (kecuali file .zip).
 * Mengembalikan rencana perbaikan yang siap ditinjau & disetujui pengguna.
 */
export function scanGeneralDocsAnomalies(allDocs = [], existingFolders = [], defaultYear = new Date().getFullYear()) {
  const docs = Array.isArray(allDocs) ? allDocs : [];
  const baseFolderNames = (Array.isArray(existingFolders) ? existingFolders : [])
    .map((f) => (typeof f === 'string' ? f : f?.name))
    .map((s) => String(s || '').split('/')[0].trim())
    .filter(Boolean);
  const uniqueFolders = Array.from(new Set(baseFolderNames));

  const anomalies = [];
  const newFoldersSet = new Set();

  for (const doc of docs) {
    if (!doc || !doc.id) continue;
    const year = String(doc.year || defaultYear || new Date().getFullYear()).trim() || String(defaultYear || new Date().getFullYear());
    const docMetaProxy = {
      name: doc.fileName || '',
      title: `${doc.judul || ''} ${doc.tags ? (Array.isArray(doc.tags) ? doc.tags.join(' ') : doc.tags) : ''} ${doc.catatan || ''}`
    };

    const detectedCat = detectGeneralDocCategory([docMetaProxy]);
    const currentCat = String(doc.kategori || 'Umum / Lainnya').trim() || 'Umum / Lainnya';
    const currentFolder = String(doc.folder || '').trim();
    const currentFolderBase = currentFolder.split('/')[0].trim();
    const currentFolderCat = currentFolderBase ? detectFolderCategory(currentFolderBase) : '';

    const suggestion = suggestCategoryAndFolderForFiles([docMetaProxy], uniqueFolders, year);

    const renameRes = autoRenameGeneralDocFile(doc.fileName || '', {
      mimeType: doc.mimeType || '',
      fileKind: doc.fileKind || '',
      title: doc.judul || '',
      enabled: true
    });

    const reasons = [];
    const issueTypes = [];

    let recommendedCategory = currentCat;
    let recommendedFolder = currentFolder;
    let recommendedFileName = doc.fileName || '';
    let willCreateFolder = false;

    // 1. Cek kesesuaian Kategori
    if (detectedCat !== 'Umum / Lainnya' && currentCat !== detectedCat) {
      issueTypes.push('wrong_category');
      reasons.push(`Kategori kurang sesuai ("${currentCat}" → "${detectedCat}")`);
      recommendedCategory = detectedCat;
    }

    // 2. Cek kesesuaian Folder
    const isMissingFolder = !currentFolderBase;
    const isMismatchedFolder = Boolean(
      currentFolderBase &&
      detectedCat !== 'Umum / Lainnya' &&
      currentFolderCat &&
      currentFolderCat !== 'Umum / Lainnya' &&
      currentFolderCat !== detectedCat
    );

    if (isMissingFolder || isMismatchedFolder) {
      issueTypes.push('wrong_folder');
      if (isMissingFolder) {
        reasons.push('Belum ditempatkan ke dalam folder penyimpanan');
      } else {
        reasons.push(`Isi dokumen (${detectedCat}) tidak sesuai dengan folder "${currentFolder}"`);
      }
      recommendedFolder = suggestion.folder;
      willCreateFolder = !suggestion.isExistingFolder;
      if (willCreateFolder && recommendedFolder) {
        newFoldersSet.add(recommendedFolder);
      }
    }

    // 3. Cek kerapian Nama File (kecuali ZIP)
    if (!renameRes.skippedZip && renameRes.wasRenamed && renameRes.fileName && renameRes.fileName !== doc.fileName) {
      issueTypes.push('unclean_filename');
      reasons.push(`Nama berkas belum rapi ("${doc.fileName}" → "${renameRes.fileName}")`);
      recommendedFileName = renameRes.fileName;
    }

    if (issueTypes.length > 0) {
      anomalies.push({
        docId: doc.id,
        doc,
        issueTypes,
        reasons,
        detectedCategory: detectedCat,
        currentCategory: currentCat,
        currentFolder,
        currentFileName: doc.fileName || '',
        recommendedCategory,
        recommendedFolder,
        recommendedFileName,
        willCreateFolder
      });
    }
  }

  return {
    totalScanned: docs.length,
    anomalyCount: anomalies.length,
    newFoldersToCreate: Array.from(newFoldersSet),
    anomalies
  };
}
