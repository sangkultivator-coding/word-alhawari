/**
 * certAiCopilot.js — Mesin AI Cerdas & Paste-to-Mail-Merge untuk CertiPro Mode AI
 *
 * Fitur utama:
 * 1. Memahami bahasa sehari-hari / awam (termasuk typo & istilah non-teknis)
 *    untuk membuat sertifikat dari 0 maupun mengedit bagian tertentu secara presisi.
 * 2. Paste-to-Mail-Merge instan tanpa upload Excel: mendukung daftar baris baru,
 *    bernomor, bullet WhatsApp, TSV/CSV dari Excel/Sheets, maupun kalimat inline.
 * 3. Integrasi penuh dengan Gudang API (`callAiApi`) + fallback NLU lokal deterministik
 *    yang kuat sehingga selalu bekerja cepat, akurat, dan aman untuk Undo/Redo.
 */

import { callAiApi, cleanJsonOutput } from '../ai/client.js';
import { DEFAULT_SCHOOL_PROFILE } from './schoolProfile.js';
import { ensureLayerOrder, getObjectRef } from './certCanvasEngine.js';
import {
  CERTIFICATE_ASSET_LIBRARY,
  CERTIFICATE_BG_PATTERNS,
  CERTIFICATE_BG_PRESETS,
  CERTIFICATE_FONTS,
  CERTIFICATE_FRAME_FINISHES,
  CERTIFICATE_FRAME_PRESETS,
  CERTIFICATE_FRAME_STYLES,
  CERTIFICATE_FRAME_TEXTURES,
  CERTIFICATE_TEMPLATES,
  CERTIFICATE_TEXT_EFFECTS,
  buildConfigFromTemplate,
  createCertificateImageElement,
  createDefaultBackPageConfig,
  createDefaultCertificateElements,
  getCertificateTemplateById
} from './certificates.js';

// ============================================================================
// 1. KAMUS WARNA, FONT, EFEK, ELEMEN & SINONIM BAHASA SEHARI-HARI
// ============================================================================

export const CASUAL_COLOR_MAP = Object.freeze([
  { keys: ['emas muda', 'sampanye', 'champagne', 'gold muda', 'kuning gading'], hex: '#d4af37', label: 'Emas Sampanye' },
  { keys: ['rose gold', 'mawar emas', 'pink emas'], hex: '#b76e79', label: 'Rose Gold' },
  { keys: ['emas', 'gold', 'keemasan', 'kuning emas'], hex: '#b8860b', label: 'Emas Mewah' },
  { keys: ['hijau tua', 'emerald tua', 'hijau gelap', 'hijau botol'], hex: '#064e3b', label: 'Hijau Zamrud Tua' },
  { keys: ['hijau islami', 'hijau zamrud', 'zamrud', 'emerald', 'hijau'], hex: '#0f5c44', label: 'Hijau Zamrud' },
  { keys: ['hijau muda', 'sage', 'mint', 'hijau daun', 'hijau pastel'], hex: '#2f7d57', label: 'Hijau Sage' },
  { keys: ['biru tua', 'navy', 'biru dongker', 'dongker', 'biru gelap', 'royal navy'], hex: '#1e3a5f', label: 'Biru Navy' },
  { keys: ['biru royal', 'biru elegan', 'biru tua', 'biru'], hex: '#1d4ed8', label: 'Biru Royal' },
  { keys: ['biru muda', 'biru langit', 'sky blue', 'biru cerah'], hex: '#0284c7', label: 'Biru Langit' },
  { keys: ['toska', 'tosca', 'teal', 'pirus', 'biru hijau'], hex: '#0f766e', label: 'Toska Elegan' },
  { keys: ['marun', 'maroon', 'merah tua', 'merah hati', 'burgundy', 'crimson'], hex: '#881337', label: 'Merah Marun' },
  { keys: ['merah', 'red', 'merah terang'], hex: '#b91c1c', label: 'Merah Tegas' },
  { keys: ['ungu', 'violet', 'purple', 'lavender'], hex: '#5b21b6', label: 'Ungu Royal' },
  { keys: ['coklat', 'cokelat', 'sogan', 'batik', 'kayu', 'tembaga', 'bronze', 'perunggu'], hex: '#784421', label: 'Cokelat Sogan' },
  { keys: ['oranye', 'orange', 'jingga', 'amber'], hex: '#c2410c', label: 'Oranye Hangat' },
  { keys: ['kuning', 'yellow'], hex: '#ca8a04', label: 'Kuning Emas' },
  { keys: ['pink', 'merah muda', 'rose', 'mawar'], hex: '#be185d', label: 'Merah Muda' },
  { keys: ['hitam', 'black', 'gelap', 'obsidian', 'dark'], hex: '#111827', label: 'Hitam Obsidian' },
  { keys: ['putih', 'white', 'bersih', 'polos putih'], hex: '#ffffff', label: 'Putih Bersih' },
  { keys: ['krem', 'cream', 'gading', 'ivory', 'hangat'], hex: '#faf3e0', label: 'Krem Gading' },
  { keys: ['abu', 'abu-abu', 'grey', 'gray', 'slate'], hex: '#475569', label: 'Abu Elegan' },
  { keys: ['perak', 'silver', 'platinum'], hex: '#94a3b8', label: 'Perak Platinum' }
]);

const ELEMENT_LABEL_ID = Object.freeze({
  headerFoundation: 'Nama Yayasan',
  headerSchool: 'Nama Sekolah / Lembaga',
  headerAddress: 'Alamat Instansi',
  title: 'Judul Sertifikat',
  nomor: 'Nomor Sertifikat',
  subtitle: 'Teks "Diberikan kepada"',
  recipientName: 'Nama Penerima',
  preRoleText: 'Teks Pengantar Predikat',
  roleBadge: 'Predikat / Juara',
  bodyText: 'Isi / Deskripsi Sertifikat',
  sigDate: 'Tanggal & Tempat TTD',
  sigTitle: 'Jabatan Penandatangan',
  sigName: 'Nama Penandatangan',
  sigNip: 'NIP / Identitas Pejabat',
  sigImage: 'Gambar Tanda Tangan',
  logoLeft: 'Logo Kiri',
  logoRight: 'Logo Kanan',
  qrBlock: 'Cap Legal QR Asli'
});

const ROLE_HINT_RE = /\b(juara(\s+(i{1,3}|iv|v|vi|1|2|3|4|5|harapan(\s*\d|i{1,3})?|umum|favorit|utama|terbaik))?|peringkat\s*\w+|peserta(\s+terbaik|\s+aktif)?|panitia(\s+\w+)?|narasumber|pemateri|pembicara|moderator|pembina|mentor|instruktur|pelatih|wisudawan(\s+terbaik)?|lulus(\s+\w+)?|kompeten(\s+\w+)?|sangat\s+baik|baik\s+sekali|terbaik|teladan|berprestasi|ketua(\s+\w+)?|sekretaris|bendahara|anggota|relawan|volunteer|finalis|medali\s+(emas|perak|perunggu)|cum\s*laude|hafidz|hafidzah|tahfidz(\s+\d+\s*juz)?)\b/i;

const EXTRA_HINT_RE = /\b(kelas\s+\w+|kls\.?\s*\w+|(x|xi|xii|vii|viii|ix)\s+[a-z0-9\-]+|(smk|smp|sma|mts|ma|sd|mi|sdn|smpn|sman|smkn|universitas|politeknik|instansi|pt\.?|cv\.?|yayasan)\b|(tkj|rpl|dkv|akl|otkp|bdp|tbsm|tkr|ipa|ips|mipa)\b|\d+\s*juz)/i;

const NOMOR_HINT_RE = /^(\d{2,4}(\.\d+)?\/[A-Za-z0-9.\-\/]+|no\.?\s*[:#]?\s*[A-Za-z0-9.\-\/]{4,}|sert[\-\/][A-Za-z0-9.\-\/]+)$/i;

const PREAMBLE_LINE_RE = /^(tolong|mohon|buat|buatkan|bikinkan|bikin|cetak|generate|mail\s*merge|massal|daftar|list|berikut|ini\s+daftar|peserta\s*:|nama\s*peserta\s*:|nama-nama|untuk\s+daftar|terima\s*kasih|makasih|thanks|nb:|catatan:|catatan\s*:)/i;

// ============================================================================
// 2. SMART PASTE-TO-MAIL-MERGE PARSER (TANPA UPLOAD EXCEL)
// ============================================================================

function looksLikeHeaderRow(cells = []) {
  if (!Array.isArray(cells) || cells.length === 0) return false;
  const joined = cells.map(c => String(c || '').trim().toLowerCase());
  const headerKeywords = /^(no\.?|nomor|nama(\s+lengkap|\s+peserta|\s+siswa|\s+penerima)?|predikat|juara|peran|role|sebagai|status|prestasi|kelas|jurusan|asal|sekolah|instansi|unit|keterangan|nomor\s*sertifikat|no\.?\s*sertifikat)$/;
  const matches = joined.filter(c => headerKeywords.test(c)).length;
  return matches >= Math.min(2, joined.length) || (joined.length === 1 && /^nama(\s+lengkap|\s+peserta|\s+siswa)?$/.test(joined[0]));
}

function cleanPersonName(raw = '') {
  let s = String(raw || '').trim();
  // Hapus penomoran di depan: "1.", "1)", "01 -", "-", "•", "*", "▪", "✅"
  s = s.replace(/^\s*(?:\d{1,4}\s*[\.\)\-:]\s*|[•●▪▫◦▸►➤\-–—*✅☑✔]+\s+)/u, '').trim();
  // Hapus tanda kutip pembungkus
  s = s.replace(/^["'“”]+|["'“”]+$/g, '').trim();
  // Hapus prefix "Nama:" jika ada
  s = s.replace(/^nama\s*[:\-]\s*/i, '').trim();
  return s;
}

function isLikelyPersonName(str = '') {
  const s = String(str || '').trim();
  if (!s || s.length < 2 || s.length > 90) return false;
  if (/^\d+$/.test(s)) return false;
  if (PREAMBLE_LINE_RE.test(s)) return false;
  if (/^(warna|latar|background|bingkai|border|font|huruf|ukuran|geser|pindah|ubah|ganti|tambah|hapus|hilangkan|tema|nuansa|mode|portrait|landscape|a4|f4|a5|naik|turun|gedein|kecilin|perbesar|perkecil|kasih|beri|pasang|aktifkan|matikan|halaman|materi|transkrip|efek|tebal|miring|rata|tengah)\b/i.test(s)) {
    return false;
  }
  if (/\b(hurufnya|namanya|ukurannya|warnanya|efek\s+emas|halaman\s+belakang|\d+\s*jp\b|nilai\s+\d+)\b/i.test(s)) {
    return false;
  }
  const letters = (s.match(/[A-Za-zÀ-ÖØ-öø-ÿ]/g) || []).length;
  if (letters < 2) return false;
  const words = s.split(/\s+/).filter(Boolean);
  if (words.length > 9) return false;
  return true;
}

function parseParticipantLine(rawLine = '') {
  const line = String(rawLine || '').trim();
  if (!line || line.length < 2) return null;

  // Cek apakah baris diawali nomor/bullet
  const hadListPrefix = /^\s*(?:\d{1,4}\s*[\.\)\-:]\s*|[•●▪▫◦▸►➤\-–—*✅☑✔]+\s+)/u.test(line);
  let body = cleanPersonName(line);
  if (!body) return null;

  let name = '';
  let role = '';
  let extra = '';
  let nomor = '';

  // 1. Cek delimiter kuat: Tab, Pipe, Semicolon
  let parts = null;
  if (body.includes('\t')) {
    parts = body.split('\t').map(p => p.trim()).filter(Boolean);
  } else if (body.includes('|')) {
    parts = body.split('|').map(p => p.trim()).filter(Boolean);
  } else if (body.includes(';')) {
    parts = body.split(';').map(p => p.trim()).filter(Boolean);
  } else if (/\s+[-–—]\s+/.test(body)) {
    parts = body.split(/\s+[-–—]\s+/).map(p => p.trim()).filter(Boolean);
  } else if (body.includes(',')) {
    const commaParts = body.split(',').map(p => p.trim()).filter(Boolean);
    // Hati-hati dengan gelar seperti "Ahmad Fauzi, S.Pd." (gelar pendek dengan titik)
    const isAcademicTitleOnly = commaParts.length === 2 && /^(S\.|M\.|Dr\.|H\.|Hj\.|Ir\.|A\.Md|Ph\.D|Lc\.|Gr\.)/i.test(commaParts[1]);
    if (!isAcademicTitleOnly && commaParts.length >= 2) {
      parts = commaParts;
    }
  }

  if (parts && parts.length >= 2) {
    // Jika kolom pertama hanya angka urut (mis. dari Excel "1\tAhmad Fauzi\tJuara 1")
    if (/^\d{1,4}\.?$/.test(parts[0]) && parts.length >= 2) {
      parts = parts.slice(1);
    }
    name = cleanPersonName(parts[0]);
    const rest = parts.slice(1);
    for (const token of rest) {
      if (!nomor && NOMOR_HINT_RE.test(token)) {
        nomor = token.replace(/^no\.?\s*[:#]?\s*/i, '').trim();
      } else if (!role && ROLE_HINT_RE.test(token)) {
        role = token;
      } else if (!extra && EXTRA_HINT_RE.test(token)) {
        extra = token;
      } else if (!role) {
        role = token;
      } else if (!extra) {
        extra = token;
      } else if (!nomor) {
        nomor = token;
      }
    }
  } else {
    // Cek pola kurung: "Ahmad Fauzi (Juara 1)" atau "Ahmad Fauzi (Juara 1 - XI TKJ 1)"
    const parenMatch = body.match(/^(.+?)\s*\(([^()]{2,80})\)\s*$/);
    if (parenMatch) {
      name = cleanPersonName(parenMatch[1]);
      const inside = parenMatch[2].trim();
      const subParts = inside.split(/\s*[-–—,;|/]\s*/).map(p => p.trim()).filter(Boolean);
      for (const sp of subParts) {
        if (!nomor && NOMOR_HINT_RE.test(sp)) nomor = sp;
        else if (!role && ROLE_HINT_RE.test(sp)) role = sp;
        else if (!extra && EXTRA_HINT_RE.test(sp)) extra = sp;
        else if (!role) role = sp;
        else if (!extra) extra = sp;
      }
    } else {
      name = body;
    }
  }

  if (!isLikelyPersonName(name)) return null;
  return { name, role, extra, nomor, hadListPrefix };
}

function parseInlineParticipantList(rawText = '') {
  // Tangkap pola: "buatkan massal untuk Ahmad Fauzi (Juara 1), Siti Aisyah (Juara 2), dan Budi Santoso (Juara 3)"
  // atau "daftar nama: Ahmad Fauzi, Siti Aisyah, Budi Santoso"
  const trigger = rawText.match(/\b(?:daftar\s+(?:nama|peserta)|peserta(?:nya)?\s*[:\-]|nama-nama(?:\s+peserta)?|massal\s+untuk|mail\s*merge\s+untuk|buatkan(?:\s+sertifikat|\s+massal)?\s+untuk)\s*[:\-]?\s*([^\n]+)$/i);
  if (!trigger || !trigger[1]) return null;
  const tail = trigger[1].trim().replace(/[.?!]+$/, '');
  // Pisahkan dengan koma, titik koma, atau " dan "
  const rawTokens = tail
    .replace(/\s+dan\s+/gi, ', ')
    .split(/[,;]+/)
    .map(t => t.trim())
    .filter(Boolean);
  if (rawTokens.length < 2) return null;

  const parsed = [];
  for (const tok of rawTokens) {
    const p = parseParticipantLine(tok);
    if (p) parsed.push(p);
  }
  if (parsed.length < 2) return null;

  const promptWithoutList = rawText.slice(0, trigger.index).trim();
  return { parsed, promptWithoutList };
}

/**
 * Mem-parse teks tempelan (paste) dari chat AI menjadi data Mail Merge siap pakai
 * tanpa perlu mengunggah file Excel.
 *
 * @param {string} rawText
 * @returns {{
 *   detected: boolean,
 *   count: number,
 *   headers: string[],
 *   rows: Array<Record<string,string>>,
 *   mapping: { nameCol: string, roleCol: string, extraCol: string, nomorCol: string },
 *   promptWithoutList: string,
 *   previewNames: string[]
 * }}
 */
export function parsePastedParticipantsText(rawText = '') {
  const empty = {
    detected: false,
    count: 0,
    headers: [],
    rows: [],
    mapping: { nameCol: '', roleCol: '', extraCol: '', nomorCol: '' },
    promptWithoutList: String(rawText || '').trim(),
    previewNames: []
  };

  const text = String(rawText || '').replace(/\r\n/g, '\n').trim();
  if (!text) return empty;

  const lines = text.split('\n').map(l => l.trim()).filter(Boolean);

  // Kasus A: Multi-line (2 baris atau lebih)
  if (lines.length >= 2) {
    // Cek apakah ini paste langsung dari Excel/Sheets (Tab-separated)
    const tabLines = lines.filter(l => l.includes('\t'));
    if (tabLines.length >= 2) {
      const matrix = tabLines.map(l => l.split('\t').map(c => c.trim()));
      const hasHeader = looksLikeHeaderRow(matrix[0]);
      const dataMatrix = hasHeader ? matrix.slice(1) : matrix;
      const nonTabPromptLines = lines.filter(l => !l.includes('\t'));

      let headers;
      let rows;
      let mapping;
      if (hasHeader) {
        headers = matrix[0].map((h, i) => h || `Kolom ${i + 1}`);
        rows = dataMatrix
          .filter(r => r.some(Boolean))
          .map(r => {
            const obj = {};
            headers.forEach((h, idx) => { obj[h] = r[idx] || ''; });
            return obj;
          });
        const findCol = (re) => headers.find(h => re.test(h)) || '';
        mapping = {
          nameCol: findCol(/nama|peserta|siswa|penerima/i) || headers.find(h => !/^no\.?$/i.test(h)) || headers[0],
          roleCol: findCol(/predikat|juara|peran|role|sebagai|status|prestasi/i),
          extraCol: findCol(/kelas|jurusan|asal|sekolah|instansi|unit|keterangan/i),
          nomorCol: findCol(/nomor.*sert|no\.?\s*sert/i)
        };
      } else {
        const parsedList = tabLines.map(parseParticipantLine).filter(Boolean);
        if (parsedList.length >= 2) {
          return finalizeParticipantResult(parsedList, nonTabPromptLines.join('\n').trim());
        }
        return empty;
      }

      if (rows.length >= 1) {
        return {
          detected: true,
          count: rows.length,
          headers,
          rows,
          mapping,
          promptWithoutList: nonTabPromptLines.join('\n').trim(),
          previewNames: rows.slice(0, 6).map(r => r[mapping.nameCol] || '').filter(Boolean)
        };
      }
    }

    // Cek daftar multi-baris biasa (bernomor, bullet, koma, strip, atau nama per baris)
    const parsedItems = [];
    const instructionLines = [];
    let listStarted = false;

    for (let i = 0; i < lines.length; i++) {
      const ln = lines[i];
      // Lewati baris header tabel CSV/pipe/semicolon
      if (i === 0 || !listStarted) {
        const cells = ln.split(/[;|,]/).map(c => c.trim());
        if (cells.length >= 2 && looksLikeHeaderRow(cells)) {
          listStarted = true;
          continue;
        }
      }

      const hasExplicitCommandCue = !listStarted && (
        PREAMBLE_LINE_RE.test(ln) ||
        /\b(sertifikat|piagam|syahadah|template|desain|warna|bingkai|latar|background|buat|buatkan|ubah|ganti|geser|portrait|landscape)\b/i.test(ln)
      );

      if (hasExplicitCommandCue && !/^\s*(?:\d{1,4}\s*[\.\)\-:]|[•●▪\-*])\s+/.test(ln)) {
        instructionLines.push(ln);
        continue;
      }

      const item = parseParticipantLine(ln);
      if (item) {
        parsedItems.push(item);
        listStarted = true;
      } else {
        instructionLines.push(ln);
      }
    }

    // Minimal 2 peserta terdeteksi agar tidak salah mengira instruksi 2 baris biasa sebagai daftar nama
    const allHavePrefixOrDelim = parsedItems.filter(p => p.hadListPrefix || p.role || p.extra || p.nomor).length;
    const explicitBatchCue = /\b(daftar|list|massal|mail\s*merge|peserta|nama-nama|penerima|buatkan\s+untuk|generate|excel)\b/i.test(text);

    if (parsedItems.length >= 2 && (allHavePrefixOrDelim >= 2 || explicitBatchCue || parsedItems.length >= 3)) {
      return finalizeParticipantResult(parsedItems, instructionLines.join('\n').trim());
    }
  }

  // Kasus B: Satu baris / kalimat inline (mis. "buatkan massal untuk Ahmad Fauzi (Juara 1), Siti Aisyah (Juara 2), Budi Santoso (Juara 3)")
  const inlineHit = parseInlineParticipantList(text);
  if (inlineHit && inlineHit.parsed.length >= 2) {
    return finalizeParticipantResult(inlineHit.parsed, inlineHit.promptWithoutList);
  }

  return empty;
}

function finalizeParticipantResult(parsedList = [], promptWithoutList = '') {
  const hasRole = parsedList.some(p => p.role);
  const hasExtra = parsedList.some(p => p.extra);
  const hasNomor = parsedList.some(p => p.nomor);

  const headers = ['Nama'];
  if (hasRole) headers.push('Predikat');
  if (hasExtra) headers.push('Kelas / Asal');
  if (hasNomor) headers.push('Nomor Sertifikat');

  const rows = parsedList.map(p => {
    const r = { Nama: p.name };
    if (hasRole) r.Predikat = p.role || '';
    if (hasExtra) r['Kelas / Asal'] = p.extra || '';
    if (hasNomor) r['Nomor Sertifikat'] = p.nomor || '';
    return r;
  });

  return {
    detected: true,
    count: rows.length,
    headers,
    rows,
    mapping: {
      nameCol: 'Nama',
      roleCol: hasRole ? 'Predikat' : '',
      extraCol: hasExtra ? 'Kelas / Asal' : '',
      nomorCol: hasNomor ? 'Nomor Sertifikat' : ''
    },
    promptWithoutList: String(promptWithoutList || '').trim(),
    previewNames: parsedList.slice(0, 6).map(p => p.name)
  };
}

// ============================================================================
// 3. PENCARI ASET, WARNA, TEMA, BINGKAI & RESOLVER BAHASA SEHARI-HARI
// ============================================================================

const ASSET_SYNONYM_GROUPS = [
  { trigger: /\b(piala|trophy|trofi|juara)\b/i, query: ['piala', 'trophy'], slot: 'side-accent' },
  { trigger: /\b(medali|medal|kalung\s+juara)\b/i, query: ['medali', 'medal'], slot: 'side-accent' },
  { trigger: /\b(mahkota|crown|raja|kerajaan)\b/i, query: ['mahkota', 'crown'], slot: 'top-ornament' },
  { trigger: /\b(pita|ribbon|banner|spanduk)\b/i, query: ['pita', 'banner', 'ribbon'], slot: 'ribbon' },
  { trigger: /\b(masjid|kubah|islami|bulan\s*sabit|kaligrafi|mihrab|quran|tahfidz)\b/i, query: ['masjid', 'kubah', 'islami', 'kaligrafi', 'sabit', 'mihrab'], slot: 'top-ornament' },
  { trigger: /\b(batik|kawung|mega\s*mendung|parang|nusantara|wayang|gunungan|garuda)\b/i, query: ['batik', 'kawung', 'mega', 'gunungan', 'nusantara', 'garuda'], slot: 'corner-pair' },
  { trigger: /\b(bunga|daun|floral|botani|ranting|teratai|mawar|melati|tanaman|laurel|padi)\b/i, query: ['bunga', 'daun', 'floral', 'botani', 'laurel', 'teratai', 'ranting'], slot: 'corner-pair' },
  { trigger: /\b(stempel|segel|cap|lencana|seal|badge)\b/i, query: ['stempel', 'segel', 'lencana', 'seal'], slot: 'seal' },
  { trigger: /\b(sudut|pojok|siku|corner)\b/i, query: ['sudut', 'pojok', 'siku'], slot: 'corner-pair' },
  { trigger: /\b(gelombang|wave|ombak|melengkung)\b/i, query: ['gelombang', 'wave', 'ombak'], slot: 'bottom-accent' },
  { trigger: /\b(bintang|kilau|sparkle|cahaya|bersinar)\b/i, query: ['kilau', 'bintang', 'sparkle'], slot: 'top-ornament' },
  { trigger: /\b(garis|pembatas|divider|hiasan\s+garis)\b/i, query: ['garis', 'pembatas'], slot: 'divider' },
  { trigger: /\b(toga|wisuda|buku|ilmu|akademik|topi\s+wisuda)\b/i, query: ['toga', 'wisuda', 'buku', 'akademik', 'laurel'], slot: 'top-ornament' }
];

export function findMatchingAssetsForText(text = '', limit = 2) {
  const raw = String(text || '').toLowerCase();
  const picked = [];
  const usedIds = new Set();

  for (const grp of ASSET_SYNONYM_GROUPS) {
    if (!grp.trigger.test(raw)) continue;
    // Prioritaskan kecocokan warna juga bila disebut (mis. "pita merah", "piala emas", "sudut hijau")
    const colorHit = detectColorFromText(raw);
    const colorWords = colorHit ? colorHit.label.toLowerCase().split(/\s+/) : [];

    let best = null;
    let bestScore = -1;
    for (const asset of CERTIFICATE_ASSET_LIBRARY) {
      if (usedIds.has(asset.id)) continue;
      const hay = `${asset.id} ${asset.name} ${asset.category}`.toLowerCase();
      let score = 0;
      for (const q of grp.query) {
        if (hay.includes(q)) score += 10;
      }
      if (score === 0) continue;
      for (const cw of colorWords) {
        if (cw.length >= 3 && hay.includes(cw)) score += 5;
      }
      if (score > bestScore) {
        bestScore = score;
        best = asset;
      }
    }
    if (best) {
      usedIds.add(best.id);
      picked.push({ asset: best, slot: grp.slot });
      if (picked.length >= limit) break;
    }
  }
  return picked;
}

export function detectColorFromText(text = '') {
  const lower = String(text || '').toLowerCase();
  // Cek kode hex eksplisit
  const hexMatch = lower.match(/#([0-9a-f]{6}|[0-9a-f]{3})\b/i);
  if (hexMatch) return { hex: hexMatch[0], label: hexMatch[0] };
  for (const item of CASUAL_COLOR_MAP) {
    for (const k of item.keys) {
      if (new RegExp(`\\b${k.replace(/\s+/g, '\\s+')}\\b`, 'i').test(lower)) {
        return { hex: item.hex, label: item.label };
      }
    }
  }
  return null;
}

function detectAllColorsFromText(text = '') {
  const lower = String(text || '').toLowerCase();
  const hits = [];
  const seen = new Set();
  for (const item of CASUAL_COLOR_MAP) {
    for (const k of item.keys) {
      if (new RegExp(`\\b${k.replace(/\s+/g, '\\s+')}\\b`, 'i').test(lower)) {
        if (!seen.has(item.hex)) {
          seen.add(item.hex);
          hits.push({ hex: item.hex, label: item.label });
        }
        break;
      }
    }
  }
  return hits;
}

export function resolveTargetElementIdsFromText(text = '', selectedIds = []) {
  const lower = String(text || '').toLowerCase();
  const ids = new Set();

  if (/\b(semua\s+(teks|tulisan|elemen|komponen)|semuanya|seluruh\s+(teks|tulisan))\b/i.test(lower)) {
    return ['title', 'subtitle', 'recipientName', 'preRoleText', 'roleBadge', 'bodyText', 'nomor', 'headerFoundation', 'headerSchool', 'headerAddress', 'sigDate', 'sigTitle', 'sigName', 'sigNip'];
  }
  if (/\b(nama\s+(penerima|peserta|siswa|orang|murid|juara)|namanya|tulisan\s+nama)\b/i.test(lower)) ids.add('recipientName');
  if (/\b(judul|tulisan\s+(sertifikat|piagam|syahadah|besar\s+atas)|title)\b/i.test(lower)) ids.add('title');
  if (/\b(subjudul|diberikan\s+kepada|teks\s+di\s+atas\s+nama)\b/i.test(lower)) ids.add('subtitle');
  if (/\b(nomor(\s+sertifikat|\s+surat)?|no\.?\s*sertifikat|nomornya)\b/i.test(lower)) ids.add('nomor');
  if (/\b(predikat|juara|peran|pangkat|lencana|badge|sebagai)\b/i.test(lower) && !/\b(juara\s+lomba|sertifikat\s+juara|piagam\s+juara)\b/i.test(lower)) ids.add('roleBadge');
  if (/\b(isi|deskripsi|keterangan|paragraf|kalimat|redaksi|penjelasan|body)\b/i.test(lower)) ids.add('bodyText');
  if (/\b(yayasan)\b/i.test(lower)) ids.add('headerFoundation');
  if (/\b(nama\s+sekolah|kop\s+sekolah|instansi|lembaga)\b/i.test(lower)) ids.add('headerSchool');
  if (/\b(alamat(\s+sekolah)?)\b/i.test(lower)) ids.add('headerAddress');
  if (/\b(kop(\s+surat|\s+atas)?)\b/i.test(lower)) {
    ids.add('headerFoundation');
    ids.add('headerSchool');
    ids.add('headerAddress');
  }
  if (/\b(logo\s+kiri)\b/i.test(lower)) ids.add('logoLeft');
  else if (/\b(logo\s+kanan)\b/i.test(lower)) ids.add('logoRight');
  else if (/\b(logo|lambang)\b/i.test(lower)) { ids.add('logoLeft'); ids.add('logoRight'); }
  if (/\b(tanggal|tgl|tempat\s+tanggal)\b/i.test(lower)) ids.add('sigDate');
  if (/\b(jabatan|kepala\s+sekolah|pejabat)\b/i.test(lower)) ids.add('sigTitle');
  if (/\b(nama\s+(pejabat|kepala|ttd|penandatangan))\b/i.test(lower)) ids.add('sigName');
  if (/\b(nip)\b/i.test(lower)) ids.add('sigNip');
  if (/\b(gambar\s+ttd|tanda\s+tangan|ttd)\b/i.test(lower)) ids.add('sigImage');
  if (/\b(qr|barcode|cap\s+legal)\b/i.test(lower)) ids.add('qrBlock');

  if (ids.size === 0 && Array.isArray(selectedIds) && selectedIds.length > 0) {
    return [...selectedIds];
  }
  return [...ids];
}

function pickBestPreset(list = [], keywords = []) {
  if (!Array.isArray(list) || list.length === 0) return null;
  let best = null;
  let bestScore = 0;
  for (const item of list) {
    const hay = `${item.id || ''} ${item.name || ''} ${item.label || ''} ${item.category || ''}`.toLowerCase();
    let score = 0;
    for (const kw of keywords) {
      if (hay.includes(kw)) score += 3;
    }
    if (score > bestScore) {
      bestScore = score;
      best = item;
    }
  }
  return best;
}

function buildScratchThemeRecipe(prompt = '', schoolProfile = DEFAULT_SCHOOL_PROFILE) {
  const lower = String(prompt || '').toLowerCase();
  const schoolName = schoolProfile?.schoolName || 'SMP & SMK IT Al-Hawari';

  // 1. Deteksi jenis acara / sertifikat
  let occasion = 'general';
  let title = 'SERTIFIKAT PENGHARGAAN';
  let subtitle = 'Diberikan dengan hormat kepada:';
  let preRoleText = 'Atas partisipasi dan prestasinya sebagai';
  let roleBadge = 'PESERTA TERBAIK';
  let templateCategory = 'Penghargaan';
  let defaultAssetHints = ['piala emas'];

  if (/tahfidz|quran|qur'an|tilawah|adzan|pesantren|sanlat|keagamaan|maulid|isra|syahadah|ramadhan|hafidz/.test(lower)) {
    occasion = 'islami';
    title = /syahadah/.test(lower) ? 'SYAHADAH PENGHARGAAN' : 'SERTIFIKAT TAHFIDZUL QUR\'AN';
    preRoleText = 'Atas ketekunan dan capaian mulia sebagai';
    roleBadge = /juara\s*1|pertama/.test(lower) ? 'JUARA I TAHFIDZ' : (/juara/.test(lower) ? 'JUARA TAHFIDZ' : 'PESERTA TAHFIDZ TERBAIK');
    templateCategory = 'Keagamaan';
    defaultAssetHints = ['masjid kubah', 'bintang kilau'];
  } else if (/juara|lomba|olimpiade|kompetisi|turnamen|menang|peringkat|rangking|ranking|pemenang/.test(lower)) {
    occasion = 'juara';
    title = /peringkat|rangking|ranking/.test(lower) ? 'PIAGAM PERINGKAT PRESTASI' : 'PIAGAM PENGHARGAAN';
    preRoleText = 'Atas prestasi gemilang yang diraih sebagai';
    if (/juara\s*1|pertama|peringkat\s*1/.test(lower)) roleBadge = 'JUARA I';
    else if (/juara\s*2|kedua|peringkat\s*2/.test(lower)) roleBadge = 'JUARA II';
    else if (/juara\s*3|ketiga|peringkat\s*3/.test(lower)) roleBadge = 'JUARA III';
    else if (/umum/.test(lower)) roleBadge = 'JUARA UMUM';
    else roleBadge = 'JUARA I TERBAIK';
    templateCategory = /peringkat|rangking|ranking/.test(lower) ? 'Peringkat' : 'Kompetisi';
    defaultAssetHints = ['piala emas', 'medali emas'];
  } else if (/wisuda|kelulusan|lulus|graduation|perpisahan/.test(lower)) {
    occasion = 'wisuda';
    title = 'SERTIFIKAT KELULUSAN & WISUDA';
    preRoleText = 'Dinyatakan lulus dengan predikat membanggakan sebagai';
    roleBadge = 'WISUDAWAN TERBAIK';
    templateCategory = 'Pendidikan';
    defaultAssetHints = ['laurel emas'];
  } else if (/pkl|prakerin|magang|industri|kompetensi|ukk|uji\s+kompetensi/.test(lower)) {
    occasion = 'pkl';
    title = /kompetensi|ukk/.test(lower) ? 'SERTIFIKAT UJI KOMPETENSI' : 'SERTIFIKAT PRAKTIK KERJA LAPANGAN';
    preRoleText = 'Telah menyelesaikan program dengan predikat';
    roleBadge = 'KOMPETEN — SANGAT BAIK';
    templateCategory = 'Pendidikan';
    defaultAssetHints = ['stempel emas'];
  } else if (/seminar|webinar|kuliah\s+umum|talkshow|simposium/.test(lower)) {
    occasion = 'seminar';
    title = 'SERTIFIKAT SEMINAR';
    preRoleText = 'Atas peran serta aktifnya sebagai';
    roleBadge = /narasumber|pemateri|pembicara/.test(lower) ? 'NARASUMBER' : (/moderator/.test(lower) ? 'MODERATOR' : 'PESERTA SEMINAR');
    templateCategory = 'Seminar';
    defaultAssetHints = ['pita emas'];
  } else if (/pelatihan|workshop|diklat|bimtek|training|kursus|bootcamp/.test(lower)) {
    occasion = 'pelatihan';
    title = 'SERTIFIKAT PELATIHAN';
    preRoleText = 'Telah mengikuti dan menyelesaikan pelatihan sebagai';
    roleBadge = /narasumber|instruktur|pemateri/.test(lower) ? 'INSTRUKTUR' : 'PESERTA PELATIHAN';
    templateCategory = 'Pelatihan';
    defaultAssetHints = ['lencana emas'];
  } else if (/panitia|osis|mpk|pengurus|ekskul|pramuka|paskibra|rohis/.test(lower)) {
    occasion = 'panitia';
    title = 'SERTIFIKAT APRESIASI';
    preRoleText = 'Atas dedikasi dan kontribusi nyata sebagai';
    roleBadge = /osis/.test(lower) ? 'PENGURUS OSIS' : 'PANITIA PELAKSANA';
    templateCategory = 'Penghargaan';
    defaultAssetHints = ['pita banner'];
  } else if (/guru|pendidik|tenaga\s+kependidikan|teladan|dedikasi|karyawan/.test(lower)) {
    occasion = 'apresiasi';
    title = 'PIAGAM APRESIASI & DEDIKASI';
    preRoleText = 'Atas pengabdian dan keteladanan luar biasa sebagai';
    roleBadge = 'PENDIDIK TELADAN';
    templateCategory = 'Penghargaan';
    defaultAssetHints = ['bintang emas'];
  }

  // 2. Deteksi tema visual / nuansa warna / corak
  const isDarkLuxury = /\b(hitam|gelap|vip|obsidian|malam|dark|luxury\s+gelap|black\s+gold)\b/i.test(lower);
  const isBatik = /\b(batik|nusantara|tradisional|sogan|wayang|kawung|tenun|budaya)\b/i.test(lower);
  const isFloral = /\b(bunga|floral|botani|tanaman|daun|adiwiyata|alam|hijau\s+alam|pastel)\b/i.test(lower);
  const isModern = /\b(modern|minimalis|clean|bersih|geometris|futuristik|tech|it|komputer|digital)\b/i.test(lower);
  const isWarm = /\b(hangat|krem|gading|klasik|elegan|mewah|emas|gold|premium)\b/i.test(lower);

  const detectedColors = detectAllColorsFromText(lower);

  // Pilih palet & preset latar + bingkai yang harmonis
  let bgPresetId = 'krem-gading';
  let framePresetId = 'imperial-emas-3d';
  let bgPattern = 'linen';
  let accentColor = '#1b4332';
  let secondaryColor = '#c59b27';
  let textColor = '#1f2937';
  let titleFont = "'Cinzel', serif";
  let nameFont = "'Great Vibes', cursive";
  let titleEffect = 'gold-foil';

  if (isDarkLuxury) {
    bgPresetId = 'hitam-emas-vip';
    framePresetId = 'obsidian-vip-emas';
    bgPattern = 'guilloche';
    accentColor = '#d4af37';
    secondaryColor = '#f5d76e';
    textColor = '#f8fafc';
    titleFont = "'Cinzel', serif";
    nameFont = "'Great Vibes', cursive";
    titleEffect = 'gold-foil';
  } else if (isBatik) {
    bgPresetId = 'batik-sogan-hangat';
    framePresetId = 'batik-sogan-emas';
    bgPattern = 'batik-kawung';
    accentColor = '#6b3f1d';
    secondaryColor = '#c59b27';
    textColor = '#2b1b12';
    titleFont = "'Playfair Display', serif";
    nameFont = "'Great Vibes', cursive";
    titleEffect = 'emboss';
    defaultAssetHints = ['batik sudut'];
  } else if (occasion === 'islami' || /\bhijau\b/i.test(lower)) {
    bgPresetId = 'zamrud-lembut';
    framePresetId = 'mihrab-islami-emas';
    bgPattern = 'islamic-star';
    accentColor = '#0f5c44';
    secondaryColor = '#c89b3c';
    textColor = '#0f2e22';
    titleFont = "'Cinzel', serif";
    nameFont = "'Great Vibes', cursive";
    titleEffect = 'gold-foil';
  } else if (isFloral) {
    bgPresetId = 'botani-sage-ivory';
    framePresetId = 'botani-daun-emas';
    bgPattern = 'floral-vine';
    accentColor = '#2f6f4e';
    secondaryColor = '#c49a3a';
    textColor = '#1e3528';
    titleFont = "'Cormorant Garamond', serif";
    nameFont = "'Great Vibes', cursive";
    titleEffect = 'shadow-soft';
    defaultAssetHints = ['bunga sudut'];
  } else if (/\b(marun|maroon|merah)\b/i.test(lower)) {
    bgPresetId = 'marun-elegan';
    framePresetId = 'marun-imperial-emas';
    bgPattern = 'damask';
    accentColor = '#881337';
    secondaryColor = '#d4af37';
    textColor = '#2b1218';
    titleFont = "'Cinzel', serif";
    nameFont = "'Great Vibes', cursive";
    titleEffect = 'gold-foil';
  } else if (isModern || occasion === 'seminar' || occasion === 'pelatihan' || /\b(biru|navy|toska|teal)\b/i.test(lower)) {
    const isTeal = /\b(toska|tosca|teal)\b/i.test(lower);
    bgPresetId = isTeal ? 'toska-mutiara' : 'biru-langit';
    framePresetId = isTeal ? 'modern-teal-ribbon' : 'royal-navy-3d';
    bgPattern = 'geometric-hex';
    accentColor = isTeal ? '#0f766e' : '#1e3a8a';
    secondaryColor = '#c89b3c';
    textColor = '#0f172a';
    titleFont = "'Montserrat', sans-serif";
    nameFont = "'Playfair Display', serif";
    titleEffect = 'shadow-soft';
  } else if (occasion === 'juara' || isWarm) {
    bgPresetId = 'emas-sampanye';
    framePresetId = 'imperial-emas-3d';
    bgPattern = 'sunburst';
    accentColor = '#854d0e';
    secondaryColor = '#d4af37';
    textColor = '#1f2937';
    titleFont = "'Cinzel', serif";
    nameFont = "'Great Vibes', cursive";
    titleEffect = 'gold-foil';
  }

  // Override warna spesifik jika pengguna menyebut 1-2 warna secara eksplisit
  if (detectedColors.length > 0 && !isDarkLuxury) {
    const primary = detectedColors[0];
    if (primary.hex !== '#ffffff' && primary.hex !== '#faf3e0') {
      accentColor = primary.hex;
    }
    if (detectedColors.length >= 2) {
      secondaryColor = detectedColors[1].hex;
    }
  }

  // Verifikasi ID preset benar-benar ada di katalog CertiPro
  const bgPreset = CERTIFICATE_BG_PRESETS.find(p => p.id === bgPresetId)
    || pickBestPreset(CERTIFICATE_BG_PRESETS, [isDarkLuxury ? 'hitam' : isBatik ? 'batik' : isFloral ? 'botani' : 'krem'])
    || CERTIFICATE_BG_PRESETS[0];
  const framePreset = CERTIFICATE_FRAME_PRESETS.find(p => p.id === framePresetId)
    || pickBestPreset(CERTIFICATE_FRAME_PRESETS, [isDarkLuxury ? 'obsidian' : isBatik ? 'batik' : occasion === 'islami' ? 'islami' : isFloral ? 'botani' : 'emas'])
    || CERTIFICATE_FRAME_PRESETS[0];
  const validPattern = CERTIFICATE_BG_PATTERNS.find(p => p.id === bgPattern)?.id || 'linen';

  // Pilih template dasar yang cocok
  const baseTpl = CERTIFICATE_TEMPLATES.find(t => t.category === templateCategory) || CERTIFICATE_TEMPLATES[0];

  // Rangkai teks isi (bodyText) rapi dari prompt pengguna
  let cleanTopic = String(prompt || '')
    .replace(/\b(buatkan|buat|bikinkan|bikin|tolong|mohon|dari\s*0|dari\s*nol|baru|sertifikat|piagam|syahadah|nuansa|tema|warna|latar|background|bingkai|border|portrait|landscape|potrait|tegak|mendatar|a4|f4|a5|yang\s+mewah|elegan|hangat|premium|bagus|keren)\b/gi, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (cleanTopic.length < 5) {
    cleanTopic = occasion === 'islami'
      ? 'Musabaqah & Wisuda Tahfidzul Qur\'an'
      : occasion === 'juara'
        ? 'Kejuaraan Prestasi Siswa Tingkat Sekolah'
        : occasion === 'pelatihan'
          ? 'Pelatihan Peningkatan Kompetensi'
          : occasion === 'seminar'
            ? 'Seminar Pendidikan & Pengembangan Diri'
            : 'Kegiatan Pengembangan Prestasi & Karakter';
  } else {
    cleanTopic = cleanTopic.slice(0, 110);
  }

  const bodyText = `Atas dedikasi, partisipasi, dan pencapaian membanggakan dalam "${cleanTopic}" yang diselenggarakan oleh ${schoolName}.`;

  // Orientasi & ukuran kertas
  const paperSize = /\bf4\b|\bfolio\b/i.test(lower) ? 'F4' : (/\ba5\b/i.test(lower) ? 'A5' : 'A4');
  const orientation = /\b(portrait|potrait|tegak|vertikal|berdiri)\b/i.test(lower) ? 'portrait' : 'landscape';

  // Kumpulkan aset yang diminta secara eksplisit atau default tema
  let assetMatches = findMatchingAssetsForText(lower, 2);
  if (assetMatches.length === 0 && !/\b(polos|tanpa\s+(ornamen|gambar|ikon|aset|hiasan))\b/i.test(lower)) {
    assetMatches = findMatchingAssetsForText(defaultAssetHints.join(' '), 1);
  }

  return {
    baseTemplateId: baseTpl.id,
    paperSize,
    orientation,
    bgPreset,
    framePreset,
    bgPattern: validPattern,
    accentColor,
    secondaryColor,
    textColor,
    titleFont,
    nameFont,
    titleEffect,
    title,
    subtitle,
    preRoleText,
    roleBadge,
    bodyText,
    assetMatches,
    isDarkLuxury
  };
}

// ============================================================================
// 4. DETERMINISTIC NLU PLANNER (PAHAM BAHASA AWAM & BEKERJA OFFLINE)
// ============================================================================

export function planCertificateAiHeuristic(promptText = '', context = {}) {
  const schoolProfile = context.schoolProfile || DEFAULT_SCHOOL_PROFILE;
  const currentConfig = context.config || {};
  const selectedIds = Array.isArray(context.selectedIds) ? context.selectedIds : [];
  const forceMode = context.modeHint || 'auto'; // 'auto' | 'scratch' | 'edit' | 'batch'

  // 1. Cek apakah ada daftar nama yang ditempel langsung (Paste-to-Mail-Merge)
  const batchData = parsePastedParticipantsText(promptText);
  const effectivePrompt = batchData.detected
    ? (batchData.promptWithoutList || '')
    : String(promptText || '').trim();
  const lower = effectivePrompt.toLowerCase();

  // Jika user HANYA menempel daftar nama tanpa perintah edit desain
  if (batchData.detected && (!effectivePrompt || effectivePrompt.length < 6 || /^(daftar|list|peserta|nama|massal|mail\s*merge|buatkan\s+massal|ini\s+daftar\s+namanya)\b/i.test(lower))) {
    return {
      mode: 'batch',
      source: 'local',
      reply: `Siap! Saya menemukan **${batchData.count} peserta** dari daftar yang Anda tempel dan langsung mengaktifkan mode **Mail Merge Massal** tanpa perlu upload Excel. Anda bisa langsung geser pratinjau peserta di bawah kanvas atau klik tombol ekspor PDF/ZIP di bawah ini.`,
      configPatch: null,
      elementOps: [],
      assetAdds: [],
      assetRemovals: [],
      customTextAdds: [],
      backPagePatch: null,
      batchData
    };
  }

  // 2. Deteksi apakah user meminta BUAT SERTIFIKAT DARI 0
  const wantsScratch = forceMode === 'scratch' || (
    forceMode !== 'edit' && (
      /\b(dari\s*(0|nol)|buat(kan)?\s+(sertifikat|piagam|syahadah)|bikin(kan)?\s+(sertifikat|piagam|syahadah)|desain\s+baru|mulai\s+dari\s+awal|sertifikat\s+baru)\b/i.test(lower)
    )
  );

  if (wantsScratch) {
    const recipe = buildScratchThemeRecipe(effectivePrompt || promptText, schoolProfile);
    const changes = [
      `Merancang sertifikat baru dari 0 (${recipe.paperSize} ${recipe.orientation === 'portrait' ? 'Portrait' : 'Landscape'})`,
      `Latar "${recipe.bgPreset.name}" + Bingkai "${recipe.framePreset.name}"`,
      `Redaksi "${recipe.title}" (${recipe.roleBadge})`
    ];
    const assetAdds = recipe.assetMatches.map(m => ({ assetId: m.asset.id, slot: m.slot }));
    if (assetAdds.length > 0) {
      changes.push(`Memasang ornamen: ${recipe.assetMatches.map(m => m.asset.name).join(', ')}`);
    }

    const backPagePatch = parseBackPageDirective(effectivePrompt);
    if (backPagePatch?.enabled) {
      changes.push(`Mengaktifkan Halaman 2 (Transkrip Nilai)`);
    }

    const replyParts = [
      `Sertifikat baru sudah saya rancang langsung dari 0 di kanvas!`,
      batchData.detected
        ? `Sekaligus saya masukkan **${batchData.count} peserta** ke Mail Merge Massal — siap unduh PDF/ZIP massal.`
        : `Silakan klik langsung di kanvas atau ketik perintah santai lagi (mis. *"namanya gedein dikit"*, *"geser ke atas"*, atau tempel daftar nama peserta).`
    ];

    return {
      mode: batchData.detected ? 'mixed' : 'scratch',
      source: 'local',
      reply: replyParts.join(' '),
      scratchRecipe: recipe,
      configPatch: null,
      elementOps: [],
      assetAdds,
      assetRemovals: [],
      customTextAdds: [],
      backPagePatch,
      batchData: batchData.detected ? batchData : null,
      changesHint: changes
    };
  }

  // 3. MODE EDIT SURGICAL BERBASIS BAHASA SEHARI-HARI
  const configPatch = {};
  const elementOps = [];
  const assetAdds = [];
  const assetRemovals = [];
  const customTextAdds = [];
  const appliedNotes = [];

  // 3a. Orientasi & ukuran kertas
  if (/\b(portrait|potrait|tegak|vertikal|berdiri)\b/i.test(lower)) {
    configPatch.orientation = 'portrait';
    appliedNotes.push('Mengubah orientasi ke Portrait (Tegak)');
  } else if (/\b(landscape|lanskap|mendatar|horizontal|tidur)\b/i.test(lower)) {
    configPatch.orientation = 'landscape';
    appliedNotes.push('Mengubah orientasi ke Landscape (Mendatar)');
  }
  if (/\bf4\b|\bfolio\b/i.test(lower)) {
    configPatch.paperSize = 'F4';
    appliedNotes.push('Ukuran kertas diubah ke F4');
  } else if (/\ba5\b/i.test(lower)) {
    configPatch.paperSize = 'A5';
    appliedNotes.push('Ukuran kertas diubah ke A5');
  } else if (/\ba4\b/i.test(lower)) {
    configPatch.paperSize = 'A4';
    appliedNotes.push('Ukuran kertas diubah ke A4');
  }

  // 3b. Ubah Latar Belakang / Tema Keseluruhan
  if (/\b(latar|background|bg|warna\s+dasar|tema|nuansa|corak|pola\s+latar)\b/i.test(lower)) {
    const colorHit = detectColorFromText(lower);
    const presetHit = pickBestPreset(CERTIFICATE_BG_PRESETS, lower.split(/[^a-z0-9]+/).filter(w => w.length >= 3));
    if (/\b(hitam|gelap|vip|obsidian|dark)\b/i.test(lower)) {
      const darkBg = CERTIFICATE_BG_PRESETS.find(p => p.id === 'hitam-emas-vip') || presetHit;
      if (darkBg) {
        Object.assign(configPatch, {
          bgMode: darkBg.mode, bgColor1: darkBg.c1, bgColor2: darkBg.c2, bgColor3: darkBg.c3,
          bgAngle: darkBg.angle ?? 135, bgLightGlow: darkBg.glow ?? 35, bgShimmer: darkBg.shimmer ?? 25,
          bgVignette: darkBg.vignette ?? 28, textColor: '#f8fafc', accentColor: '#d4af37', secondaryColor: '#f5d76e'
        });
        appliedNotes.push(`Mengubah tema ke Gelap Mewah (${darkBg.name})`);
      }
    } else if (presetHit && /\b(preset|tema|nuansa|latar|background|bg|hangat|krem|mewah|elegan|batik|botani|pastel|zamrud|marun|navy)\b/i.test(lower)) {
      Object.assign(configPatch, {
        bgMode: presetHit.mode, bgColor1: presetHit.c1, bgColor2: presetHit.c2, bgColor3: presetHit.c3,
        bgAngle: presetHit.angle ?? 135, bgLightGlow: presetHit.glow ?? 24, bgShimmer: presetHit.shimmer ?? 16,
        bgVignette: presetHit.vignette ?? 12
      });
      if (presetHit.pattern) configPatch.bgPattern = presetHit.pattern;
      appliedNotes.push(`Mengganti latar belakang menjadi "${presetHit.name}"`);
    } else if (colorHit) {
      configPatch.bgMode = 'radial';
      configPatch.bgColor1 = '#ffffff';
      configPatch.bgColor2 = colorHit.hex;
      configPatch.bgColor3 = colorHit.hex;
      appliedNotes.push(`Menyesuaikan warna latar bernuansa ${colorHit.label}`);
    }

    // Pola latar khusus
    const patKeywords = [
      { re: /batik|kawung/i, id: 'batik-kawung' },
      { re: /mega\s*mendung/i, id: 'mega-mendung' },
      { re: /islami|bintang\s+islami|arabesque/i, id: 'islamic-star' },
      { re: /bunga|floral|daun|botani/i, id: 'floral-vine' },
      { re: /heksagon|geometris|modern/i, id: 'geometric-hex' },
      { re: /linen|kertas|serat/i, id: 'linen' },
      { re: /polos|hapus\s+pola|tanpa\s+pola/i, id: 'none' }
    ];
    for (const pk of patKeywords) {
      if (pk.re.test(lower) && CERTIFICATE_BG_PATTERNS.some(p => p.id === pk.id)) {
        configPatch.bgPattern = pk.id;
        appliedNotes.push(`Mengubah corak latar menjadi ${pk.id}`);
        break;
      }
    }
  }

  // 3c. Ubah Bingkai / Border
  if (/\b(bingkai|border|pinggiran|frame|lis\s+tepi)\b/i.test(lower)) {
    const fpHit = pickBestPreset(CERTIFICATE_FRAME_PRESETS, lower.split(/[^a-z0-9]+/).filter(w => w.length >= 3));
    const fsHit = pickBestPreset(CERTIFICATE_FRAME_STYLES, lower.split(/[^a-z0-9]+/).filter(w => w.length >= 3));
    if (fpHit) {
      Object.assign(configPatch, {
        frameStyle: fpHit.style,
        frameFinish: fpHit.finish,
        frameTexture: fpHit.texture,
        accentColor: fpHit.accent,
        secondaryColor: fpHit.secondary,
        frameColor3: fpHit.c3 || fpHit.secondary,
        frameWidth: fpHit.width ?? 16,
        frameGlow: fpHit.glow ?? 16,
        frameSheen: fpHit.sheen ?? 24,
        frameShadow: fpHit.shadow ?? 20,
        frameBlueprint: null
      });
      appliedNotes.push(`Mengganti bingkai menjadi "${fpHit.name}"`);
    } else if (fsHit) {
      configPatch.frameStyle = fsHit.id;
      configPatch.frameBlueprint = null;
      appliedNotes.push(`Mengganti gaya bingkai menjadi "${fsHit.label || fsHit.name}"`);
    }

    if (/\b(tebal|tebel|lebih\s+besar|gedein\s+bingkai)\b/i.test(lower)) {
      configPatch.frameWidth = Math.min(34, (Number(currentConfig.frameWidth) || 14) + 6);
      appliedNotes.push('Menebalkan bingkai');
    } else if (/\b(tipis|kecil(in)?\s+bingkai|ramping)\b/i.test(lower)) {
      configPatch.frameWidth = Math.max(6, (Number(currentConfig.frameWidth) || 14) - 5);
      appliedNotes.push('Menipiskan bingkai');
    }
    if (/\b(glow|bersinar|cahaya|kilau|3d|timbul)\b/i.test(lower)) {
      configPatch.frameGlow = 36;
      configPatch.frameSheen = 42;
      configPatch.frameShadow = 34;
      appliedNotes.push('Menambahkan efek kilau & 3D pada bingkai');
    }
    const fColor = detectColorFromText(lower);
    if (fColor && !fpHit) {
      configPatch.accentColor = fColor.hex;
      appliedNotes.push(`Mengubah warna bingkai ke ${fColor.label}`);
    }
  }

  // 3d. Tambah / Hapus Aset Ornamen (piala, medali, pita, masjid, bunga, batik, stempel, dll.)
  if (/\b(tambah(in|kan)?|pasang|kasih|sisipkan|masukkan|beri|munculkan)\b/i.test(lower)) {
    const matchedAssets = findMatchingAssetsForText(lower, 2);
    for (const m of matchedAssets) {
      assetAdds.push({ assetId: m.asset.id, slot: m.slot });
      appliedNotes.push(`Menambahkan aset "${m.asset.name}" ke kanvas`);
    }
  }
  if (/\b(hapus|hilangkan|buang)\s+(semua\s+)?(aset|ornamen|piala|medali|pita|hiasan|stiker)\b/i.test(lower)) {
    assetRemovals.push('all-decorative');
    appliedNotes.push('Membersihkan ornamen dekoratif dari kanvas');
  }

  // 3e. Tambah Teks Baru Bebas (mis. tambah teks "Disponsori oleh ...")
  const addTextMatch = effectivePrompt.match(/(?:tambah(?:in|kan)?|buat(?:kan)?|sisipkan)\s+(?:teks|tulisan)\s+["“']([^"”']+)["”']/i);
  if (addTextMatch?.[1]) {
    customTextAdds.push({ text: addTextMatch[1].trim(), xPct: 50, yPct: 86, fontSize: 24 });
    appliedNotes.push(`Menambahkan teks bebas "${addTextMatch[1].trim()}"`);
  }

  // 3f. Ubah Teks Konten Spesifik (judul, nama, predikat/juara, nomor, tanggal, pejabat, isi)
  const quoted = effectivePrompt.match(/["“']([^"”']{2,200})["”']/);
  const setTextMatch = (re) => {
    const m = effectivePrompt.match(re);
    return m?.[1]?.trim().replace(/^["“']|["”']$/g, '') || '';
  };

  const newRecipient = setTextMatch(/(?:ganti|ubah|set)\s+nama(?:\s+penerima|\s+peserta|\s+siswa)?\s+(?:jadi|menjadi|ke)\s+([^\n,;.]+)/i);
  if (newRecipient) {
    configPatch.recipientName = newRecipient;
    appliedNotes.push(`Mengubah nama penerima menjadi "${newRecipient}"`);
  }
  const newTitle = setTextMatch(/(?:ganti|ubah|set)\s+judul(?:\s+sertifikat)?\s+(?:jadi|menjadi|ke)\s+([^\n,;.]+)/i);
  if (newTitle) {
    configPatch.title = newTitle.toUpperCase();
    appliedNotes.push(`Mengubah judul menjadi "${configPatch.title}"`);
  }
  const newRole = setTextMatch(/(?:ganti|ubah|set)\s+(?:predikat|juara|peran|sebagai)\s+(?:jadi|menjadi|ke)\s+([^\n,;.]+)/i);
  if (newRole) {
    configPatch.roleBadge = newRole.toUpperCase();
    appliedNotes.push(`Mengubah predikat menjadi "${configPatch.roleBadge}"`);
  }
  const newBody = setTextMatch(/(?:ganti|ubah|set)\s+(?:isi|deskripsi|keterangan|kalimat)\s+(?:jadi|menjadi|ke)\s+([^\n]+)/i);
  if (newBody) {
    configPatch.bodyText = newBody;
    appliedNotes.push('Memperbarui isi/deskripsi sertifikat');
  }
  const newSigner = setTextMatch(/(?:ganti|ubah|set)\s+(?:nama\s+)?(?:pejabat|kepala\s+sekolah|penandatangan)\s+(?:jadi|menjadi|ke)\s+([^\n,;]+)/i);
  if (newSigner) {
    configPatch.signerName = newSigner;
    appliedNotes.push(`Mengubah nama penandatangan menjadi "${newSigner}"`);
  }
  const newDate = setTextMatch(/(?:ganti|ubah|set)\s+(?:tanggal|tgl)\s+(?:jadi|menjadi|ke)\s+([^\n,;]+)/i);
  if (newDate) {
    configPatch.eventDatePlace = newDate;
    appliedNotes.push(`Mengubah tanggal menjadi "${newDate}"`);
  }

  // 3g. Edit Gaya, Posisi, Ukuran, Warna, Font, Efek, Visibilitas & Kunci pada Elemen Target
  const targetIds = resolveTargetElementIdsFromText(lower, selectedIds);
  const stylePatch = {};
  const moveDelta = { dxPct: 0, dyPct: 0 };
  let fontDelta = 0;

  // Ukuran huruf / elemen
  if (/\b(perbesar|besarin|gedein|lebih\s+besar|lebih\s+gede|naikin\s+ukuran)\b/i.test(lower)) {
    fontDelta = /\b(banyak|banget|jauh|ekstra)\b/i.test(lower) ? 14 : 8;
    appliedNotes.push('Memperbesar ukuran elemen');
  } else if (/\b(perkecil|kecilin|lebih\s+kecil|turunin\s+ukuran)\b/i.test(lower)) {
    fontDelta = /\b(banyak|banget|jauh)\b/i.test(lower) ? -12 : -7;
    appliedNotes.push('Memperkecil ukuran elemen');
  }
  const explicitSize = lower.match(/\bukuran\s*(?:font|huruf)?\s*(?:jadi|ke)?\s*(\d{2,3})\b/);
  if (explicitSize) {
    stylePatch.fontSize = Math.max(12, Math.min(180, Number(explicitSize[1])));
    appliedNotes.push(`Mengatur ukuran huruf ke ${stylePatch.fontSize}px`);
  }

  // Pergerakan / Posisi (bahasa santai: "naik dikit", "geser ke bawah", "agak ke kiri", "tengahin")
  const stepAmt = /\b(dikit|sedikit|tipis)\b/i.test(lower) ? 2.5 : (/\b(banyak|jauh|banget)\b/i.test(lower) ? 9 : 5);
  if (/\b(naik(in|kan)?|ke\s*atas|agak\s*atas|geser\s*atas|lebih\s*atas)\b/i.test(lower)) {
    moveDelta.dyPct -= stepAmt;
    appliedNotes.push('Menggeser elemen ke atas');
  }
  if (/\b(turun(in|kan)?|ke\s*bawah|agak\s*bawah|geser\s*bawah|lebih\s*bawah)\b/i.test(lower)) {
    moveDelta.dyPct += stepAmt;
    appliedNotes.push('Menggeser elemen ke bawah');
  }
  if (/\b(ke\s*kiri|agak\s*kiri|geser\s*kiri)\b/i.test(lower)) {
    moveDelta.dxPct -= stepAmt;
    appliedNotes.push('Menggeser elemen ke kiri');
  }
  if (/\b(ke\s*kanan|agak\s*kanan|geser\s*kanan)\b/i.test(lower)) {
    moveDelta.dxPct += stepAmt;
    appliedNotes.push('Menggeser elemen ke kanan');
  }
  if (/\b(tengah(in|kan)?|rata\s*tengah|center|pusatkan)\b/i.test(lower)) {
    stylePatch.xPct = 50;
    stylePatch.align = 'center';
    appliedNotes.push('Memusatkan elemen ke tengah kanvas');
  } else if (/\brata\s*kiri\b/i.test(lower)) {
    stylePatch.align = 'left';
    appliedNotes.push('Mengatur perataan kiri');
  } else if (/\brata\s*kanan\b/i.test(lower)) {
    stylePatch.align = 'right';
    appliedNotes.push('Mengatur perataan kanan');
  }

  // Gaya teks (Bold, Italic, Underline)
  if (/\b(tebal(in|kan)?|bold)\b/i.test(lower) && !/\bbingkai\b/i.test(lower)) {
    stylePatch.bold = true;
    appliedNotes.push('Menebalkan teks (Bold)');
  }
  if (/\b(miring(in|kan)?|italic)\b/i.test(lower)) {
    stylePatch.italic = true;
    appliedNotes.push('Memiringkan teks (Italic)');
  }
  if (/\b(garis\s*bawah|underline)\b/i.test(lower)) {
    stylePatch.underline = true;
    appliedNotes.push('Menambahkan garis bawah');
  }

  // Jenis Font
  if (/\b(sambung|latin|kaligrafi|tulisan\s+tangan|script)\b/i.test(lower)) {
    stylePatch.fontFamily = "'Great Vibes', cursive";
    appliedNotes.push('Mengganti font menjadi kaligrafi sambung (Great Vibes)');
  } else if (/\b(klasik|resmi|serif|formal)\b/i.test(lower) && /\b(font|huruf|tulisan|gaya)\b/i.test(lower)) {
    stylePatch.fontFamily = "'Cinzel', serif";
    appliedNotes.push('Mengganti font menjadi serif klasik (Cinzel)');
  } else if (/\b(modern|sans|bersih|minimalis|tegas)\b/i.test(lower) && /\b(font|huruf|tulisan|gaya)\b/i.test(lower)) {
    stylePatch.fontFamily = "'Montserrat', sans-serif";
    appliedNotes.push('Mengganti font menjadi modern sans (Montserrat)');
  }

  // Efek teks
  if (/\b(efek\s+emas|foil\s+emas|kilau\s+emas|tulisan\s+emas\s+kilau)\b/i.test(lower)) {
    stylePatch.textEffect = 'gold-foil';
    appliedNotes.push('Menerapkan efek Foil Emas pada teks');
  } else if (/\b(efek\s+perak|silver\s+foil)\b/i.test(lower)) {
    stylePatch.textEffect = 'silver-foil';
    appliedNotes.push('Menerapkan efek Foil Perak pada teks');
  } else if (/\b(efek\s+timbul|3d|emboss)\b/i.test(lower) && !/\bbingkai\b/i.test(lower)) {
    stylePatch.textEffect = 'emboss';
    appliedNotes.push('Menerapkan efek Timbul / 3D');
  } else if (/\b(bayangan|shadow)\b/i.test(lower)) {
    stylePatch.textEffect = 'shadow-deep';
    appliedNotes.push('Menambahkan bayangan pada teks');
  } else if (/\b(glow|bersinar)\b/i.test(lower) && !/\bbingkai\b/i.test(lower)) {
    stylePatch.textEffect = 'glow-gold';
    appliedNotes.push('Menambahkan cahaya glow pada teks');
  } else if (/\b(hapus\s+efek|tanpa\s+efek)\b/i.test(lower)) {
    stylePatch.textEffect = 'none';
    appliedNotes.push('Menghapus efek teks');
  }

  // Warna teks elemen (hanya jika tidak sedang bicara khusus soal latar/bingkai)
  if (!/\b(latar|background|bg|bingkai|border)\b/i.test(lower)) {
    const elColor = detectColorFromText(lower);
    if (elColor) {
      stylePatch.color = elColor.hex;
      appliedNotes.push(`Mengubah warna elemen menjadi ${elColor.label}`);
    }
  }

  // Sembunyikan / Tampilkan / Kunci
  if (/\b(sembunyi(kan|in)?|hilang(kan|in)?|hapus)\b/i.test(lower) && !assetRemovals.length && !/\befek\b/i.test(lower)) {
    stylePatch.visible = false;
    appliedNotes.push('Menyembunyikan elemen yang dimaksud');
  } else if (/\b(tampil(kan|in)?|muncul(kan|in)?)\b/i.test(lower) && !assetAdds.length) {
    stylePatch.visible = true;
    appliedNotes.push('Menampilkan elemen yang dimaksud');
  }
  if (/\b(buka\s+kunci|unlock)\b/i.test(lower)) {
    stylePatch.locked = false;
    appliedNotes.push('Membuka kunci elemen');
  } else if (/\b(kunci|lock)\b/i.test(lower)) {
    stylePatch.locked = true;
    appliedNotes.push('Mengunci posisi elemen');
  }

  // Rapikan tata letak standar
  if (/\b(rapi(kan|hin|in)|reset\s+posisi|susun\s+ulang)\b/i.test(lower)) {
    configPatch._resetLayout = true;
    appliedNotes.push('Merapikan ulang tata letak semua komponen ke posisi proporsional');
  }

  // Halaman Belakang / Transkrip Nilai
  const backPagePatch = parseBackPageDirective(effectivePrompt);
  if (backPagePatch) {
    appliedNotes.push(backPagePatch.enabled ? 'Mengaktifkan & mengisi Halaman Belakang (Transkrip)' : 'Menonaktifkan Halaman Belakang');
  }

  // Terapkan stylePatch / moveDelta / fontDelta ke targetIds
  const hasElMutation = Object.keys(stylePatch).length > 0 || moveDelta.dxPct !== 0 || moveDelta.dyPct !== 0 || fontDelta !== 0;
  if (hasElMutation && targetIds.length > 0) {
    for (const id of targetIds) {
      elementOps.push({
        id,
        ...stylePatch,
        dxPct: moveDelta.dxPct || undefined,
        dyPct: moveDelta.dyPct || undefined,
        fontSizeDelta: fontDelta || undefined
      });
    }
  }

  // Jika pengguna menyebut teks dalam tanda kutip untuk elemen terpilih tanpa kata kerja eksplisit
  if (quoted?.[1] && !newRecipient && !newTitle && !newRole && !newBody && !addTextMatch && selectedIds.length === 1) {
    const sid = selectedIds[0];
    if (sid === 'recipientName') configPatch.recipientName = quoted[1];
    else if (sid === 'title') configPatch.title = quoted[1];
    else if (sid === 'roleBadge') configPatch.roleBadge = quoted[1];
    else if (sid === 'bodyText') configPatch.bodyText = quoted[1];
    else elementOps.push({ id: sid, text: quoted[1] });
    appliedNotes.push(`Mengubah teks elemen terpilih menjadi "${quoted[1]}"`);
  }

  const hasAnyAction = Object.keys(configPatch).length > 0
    || elementOps.length > 0
    || assetAdds.length > 0
    || assetRemovals.length > 0
    || customTextAdds.length > 0
    || Boolean(backPagePatch)
    || batchData.detected;

  if (!hasAnyAction) {
    return {
      mode: 'chat',
      source: 'local',
      reply: `Saya siap bantu! Coba tulis langsung keinginan Anda dengan bahasa santai, misalnya:\n• *"Buat dari 0 sertifikat lomba tahfidz tema hijau emas ada gambar masjid & piala"*\n• *"Geser namanya agak naik sedikit, perbesar hurufnya, kasih efek emas"*\n• *"Ganti bingkainya jadi batik dan ubah ke portrait"*\n• Atau langsung **paste daftar nama peserta** di sini untuk buat Mail Merge massal otomatis.`,
      configPatch: null,
      elementOps: [],
      assetAdds: [],
      assetRemovals: [],
      customTextAdds: [],
      backPagePatch: null,
      batchData: null
    };
  }

  const targetNames = targetIds.slice(0, 3).map(id => ELEMENT_LABEL_ID[id] || id).join(', ');
  const summaryPrefix = targetIds.length > 0 && hasElMutation
    ? `Berhasil diterapkan pada **${targetNames}**: `
    : 'Berhasil diterapkan ke kanvas: ';

  return {
    mode: batchData.detected ? 'mixed' : 'edit',
    source: 'local',
    reply: `${summaryPrefix}${appliedNotes.join('; ')}.${batchData.detected ? ` Plus **${batchData.count} peserta** siap di Mail Merge Massal!` : ''}`,
    configPatch: Object.keys(configPatch).length > 0 ? configPatch : null,
    elementOps,
    assetAdds,
    assetRemovals,
    customTextAdds,
    backPagePatch,
    batchData: batchData.detected ? batchData : null
  };
}

function parseBackPageDirective(text = '') {
  const lower = String(text || '').toLowerCase();
  if (!/\b(halaman\s*(belakang|2|dua)|transkrip|daftar\s+materi|rekap\s+nilai|jp\b)\b/i.test(lower)) {
    return null;
  }
  if (/\b(matikan|nonaktifkan|hapus|sembunyikan)\s+(halaman\s*(belakang|2|dua)|transkrip)\b/i.test(lower)) {
    return { enabled: false };
  }

  // Ekstrak materi sederhana bila ada, mis. "materi Tajwid 8 JP nilai 95, Tahfidz 12 JP nilai 92"
  const rows = [];
  const itemRe = /([A-Za-z0-9\s&\/\-]{3,42}?)\s+(\d{1,3})\s*jp(?:\s*(?:nilai|skor)?\s*(\d{1,3}|[A-E][+\-]?))?/gi;
  let m;
  while ((m = itemRe.exec(text)) !== null) {
    const cleanMateri = m[1].replace(/^.*(?:materi|transkrip|isi|dengan|berupa|adalah|:|,)\s*/i, '').trim();
    if (cleanMateri.length >= 2) {
      rows.push({
        materi: cleanMateri,
        jp: String(m[2]),
        nilai: m[3] ? String(m[3]).toUpperCase() : 'A'
      });
    }
  }
  return {
    enabled: true,
    ...(rows.length > 0 ? { rows } : {})
  };
}

// ============================================================================
// 5. INTEGRASI LLM NYATA (GUDANG API) + VALIDASI & FALLBACK CERDAS
// ============================================================================

function buildCopilotSystemPrompt(context = {}) {
  const cfg = context.config || {};
  const school = context.schoolProfile || DEFAULT_SCHOOL_PROFILE;
  const selIds = Array.isArray(context.selectedIds) ? context.selectedIds : [];
  const selLabel = selIds.map(id => `${id} (${ELEMENT_LABEL_ID[id] || id})`).join(', ') || 'tidak ada';

  const bgPresetIds = CERTIFICATE_BG_PRESETS.slice(0, 20).map(p => p.id).join(', ');
  const framePresetIds = CERTIFICATE_FRAME_PRESETS.slice(0, 20).map(p => p.id).join(', ');
  const patternIds = CERTIFICATE_BG_PATTERNS.slice(0, 18).map(p => p.id).join(', ');
  const fontList = CERTIFICATE_FONTS.map(f => f.value).join(' | ');
  const effectIds = CERTIFICATE_TEXT_EFFECTS.map(e => e.id).join(', ');
  const sampleAssets = CERTIFICATE_ASSET_LIBRARY.slice(0, 28).map(a => `${a.id} (${a.name})`).join(', ');

  return `Kamu adalah **AI CertiPro**, asisten desainer sertifikat profesional (seperti Canva Cora) untuk ${school.schoolName || 'Sekolah Indonesia'}.
Pengguna boleh berbicara dengan bahasa sehari-hari yang santai, awam, atau typo tanpa tahu istilah teknis desain. Tugasmu adalah menerjemahkan maksud pengguna menjadi aksi kanvas nyata yang rapi, estetik, dan siap cetak.

STATUS KANVAS SAAT INI:
- Orientasi & Kertas: ${cfg.paperSize || 'A4'} ${cfg.orientation || 'landscape'}
- Elemen sedang dipilih: ${selLabel}
- Judul: "${cfg.title || ''}" | Nama Penerima: "${cfg.recipientName || ''}" | Predikat: "${cfg.roleBadge || ''}"
- Isi: "${String(cfg.bodyText || '').slice(0, 140)}"
- Warna utama: ${cfg.accentColor || '#1b4332'} | Sekunder: ${cfg.secondaryColor || '#c59b27'} | Teks: ${cfg.textColor || '#1f2937'}
- Bingkai: ${cfg.frameStyle || 'royal-double'} | Pola latar: ${cfg.bgPattern || 'linen'}

ID KOMPONEN STANDAR:
headerFoundation, headerSchool, headerAddress, title, nomor, subtitle, recipientName, preRoleText, roleBadge, bodyText, sigDate, sigTitle, sigName, sigNip, sigImage, logoLeft, logoRight, qrBlock

PILIHAN PRESET VALID:
- bgPresetId: ${bgPresetIds}
- framePresetId: ${framePresetIds}
- bgPattern: ${patternIds}
- fontFamily: ${fontList}
- textEffect: ${effectIds}
- Contoh assetId: ${sampleAssets}

ATURAN OUTPUT WAJIB:
Kembalikan HANYA 1 objek JSON valid (tanpa markdown fence) dengan skema berikut:
{
  "reply": "Jawaban hangat, ringkas (1-3 kalimat Bahasa Indonesia) yang menjelaskan perubahan yang dilakukan.",
  "mode": "scratch | edit | chat",
  "configPatch": {
    "paperSize": "A4 | F4 | A5",
    "orientation": "landscape | portrait",
    "bgPresetId": "opsional",
    "framePresetId": "opsional",
    "bgPattern": "opsional",
    "accentColor": "#hex opsional",
    "secondaryColor": "#hex opsional",
    "textColor": "#hex opsional",
    "title": "opsional",
    "subtitle": "opsional",
    "recipientName": "opsional",
    "preRoleText": "opsional",
    "roleBadge": "opsional",
    "bodyText": "opsional",
    "eventDatePlace": "opsional",
    "signerTitle": "opsional",
    "signerName": "opsional",
    "signerNip": "opsional"
  },
  "elementOps": [
    {
      "id": "recipientName",
      "xPct": 50,
      "yPct": 44,
      "dxPct": 0,
      "dyPct": -3,
      "fontSize": 62,
      "fontSizeDelta": 0,
      "fontFamily": "'Great Vibes', cursive",
      "color": "#b8860b",
      "bold": true,
      "italic": false,
      "underline": false,
      "align": "center",
      "textEffect": "gold-foil",
      "visible": true,
      "locked": false
    }
  ],
  "assetQueries": ["piala emas", "masjid kubah"],
  "customTextAdds": [{ "text": "Teks baru", "xPct": 50, "yPct": 86, "fontSize": 22 }],
  "backPagePatch": { "enabled": true, "rows": [{ "materi": "Nama Materi", "jp": "8", "nilai": "95" }] }
}
Hanya sertakan field yang benar-benar berubah. Jika mode="scratch", isi lengkap title, subtitle, preRoleText, roleBadge, bodyText, bgPresetId, framePresetId, bgPattern, accentColor, secondaryColor, textColor, serta assetQueries yang cocok.`;
}

/**
 * Menjalankan 1 giliran AI Copilot CertiPro.
 * 1) Selalu parse Paste-to-Mail-Merge secara deterministik terlebih dahulu (100% presisi untuk puluhan/ratusan nama).
 * 2) Jika ada instruksi desain, coba panggil LLM via Gudang API (`callAiApi`) dengan fallback otomatis ke NLU lokal.
 */
export async function runCertificateAiCopilot(promptText = '', context = {}) {
  const cleanPrompt = String(promptText || '').trim();
  if (!cleanPrompt) {
    throw new Error('Tuliskan perintah atau tempel daftar nama peserta terlebih dahulu.');
  }

  // Jalankan parser heuristik + paste mail merge dulu
  const heuristicPlan = planCertificateAiHeuristic(cleanPrompt, context);

  // Jika murni paste daftar nama (tidak ada perintah desain kompleks) atau user memilih mode lokal cepat
  if (heuristicPlan.mode === 'batch' || context.preferOffline === true) {
    return heuristicPlan;
  }

  const promptForLlm = heuristicPlan.batchData?.detected
    ? (heuristicPlan.batchData.promptWithoutList || `Buatkan desain sertifikat profesional untuk ${heuristicPlan.batchData.count} peserta.`)
    : cleanPrompt;

  try {
    const systemPrompt = buildCopilotSystemPrompt(context);
    const history = Array.isArray(context.conversationHistory)
      ? context.conversationHistory.slice(-6).map(m => ({
        role: m.role === 'assistant' ? 'assistant' : 'user',
        content: String(m.text || m.content || '').slice(0, 600)
      }))
      : [];

    const raw = await callAiApi({
      prompt: promptForLlm,
      systemPrompt,
      conversationHistory: history,
      preferredApiId: context.preferredApiId || undefined,
      maxOutputTokens: 1800,
      timeoutMs: 24000
    });

    const cleaned = cleanJsonOutput(raw);
    const jsonMatch = cleaned.match(/\{[\s\S]*\}/);
    if (!jsonMatch) return heuristicPlan;
    const parsed = JSON.parse(jsonMatch[0]);

    // Validasi & konversi assetQueries -> assetAdds menggunakan katalog 127 SVG asli
    const assetAdds = [];
    const seenAssets = new Set();
    if (Array.isArray(parsed.assetQueries)) {
      for (const q of parsed.assetQueries.slice(0, 3)) {
        const direct = CERTIFICATE_ASSET_LIBRARY.find(a => a.id === q);
        if (direct && !seenAssets.has(direct.id)) {
          seenAssets.add(direct.id);
          assetAdds.push({ assetId: direct.id, slot: 'side-accent' });
        } else {
          for (const hit of findMatchingAssetsForText(String(q), 1)) {
            if (!seenAssets.has(hit.asset.id)) {
              seenAssets.add(hit.asset.id);
              assetAdds.push({ assetId: hit.asset.id, slot: hit.slot });
            }
          }
        }
      }
    }
    if (assetAdds.length === 0 && Array.isArray(heuristicPlan.assetAdds) && heuristicPlan.assetAdds.length > 0) {
      assetAdds.push(...heuristicPlan.assetAdds);
    }

    const mode = parsed.mode === 'scratch'
      ? (heuristicPlan.batchData?.detected ? 'mixed' : 'scratch')
      : (heuristicPlan.batchData?.detected ? 'mixed' : (parsed.mode || heuristicPlan.mode));

    let reply = String(parsed.reply || heuristicPlan.reply || 'Perubahan desain telah diterapkan ke kanvas.').trim();
    if (heuristicPlan.batchData?.detected && !/peserta|massal|mail\s*merge/i.test(reply)) {
      reply += ` Saya juga langsung memasukkan **${heuristicPlan.batchData.count} peserta** ke Mail Merge Massal.`;
    }

    return {
      mode,
      source: 'llm',
      reply,
      scratchRecipe: parsed.mode === 'scratch' ? buildScratchThemeRecipe(promptForLlm, context.schoolProfile) : null,
      configPatch: parsed.configPatch && typeof parsed.configPatch === 'object' ? parsed.configPatch : heuristicPlan.configPatch,
      elementOps: Array.isArray(parsed.elementOps) && parsed.elementOps.length > 0 ? parsed.elementOps : heuristicPlan.elementOps,
      assetAdds,
      assetRemovals: heuristicPlan.assetRemovals || [],
      customTextAdds: Array.isArray(parsed.customTextAdds) ? parsed.customTextAdds : heuristicPlan.customTextAdds,
      backPagePatch: parsed.backPagePatch || heuristicPlan.backPagePatch,
      batchData: heuristicPlan.batchData || null
    };
  } catch {
    return heuristicPlan;
  }
}

// ============================================================================
// 6. ATOMIC PLAN APPLIER (PURE, SAFE, UNDO-FRIENDLY)
// ============================================================================

function computeAssetPlacement(slot = 'side-accent', existingCount = 0) {
  if (slot === 'top-ornament') return { xPct: 50, yPct: 16, wPx: 140, hPx: 140 };
  if (slot === 'ribbon') return { xPct: 50, yPct: 62, wPx: 320, hPx: 92 };
  if (slot === 'divider') return { xPct: 50, yPct: 51, wPx: 420, hPx: 42 };
  if (slot === 'seal') return { xPct: 22, yPct: 77, wPx: 150, hPx: 150 };
  if (slot === 'bottom-accent') return { xPct: 50, yPct: 89, wPx: 480, hPx: 90 };
  if (slot === 'corner-pair') {
    const alt = existingCount % 2 === 1;
    return alt
      ? { xPct: 86, yPct: 18, wPx: 170, hPx: 170, flipX: true }
      : { xPct: 14, yPct: 18, wPx: 170, hPx: 170 };
  }
  // side-accent (piala / medali di kanan/kiri tengah-bawah agar tidak menabrak nama)
  return existingCount % 2 === 0
    ? { xPct: 17, yPct: 68, wPx: 165, hPx: 165 }
    : { xPct: 83, yPct: 68, wPx: 165, hPx: 165 };
}

/**
 * Menerapkan rencana AI (`plan`) secara atomik pada salinan `config` sertifikat.
 * Tidak memutasi objek asli; mengembalikan `{ nextConfig, changesSummary, batchData, focusElementId }`.
 */
export function applyCertificateAiPlan(currentConfig = {}, plan = {}, schoolProfile = DEFAULT_SCHOOL_PROFILE) {
  let next = JSON.parse(JSON.stringify(currentConfig || {}));
  const changesSummary = [];
  let focusElementId = '';

  // 1. Jika mode SCRATCH (buat dari 0), bangun konfigurasi utuh terlebih dahulu
  if (plan.scratchRecipe) {
    const r = plan.scratchRecipe;
    const baseTpl = getCertificateTemplateById(r.baseTemplateId);
    next = buildConfigFromTemplate(next, baseTpl, { applySampleCopy: false });
    next.paperSize = r.paperSize || 'A4';
    next.orientation = r.orientation || 'landscape';
    next.accentColor = r.accentColor;
    next.secondaryColor = r.secondaryColor;
    next.textColor = r.textColor;
    next.title = r.title;
    next.subtitle = r.subtitle;
    next.preRoleText = r.preRoleText;
    next.roleBadge = r.roleBadge;
    next.bodyText = r.bodyText;
    next.customImages = [];
    next.customTexts = [];
    next.customShapes = [];
    next.customPaths = [];
    next.frameBlueprint = null;

    if (r.bgPreset) {
      next.bgMode = r.bgPreset.mode;
      next.bgColor1 = r.bgPreset.c1;
      next.bgColor2 = r.bgPreset.c2;
      next.bgColor3 = r.bgPreset.c3;
      next.bgAngle = r.bgPreset.angle ?? 135;
      next.bgLightGlow = r.bgPreset.glow ?? 24;
      next.bgShimmer = r.bgPreset.shimmer ?? 18;
      next.bgVignette = r.bgPreset.vignette ?? 14;
      next.bgPattern = r.bgPattern || r.bgPreset.pattern || 'linen';
    }
    if (r.framePreset) {
      next.frameStyle = r.framePreset.style;
      next.frameFinish = r.framePreset.finish;
      next.frameTexture = r.framePreset.texture;
      next.frameWidth = r.framePreset.width ?? 16;
      next.frameInset = r.framePreset.inset ?? 22;
      next.frameRadius = r.framePreset.radius ?? 8;
      next.frameGlow = r.framePreset.glow ?? 18;
      next.frameSheen = r.framePreset.sheen ?? 24;
      next.frameShadow = r.framePreset.shadow ?? 20;
      next.frameColor3 = r.framePreset.c3 || r.secondaryColor;
    }

    // Atur ulang posisi & gaya elemen standar agar cocok tema baru
    next.elements = createDefaultCertificateElements(baseTpl);
    if (next.elements.title) {
      next.elements.title.fontFamily = r.titleFont;
      next.elements.title.color = r.isDarkLuxury ? '#f5d76e' : r.accentColor;
      next.elements.title.textEffect = r.titleEffect || 'gold-foil';
    }
    if (next.elements.recipientName) {
      next.elements.recipientName.fontFamily = r.nameFont;
      next.elements.recipientName.color = r.isDarkLuxury ? '#ffffff' : r.accentColor;
    }
    if (next.elements.roleBadge) {
      next.elements.roleBadge.color = r.isDarkLuxury ? '#f5d76e' : r.secondaryColor;
    }
    const textIds = ['headerFoundation', 'headerSchool', 'headerAddress', 'nomor', 'subtitle', 'preRoleText', 'bodyText', 'sigDate', 'sigTitle', 'sigName', 'sigNip'];
    for (const tid of textIds) {
      if (next.elements[tid]) {
        next.elements[tid].color = r.textColor;
      }
    }
    changesSummary.push(`Desain baru dari 0 (${next.paperSize} ${next.orientation})`);
    focusElementId = 'recipientName';
  }

  // 2. Terapkan configPatch (baik dari LLM maupun heuristik)
  const patch = plan.configPatch;
  if (patch && typeof patch === 'object') {
    if (patch._resetLayout) {
      const baseTpl = getCertificateTemplateById(next.templateId);
      next.elements = createDefaultCertificateElements(baseTpl);
      changesSummary.push('Tata letak dirapikan ke standar proporsional');
    }

    if (patch.bgPresetId) {
      const bp = CERTIFICATE_BG_PRESETS.find(p => p.id === patch.bgPresetId);
      if (bp) {
        next.bgMode = bp.mode;
        next.bgColor1 = bp.c1;
        next.bgColor2 = bp.c2;
        next.bgColor3 = bp.c3;
        next.bgAngle = bp.angle ?? 135;
        next.bgLightGlow = bp.glow ?? 24;
        next.bgShimmer = bp.shimmer ?? 18;
        next.bgVignette = bp.vignette ?? 14;
        if (bp.pattern) next.bgPattern = bp.pattern;
        changesSummary.push(`Latar: ${bp.name}`);
      }
    }

    if (patch.framePresetId) {
      const fp = CERTIFICATE_FRAME_PRESETS.find(p => p.id === patch.framePresetId);
      if (fp) {
        next.frameStyle = fp.style;
        next.frameFinish = fp.finish;
        next.frameTexture = fp.texture;
        next.accentColor = fp.accent;
        next.secondaryColor = fp.secondary;
        next.frameColor3 = fp.c3 || fp.secondary;
        next.frameWidth = fp.width ?? 16;
        next.frameGlow = fp.glow ?? 16;
        next.frameSheen = fp.sheen ?? 24;
        next.frameShadow = fp.shadow ?? 20;
        next.frameBlueprint = null;
        changesSummary.push(`Bingkai: ${fp.name}`);
      }
    }

    const allowedDirectKeys = [
      'paperSize', 'orientation', 'accentColor', 'secondaryColor', 'textColor',
      'bgMode', 'bgColor1', 'bgColor2', 'bgColor3', 'bgAngle', 'bgLightGlow',
      'bgLightColor', 'bgShimmer', 'bgVignette', 'bgPattern', 'bgPatternOpacity',
      'bgPatternColor', 'frameStyle', 'frameFinish', 'frameTexture', 'frameWidth',
      'frameInset', 'frameRadius', 'frameGlow', 'frameGlowColor', 'frameSheen',
      'frameShadow', 'frameColor3', 'frameBlueprint', 'title', 'subtitle',
      'recipientName', 'preRoleText', 'roleBadge', 'bodyText', 'nomorSertifikat',
      'eventDatePlace', 'signerTitle', 'signerName', 'signerNip',
      'foundationText', 'schoolNameText', 'schoolAddressText', 'rolePillStyle'
    ];
    const validPaper = new Set(['A4', 'F4', 'A5']);
    const validOrient = new Set(['landscape', 'portrait']);

    for (const k of allowedDirectKeys) {
      if (patch[k] === undefined || patch[k] === null) continue;
      if (k === 'paperSize' && !validPaper.has(patch[k])) continue;
      if (k === 'orientation' && !validOrient.has(patch[k])) continue;
      if (k === 'bgPattern' && !CERTIFICATE_BG_PATTERNS.some(p => p.id === patch[k])) continue;
      if (k === 'frameStyle' && !CERTIFICATE_FRAME_STYLES.some(s => s.id === patch[k])) continue;
      if (k === 'frameFinish' && !CERTIFICATE_FRAME_FINISHES.some(f => f.id === patch[k])) continue;
      if (k === 'frameTexture' && !CERTIFICATE_FRAME_TEXTURES.some(t => t.id === patch[k])) continue;
      next[k] = patch[k];
    }

    // Jika textColor berubah (mis. pindah ke tema gelap VIP), perbarui warna teks elemen standar agar terbaca kontras
    if (patch.textColor && next.elements) {
      const darkMode = /^#(f|e|d|c|b)/i.test(patch.textColor);
      for (const tid of ['headerFoundation', 'headerSchool', 'headerAddress', 'nomor', 'subtitle', 'preRoleText', 'bodyText', 'sigDate', 'sigTitle', 'sigName', 'sigNip']) {
        if (next.elements[tid]) next.elements[tid].color = patch.textColor;
      }
      if (darkMode) {
        if (next.elements.recipientName) next.elements.recipientName.color = '#ffffff';
        if (next.elements.title) next.elements.title.color = patch.accentColor || '#f5d76e';
      }
    }
  }

  // 3. Terapkan elementOps (ubah posisi, ukuran, font, warna, efek, visibilitas, kunci)
  const validEffectIds = new Set(CERTIFICATE_TEXT_EFFECTS.map(e => e.id));
  if (Array.isArray(plan.elementOps)) {
    for (const op of plan.elementOps) {
      if (!op || !op.id) continue;
      const ref = getObjectRef(next, op.id);
      if (!ref) continue;
      if (op.locked !== undefined) ref.locked = Boolean(op.locked);
      if (ref.locked && op.locked !== false) continue;

      if (typeof op.xPct === 'number' && Number.isFinite(op.xPct)) {
        ref.xPct = Math.max(4, Math.min(96, op.xPct));
      } else if (typeof op.dxPct === 'number' && Number.isFinite(op.dxPct)) {
        ref.xPct = Math.max(4, Math.min(96, (Number(ref.xPct) || 50) + op.dxPct));
      }

      if (typeof op.yPct === 'number' && Number.isFinite(op.yPct)) {
        ref.yPct = Math.max(4, Math.min(96, op.yPct));
      } else if (typeof op.dyPct === 'number' && Number.isFinite(op.dyPct)) {
        ref.yPct = Math.max(4, Math.min(96, (Number(ref.yPct) || 50) + op.dyPct));
      }

      if (typeof op.fontSize === 'number' && Number.isFinite(op.fontSize)) {
        if (ref.sizePx !== undefined) ref.sizePx = Math.max(36, Math.min(360, op.fontSize));
        else ref.fontSize = Math.max(12, Math.min(180, op.fontSize));
      } else if (typeof op.fontSizeDelta === 'number' && Number.isFinite(op.fontSizeDelta)) {
        if (ref.sizePx !== undefined) {
          ref.sizePx = Math.max(36, Math.min(360, (Number(ref.sizePx) || 104) + op.fontSizeDelta * 2));
        } else if (ref.wPx !== undefined && ref.hPx !== undefined) {
          const factor = op.fontSizeDelta > 0 ? 1.18 : 0.85;
          ref.wPx = Math.max(36, Math.min(900, Math.round(ref.wPx * factor)));
          ref.hPx = Math.max(36, Math.min(900, Math.round(ref.hPx * factor)));
        } else {
          ref.fontSize = Math.max(12, Math.min(180, (Number(ref.fontSize) || 28) + op.fontSizeDelta));
        }
      }

      if (typeof op.fontFamily === 'string' && op.fontFamily.trim()) ref.fontFamily = op.fontFamily.trim();
      if (typeof op.color === 'string' && /^#[0-9a-f]{3,8}$/i.test(op.color.trim())) ref.color = op.color.trim();
      if (typeof op.bold === 'boolean') ref.bold = op.bold;
      if (typeof op.italic === 'boolean') ref.italic = op.italic;
      if (typeof op.underline === 'boolean') ref.underline = op.underline;
      if (op.align && ['left', 'center', 'right'].includes(op.align)) ref.align = op.align;
      if (op.textEffect && validEffectIds.has(op.textEffect)) ref.textEffect = op.textEffect;
      if (typeof op.visible === 'boolean') ref.visible = op.visible;
      if (typeof op.text === 'string' && op.text.trim()) {
        if (ref.text !== undefined) ref.text = op.text.trim();
      }
      if (!focusElementId) focusElementId = op.id;
    }
    if (plan.elementOps.length > 0) {
      changesSummary.push(`Menyesuaikan ${plan.elementOps.length} komponen kanvas`);
    }
  }

  // 4. Hapus aset dekoratif jika diminta
  if (Array.isArray(plan.assetRemovals) && plan.assetRemovals.includes('all-decorative')) {
    next.customImages = [];
    changesSummary.push('Ornamen dekoratif dibersihkan');
  }

  // 5. Tambahkan aset SVG dari katalog 127 aset
  if (Array.isArray(plan.assetAdds) && plan.assetAdds.length > 0) {
    if (!Array.isArray(next.customImages)) next.customImages = [];
    for (const add of plan.assetAdds) {
      const asset = CERTIFICATE_ASSET_LIBRARY.find(a => a.id === add.assetId);
      if (!asset) continue;
      const place = computeAssetPlacement(add.slot, next.customImages.length);
      const imgEl = createCertificateImageElement(asset.src, {
        label: asset.name,
        xPct: add.xPct ?? place.xPct,
        yPct: add.yPct ?? place.yPct,
        wPx: add.wPx ?? asset.wPx ?? place.wPx,
        hPx: add.hPx ?? asset.hPx ?? place.hPx,
        flipX: Boolean(place.flipX)
      });
      next.customImages.push(imgEl);
      focusElementId = imgEl.id;
      changesSummary.push(`Aset: ${asset.name}`);
    }
  }

  // 6. Tambahkan teks bebas baru jika diminta
  if (Array.isArray(plan.customTextAdds) && plan.customTextAdds.length > 0) {
    if (!Array.isArray(next.customTexts)) next.customTexts = [];
    for (const ct of plan.customTextAdds) {
      if (!ct?.text) continue;
      const id = `ctext_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 5)}`;
      next.customTexts.push({
        id,
        label: String(ct.text).slice(0, 26),
        text: String(ct.text),
        xPct: Number(ct.xPct) || 50,
        yPct: Number(ct.yPct) || 85,
        fontSize: Number(ct.fontSize) || 24,
        fontFamily: ct.fontFamily || "'Montserrat', sans-serif",
        color: ct.color || next.textColor || '#1f2937',
        bold: Boolean(ct.bold),
        italic: Boolean(ct.italic),
        underline: false,
        align: 'center',
        visible: true,
        locked: false
      });
      focusElementId = id;
      changesSummary.push(`Teks baru: "${String(ct.text).slice(0, 24)}"`);
    }
  }

  // 7. Halaman Belakang (Transkrip Nilai)
  if (plan.backPagePatch && typeof plan.backPagePatch === 'object') {
    const baseBp = next.backPage || createDefaultBackPageConfig();
    next.backPage = {
      ...baseBp,
      ...plan.backPagePatch,
      rows: Array.isArray(plan.backPagePatch.rows) && plan.backPagePatch.rows.length > 0
        ? plan.backPagePatch.rows
        : (baseBp.rows || [])
    };
    changesSummary.push(next.backPage.enabled ? 'Halaman 2 (Transkrip) aktif' : 'Halaman 2 nonaktif');
  }

  // 8. Jika ada data Mail Merge dari paste, sinkronkan nama peserta pertama ke preview awal
  if (plan.batchData?.detected && plan.batchData.rows.length > 0) {
    const first = plan.batchData.rows[0];
    const nameCol = plan.batchData.mapping?.nameCol;
    const roleCol = plan.batchData.mapping?.roleCol;
    if (nameCol && first[nameCol]) next.recipientName = first[nameCol];
    if (roleCol && first[roleCol]) next.roleBadge = first[roleCol];
    changesSummary.push(`Mail Merge siap: ${plan.batchData.count} peserta`);
  }

  ensureLayerOrder(next);

  return {
    nextConfig: next,
    changesSummary,
    batchData: plan.batchData?.detected ? plan.batchData : null,
    focusElementId
  };
}

export const AI_COPILOT_QUICK_PROMPTS = Object.freeze([
  {
    id: 'scratch-tahfidz',
    label: 'Buat dari 0: Tahfidz Hijau Emas',
    prompt: 'Buat dari 0 sertifikat lomba tahfidz nuansa hijau emas hangat dengan gambar masjid dan piala'
  },
  {
    id: 'scratch-juara',
    label: 'Buat dari 0: Piagam Juara VIP',
    prompt: 'Buat dari 0 piagam penghargaan juara 1 tema hitam emas mewah VIP dengan piala emas'
  },
  {
    id: 'scratch-batik',
    label: 'Buat dari 0: Seminar Batik Nusantara',
    prompt: 'Buat dari 0 sertifikat seminar pendidikan nuansa batik sogan hangat elegan'
  },
  {
    id: 'edit-name',
    label: 'Perbesar & Emaskan Nama',
    prompt: 'Geser nama penerima agak naik sedikit, perbesar hurufnya, dan kasih efek emas mewah'
  },
  {
    id: 'sample-batch',
    label: 'Contoh Paste Daftar Nama Massal',
    prompt: 'Buatkan massal untuk daftar peserta berikut:\n1. Ahmad Fauzi Ramadhan - Juara 1 - XI TKJ 1\n2. Siti Aisyah Putri - Juara 2 - X RPL 2\n3. Muhammad Rizki Pratama - Juara 3 - XII DKV 1\n4. Dewi Lestari - Peserta Terbaik - XI AKL 1\n5. Hendra Wijaya - Peserta Aktif - X TKJ 2'
  }
]);
