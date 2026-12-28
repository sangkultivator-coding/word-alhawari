/**
 * certAiCopilot.js — Mesin AI Art Director Generatif Bebas, Canvas Vision,
 * Sintesis SVG Kustom, Self-Critique Loop & Section-Aware Paste-to-Mail-Merge
 * untuk CertiPro Mode AI.
 *
 * Fitur Kunci:
 * 1. Pemisahan tegas antara TEKS PERINTAH/KONSEP BRIEF vs DATA PESERTA NYATA:
 *    kalimat deskripsi konsep/desain/warna/bingkai/ketentuan TIDAK PERNAH
 *    bocor menjadi nama siswa, predikat, atau nomor sertifikat.
 * 2. Mendukung format data siswa berjenjang per kelas (`Kelas X DPIB:\n1. Ahmad...`
 *    maupun `**KELAS X DPIB**\n- Peringkat 1: Ahmad...`), auto-inferensi Peringkat 1/2/3,
 *    TSV/CSV Excel, daftar WhatsApp, dan kalimat inline.
 * 3. Ekstraksi mendalam spesifikasi visual: 3-warna harmonis (Marun-Oranye-Putih,
 *    Oranye-Putih-Abu, dll.), bingkai berlapis double/triple border, nama juara
 *    efek GOLD METALLIC + Serif Elegan, serta medali dinamis Emas/Perak/Perunggu
 *    otomatis sesuai peringkat peserta!
 * 4. Canvas Vision + 2-Pass Art Director Self-Critique + Collision Solver matematis
 *    + proteksi profil kepala sekolah asli.
 */

import { callAiApi, cleanJsonOutput } from '../ai/client.js';
import { DEFAULT_SCHOOL_PROFILE } from './schoolProfile.js';
import { createShapeObject, ensureLayerOrder, getObjectRef } from './certCanvasEngine.js';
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
// 1. KAMUS WARNA, UTILITAS HEX & ELEMEN
// ============================================================================

export const CASUAL_COLOR_MAP = Object.freeze([
  { keys: ['merah marun', 'marun', 'maroon', 'merah tua', 'merah hati', 'burgundy', 'crimson'], hex: '#881337', family: 'red', label: 'Merah Marun' },
  { keys: ['orange tua', 'oranye tua', 'jingga tua', 'burnt orange', 'dark orange'], hex: '#9a3412', family: 'orange', label: 'Oranye Tua Premium' },
  { keys: ['orange', 'oranye', 'jingga', 'amber'], hex: '#ea580c', family: 'orange', label: 'Oranye Modern' },
  { keys: ['emas muda', 'sampanye', 'champagne', 'gold muda', 'kuning gading'], hex: '#d4af37', family: 'gold', label: 'Emas Sampanye' },
  { keys: ['rose gold', 'mawar emas', 'pink emas'], hex: '#b76e79', family: 'rose', label: 'Rose Gold' },
  { keys: ['emas', 'gold', 'keemasan', 'kuning emas'], hex: '#b8860b', family: 'gold', label: 'Emas Mewah' },
  { keys: ['hijau tua', 'emerald tua', 'hijau gelap', 'hijau botol'], hex: '#064e3b', family: 'green', label: 'Hijau Zamrud Tua' },
  { keys: ['hijau islami', 'hijau zamrud', 'zamrud', 'emerald', 'hijau'], hex: '#0f5c44', family: 'green', label: 'Hijau Zamrud' },
  { keys: ['hijau muda', 'sage', 'mint', 'hijau daun', 'hijau pastel'], hex: '#2f7d57', family: 'green', label: 'Hijau Sage' },
  { keys: ['biru tua', 'navy', 'biru dongker', 'dongker', 'biru gelap', 'royal navy'], hex: '#1e3a5f', family: 'blue', label: 'Biru Navy' },
  { keys: ['biru royal', 'biru elegan', 'biru'], hex: '#1d4ed8', family: 'blue', label: 'Biru Royal' },
  { keys: ['biru muda', 'biru langit', 'sky blue', 'biru cerah'], hex: '#0284c7', family: 'blue', label: 'Biru Langit' },
  { keys: ['toska', 'tosca', 'teal', 'pirus', 'biru hijau'], hex: '#0f766e', family: 'teal', label: 'Toska Elegan' },
  { keys: ['merah', 'red', 'merah terang'], hex: '#b91c1c', family: 'red', label: 'Merah Tegas' },
  { keys: ['ungu', 'violet', 'purple', 'lavender'], hex: '#5b21b6', family: 'purple', label: 'Ungu Royal' },
  { keys: ['coklat', 'cokelat', 'sogan', 'batik', 'kayu', 'tembaga', 'bronze', 'perunggu'], hex: '#784421', family: 'brown', label: 'Cokelat Sogan' },
  { keys: ['kuning', 'yellow'], hex: '#ca8a04', family: 'gold', label: 'Kuning Emas' },
  { keys: ['pink', 'merah muda', 'rose', 'mawar'], hex: '#be185d', family: 'rose', label: 'Merah Muda' },
  { keys: ['hitam', 'black', 'gelap', 'obsidian', 'dark'], hex: '#111827', family: 'dark', label: 'Hitam Obsidian' },
  { keys: ['putih', 'white', 'bersih', 'polos putih'], hex: '#ffffff', family: 'neutral', label: 'Putih Bersih' },
  { keys: ['krem', 'cream', 'gading', 'ivory', 'hangat'], hex: '#faf3e0', family: 'warm', label: 'Krem Gading' },
  { keys: ['abu-abu muda', 'abu muda', 'light gray', 'light grey'], hex: '#e2e8f0', family: 'neutral', label: 'Abu-abu Muda' },
  { keys: ['abu', 'abu-abu', 'grey', 'gray', 'slate'], hex: '#475569', family: 'neutral', label: 'Abu Elegan' },
  { keys: ['perak', 'silver', 'platinum'], hex: '#94a3b8', family: 'neutral', label: 'Perak Platinum' }
]);

const ELEMENT_LABEL_ID = Object.freeze({
  headerFoundation: 'Nama Yayasan',
  headerSchool: 'Nama Sekolah / Lembaga',
  headerAddress: 'Alamat Instansi',
  title: 'Judul Sertifikat',
  nomor: 'Nomor Sertifikat',
  subtitle: 'Subjudul / Pengantar',
  recipientName: 'Nama Penerima',
  preRole: 'Teks Pengantar Predikat',
  roleBadge: 'Predikat / Peringkat',
  bodyText: 'Isi / Kalimat Penghargaan',
  sigDate: 'Tanggal & Tempat TTD',
  sigTitle: 'Jabatan Penandatangan',
  sigName: 'Nama Penandatangan',
  sigNip: 'NIP / Identitas Pejabat',
  sigImage: 'Gambar Tanda Tangan',
  logoLeft: 'Logo Kiri',
  logoRight: 'Logo Kanan',
  qrBlock: 'Cap Legal QR Asli'
});

function hexToRgb(hex = '#000000') {
  const clean = String(hex || '').replace('#', '').trim();
  const full = clean.length === 3 ? clean.split('').map(c => c + c).join('') : clean.padEnd(6, '0').slice(0, 6);
  const num = parseInt(full, 16);
  if (!Number.isFinite(num)) return { r: 0, g: 0, b: 0 };
  return { r: (num >> 16) & 255, g: (num >> 8) & 255, b: num & 255 };
}

function rgbToHex(r, g, b) {
  const clamp = (v) => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, '0');
  return `#${clamp(r)}${clamp(g)}${clamp(b)}`;
}

function mixHex(hexA, hexB, ratio = 0.5) {
  const a = hexToRgb(hexA);
  const b = hexToRgb(hexB);
  const t = Math.max(0, Math.min(1, ratio));
  return rgbToHex(a.r + (b.r - a.r) * t, a.g + (b.g - a.g) * t, a.b + (b.b - a.b) * t);
}

function colorDistance(hexA, hexB) {
  const a = hexToRgb(hexA);
  const b = hexToRgb(hexB);
  return Math.hypot(a.r - b.r, a.g - b.g, a.b - b.b);
}

const ROLE_HINT_RE = /\b(juara(\s+(i{1,3}|iv|v|vi|1|2|3|4|5|harapan(\s*\d|i{1,3})?|umum|favorit|utama|terbaik))?|peringkat(\s+(i{1,3}|iv|v|1|2|3|4|5|pertama|kedua|ketiga|terbaik|\d+))?|peserta(\s+terbaik|\s+aktif)?|panitia(\s+\w+)?|narasumber|pemateri|pembicara|moderator|pembina|mentor|instruktur|pelatih|wisudawan(\s+terbaik)?|lulus(\s+\w+)?|kompeten(\s+\w+)?|sangat\s+baik|baik\s+sekali|terbaik|teladan|berprestasi|ketua(\s+\w+)?|sekretaris|bendahara|anggota|relawan|volunteer|finalis|medali\s+(emas|perak|perunggu)|cum\s*laude|hafidz|hafidzah|tahfidz(\s+\d+\s*juz)?)\b/i;

const EXTRA_HINT_RE = /\b(kelas\s+[a-z0-9\-\s]+|kls\.?\s*\w+|(x|xi|xii|vii|viii|ix)\s+(dpib|dkv|atph|tkj|rpl|akl|otkp|bdp|tbsm|tkr|ipa|ips|mipa|[a-z0-9\-]+)|(smk|smp|sma|mts|ma|sd|mi|sdn|smpn|sman|smkn|universitas|politeknik|instansi|pt\.?|cv\.?|yayasan)\b|\d+\s*juz)/i;

const NOMOR_HINT_RE = /^(\d{2,4}(\.\d+)?\/[A-Za-z0-9.\-\/]+|no\.?\s*[:#]?\s*[A-Za-z0-9.\-\/]{4,}|sert[\-\/][A-Za-z0-9.\-\/]+)$/i;

// Kata kunci kalimat perintah / spesifikasi desain — TIDAK BOLEH PERNAH dianggap sebagai nama manusia!
const PROSE_OR_SPEC_KEYWORD_RE = /\b(desain|sertifikat|piagam|syahadah|template|background|latar|bingkai|border|ornamen|watermark|motif|pola|aksen|sudut|garis|lengkung|ukiran|geometris|simetris|warna|marun|oranye|orange|putih|emas|perak|perunggu|metallic|gradasi|kilau|highlight|emboss|dimensional|tipografi|font|serif|sans|huruf|judul|subjudul|peringkat\s+akademik|simbol\s+medali|emblem|ukuran\s+a4|resolusi|siap\s+cetak|komposisi|logo\s+sekolah|nama\s+sekolah|nama\s+siswa|kompetensi\s+keahlian|tahun\s+pelajaran|tanda\s+tangan|stempel|ketentuan|konsep|prioritas|detail|karakter|elegan|megah|formal|berkelas|institusi|pendidikan|profesional|harmonis|hindari|berlebihan|artistik|polos|tekstur|kertas|premium|halus|transparan|abstrak|terinspirasi|arsitektur|identitas|bersih|mudah\s+dibaca|berlapis|double|triple|klasik|tegas|eksklusif|sederhana|fokus|terbesar|tenggelam|tampilan|angka|dikenali|setiap|semua|memakai|tajam|pecah|salah\s+eja|menutupi|ramai|poster|promosi|lakukan|buatkan|tambahkan|berikan|gunakan|pastikan|jangan|kombinasikan|terapkan|harus|memiliki|sebagai|untuk\s+keseluruhan|bidang\s+sertifikat|bagian\s+tengah|bagian\s+atas|sisi\s+kiri|sisi\s+kanan|area\s+tengah|ruang\s+stempel|urutan\s+peringkat|masing-masing)\b/i;

const CLASS_CODE_ONLY_RE = /^(?:kelas\s+)?(?:x|xi|xii|vii|viii|ix|10|11|12)(?:\s+[a-z]{2,6}(?:\s*\d)?)?$/i;

// ============================================================================
// 2. SINTESIS & SANITASI GRAFIS SVG KUSTOM (TERMASUK MEDALI DINAMIS EMAS/PERAK/PERUNGGU)
// ============================================================================

export function sanitizeAndEncodeAiSvg(rawSvg = '') {
  let svg = String(rawSvg || '').trim();
  if (!svg || !/<svg[\s>]/i.test(svg)) return '';
  const match = svg.match(/<svg[\s\S]*<\/svg>/i);
  if (!match) return '';
  svg = match[0];

  svg = svg
    .replace(/<script[\s\S]*?<\/script>/gi, '')
    .replace(/<foreignObject[\s\S]*?<\/foreignObject>/gi, '')
    .replace(/<iframe[\s\S]*?<\/iframe>/gi, '')
    .replace(/\son[a-z]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, '')
    .replace(/javascript\s*:/gi, '')
    .replace(/xlink:href\s*=\s*["']\s*(?:https?:|file:|data:(?!image\/))/gi, '');

  if (!/\bxmlns=/.test(svg)) {
    svg = svg.replace(/<svg\b/i, '<svg xmlns="http://www.w3.org/2000/svg"');
  }
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
}

/**
 * Membangun SVG Medali Eksekutif berdasarkan tier peringkat ('gold' | 'silver' | 'bronze')
 * dengan pita serasi warna utama & aksen sertifikat.
 */
export function buildRankMedalSvgDataUrl({
  tier = 'gold',
  ribbonPrimary = '#881337',
  ribbonSecondary = '#ea580c',
  rankNumber = '1'
} = {}) {
  const palettes = {
    gold: { hi: '#fef9c3', mid: '#f59e0b', deep: '#92400e', rim: '#fde68a', num: '#fffbeb' },
    silver: { hi: '#f8fafc', mid: '#94a3b8', deep: '#475569', rim: '#e2e8f0', num: '#ffffff' },
    bronze: { hi: '#fed7aa', mid: '#c26d3a', deep: '#7c2d12', rim: '#fdba74', num: '#fff7ed' }
  };
  const p = palettes[tier] || palettes.gold;
  const r1 = ribbonPrimary || '#881337';
  const r2 = ribbonSecondary || '#ea580c';
  const badgeText = String(rankNumber || '').trim();

  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 220 260">
    <defs>
      <linearGradient id="mOuter" x1="0" y1="0" x2="1" y2="1">
        <stop offset="0%" stop-color="${p.hi}"/>
        <stop offset="50%" stop-color="${p.mid}"/>
        <stop offset="100%" stop-color="${p.deep}"/>
      </linearGradient>
      <linearGradient id="mInner" x1="0" y1="0" x2="0" y2="1">
        <stop offset="0%" stop-color="${p.mid}"/>
        <stop offset="55%" stop-color="${p.deep}"/>
        <stop offset="100%" stop-color="${p.mid}"/>
      </linearGradient>
    </defs>
    <!-- Pita ekor bawah warna identitas -->
    <polygon points="72,156 106,156 90,250 70,228 48,246" fill="${r1}"/>
    <polygon points="148,156 114,156 130,250 150,228 172,246" fill="${r2}"/>
    <polygon points="78,160 98,160 86,236 74,222" fill="#ffffff" opacity="0.18"/>
    <polygon points="142,160 122,160 134,236 146,222" fill="#ffffff" opacity="0.14"/>
    <!-- Medali berlapis -->
    <circle cx="110" cy="106" r="76" fill="url(#mOuter)"/>
    <circle cx="110" cy="106" r="65" fill="url(#mInner)" stroke="${p.rim}" stroke-width="2.6"/>
    <circle cx="110" cy="106" r="54" fill="none" stroke="${p.hi}" stroke-width="1.5" stroke-dasharray="4 4" opacity="0.88"/>
    ${badgeText
      ? `<text x="110" y="124" text-anchor="middle" font-family="Georgia, serif" font-weight="800" font-size="60" fill="${p.num}" stroke="${p.deep}" stroke-width="1.2">${badgeText}</text>`
      : `<polygon points="110,66 121,92 149,94 127,112 134,139 110,124 86,139 93,112 71,94 99,92" fill="${p.num}" stroke="${p.deep}" stroke-width="1.4"/>`}
  </svg>`;
  return sanitizeAndEncodeAiSvg(svg);
}

/**
 * Mensintesis grafis SVG vektor kustom 100% sesuai palet brief:
 * - Watermark artistik transparan di tengah (`behindText: true`),
 * - Ornamen sudut klasik/geometris simetris 4 sudut + aksen sisi kiri-kanan (`behindText: true`),
 * - Medali dinamis (Emas/Perak/Perunggu otomatis sesuai peringkat!).
 */
export function synthesizeBespokeSvgArt({
  primaryColor = '#881337',
  darkAccent = '#ea580c',
  supportColor = '#e2e8f0',
  motif = 'geometric', // 'geometric' | 'classic-award' | 'islamic' | 'botanical'
  includeWatermark = true,
  includeCorners = true,
  includeSideAccents = false,
  includeMedal = true,
  dynamicRankMedal = false
} = {}) {
  const c1 = primaryColor || '#881337';
  const c2 = darkAccent || '#ea580c';
  const cSoft = mixHex(c1, '#ffffff', 0.78);
  const cLight = supportColor || '#e2e8f0';
  const items = [];

  // 1. CORAK TRANSPARAN ARTISTIK TENGAH (di belakang teks)
  if (includeWatermark) {
    let innerArt = '';
    if (motif === 'islamic') {
      innerArt = `
        <g stroke="${c1}" fill="none" stroke-width="1.4" opacity="0.12">
          <circle cx="250" cy="250" r="215"/>
          <circle cx="250" cy="250" r="172" stroke-dasharray="6 6"/>
          <polygon points="250,42 308,142 424,142 366,250 424,358 308,358 250,458 192,358 76,358 134,250 76,142 192,142"/>
          <polygon points="250,74 295,155 390,155 344,250 390,345 295,345 250,426 205,345 110,345 156,250 110,155 205,155" transform="rotate(30 250 250)"/>
          <circle cx="250" cy="250" r="88" stroke="${c2}" stroke-width="1.2"/>
        </g>`;
    } else if (motif === 'botanical') {
      innerArt = `
        <g stroke="${c1}" fill="none" stroke-width="1.5" opacity="0.12">
          <circle cx="250" cy="250" r="210"/>
          <circle cx="250" cy="250" r="185" stroke-dasharray="4 7"/>
          <ellipse cx="250" cy="115" rx="34" ry="86" transform="rotate(0 250 250)"/>
          <ellipse cx="250" cy="115" rx="34" ry="86" transform="rotate(45 250 250)"/>
          <ellipse cx="250" cy="115" rx="34" ry="86" transform="rotate(90 250 250)"/>
          <ellipse cx="250" cy="115" rx="34" ry="86" transform="rotate(135 250 250)"/>
          <ellipse cx="250" cy="115" rx="34" ry="86" transform="rotate(180 250 250)"/>
          <ellipse cx="250" cy="115" rx="34" ry="86" transform="rotate(225 250 250)"/>
          <ellipse cx="250" cy="115" rx="34" ry="86" transform="rotate(270 250 250)"/>
          <ellipse cx="250" cy="115" rx="34" ry="86" transform="rotate(315 250 250)"/>
        </g>`;
    } else if (motif === 'classic-award') {
      // Motif arsitektur lengkung & ukiran geometris simetris halus di tengah
      innerArt = `
        <g stroke="${c1}" fill="none" stroke-width="1.3" opacity="0.10">
          <circle cx="250" cy="250" r="226"/>
          <circle cx="250" cy="250" r="204" stroke="${c2}" stroke-dasharray="6 6"/>
          <circle cx="250" cy="250" r="168"/>
          <polygon points="250,36 312,140 432,140 372,250 432,360 312,360 250,464 188,360 68,360 128,250 68,140 188,140"/>
          <path d="M90,250 Q250,120 410,250 Q250,380 90,250 Z" stroke="${c2}"/>
          <path d="M250,90 Q380,250 250,410 Q120,250 250,90 Z" stroke="${c1}"/>
          <circle cx="250" cy="250" r="96" fill="${cSoft}" fill-opacity="0.18"/>
        </g>`;
    } else {
      innerArt = `
        <g stroke="${c1}" fill="none" stroke-width="1.3" opacity="0.11">
          <circle cx="250" cy="250" r="222"/>
          <circle cx="250" cy="250" r="196" stroke-dasharray="5 7"/>
          <polygon points="250,40 432,145 432,355 250,460 68,355 68,145"/>
          <polygon points="250,40 432,145 432,355 250,460 68,355 68,145" transform="rotate(30 250 250)" stroke="${c2}" opacity="0.85"/>
          <polygon points="250,86 392,168 392,332 250,414 108,332 108,168" stroke-dasharray="3 5"/>
          <polygon points="250,126 357,188 357,312 250,374 143,312 143,188" fill="${cSoft}" fill-opacity="0.14"/>
        </g>`;
    }
    const wmSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 500 500">${innerArt}</svg>`;
    items.push({
      label: 'Watermark Artistik Tengah (AI)',
      src: sanitizeAndEncodeAiSvg(wmSvg),
      xPct: 50,
      yPct: 51,
      wPx: 620,
      hPx: 620,
      behindText: true,
      opacity: 1
    });
  }

  // 2. ORNAMEN SUDUT SIMETRIS (4 SUDUT UNTUK CLASSIC AWARD / 2 SUDUT UNTUK MINIMALIS)
  if (includeCorners) {
    const isClassic = motif === 'classic-award';
    const cornerSvg = isClassic
      ? `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 260 260">
          <g fill="none" stroke-linecap="round">
            <path d="M14 236 L14 14 L236 14" stroke="${c1}" stroke-width="6"/>
            <path d="M28 202 L28 28 L202 28" stroke="${c2}" stroke-width="2.6"/>
            <path d="M42 166 L42 42 L166 42" stroke="${c1}" stroke-width="1.6" opacity="0.72"/>
            <polygon points="14,14 118,14 14,118" fill="${c1}" opacity="0.16"/>
            <polygon points="14,14 72,14 14,72" fill="${c1}" opacity="0.88"/>
            <polygon points="22,22 52,22 22,52" fill="${c2}" opacity="0.92"/>
            <path d="M42 124 Q66 66 124 42" stroke="${c2}" stroke-width="2.2"/>
            <path d="M42 148 Q78 78 148 42" stroke="${c1}" stroke-width="1.4" opacity="0.55"/>
            <polygon points="82,46 92,56 82,66 72,56" fill="${c2}"/>
            <polygon points="56,82 66,92 56,102 46,92" fill="${c1}"/>
          </g>
        </svg>`
      : `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 260 260">
          <g fill="none" stroke-linecap="round">
            <path d="M18 220 L18 18 L220 18" stroke="${c1}" stroke-width="5"/>
            <path d="M34 176 L34 34 L176 34" stroke="${c2}" stroke-width="2" opacity="0.88"/>
            <polygon points="18,18 96,18 18,96" fill="${c1}" opacity="0.14"/>
            <polygon points="18,18 54,18 18,54" fill="${c2}" opacity="0.9"/>
            <line x1="18" y1="128" x2="128" y2="18" stroke="${c1}" stroke-width="1.6" opacity="0.55"/>
            <line x1="18" y1="152" x2="152" y2="18" stroke="${cLight}" stroke-width="2" opacity="0.9"/>
            <polygon points="88,46 98,56 88,66 78,56" fill="${c1}" opacity="0.78"/>
          </g>
        </svg>`;
    const encodedCorner = sanitizeAndEncodeAiSvg(cornerSvg);
    const sz = isClassic ? 215 : 225;
    items.push({ label: 'Ornamen Sudut Kiri Atas (AI)', src: encodedCorner, xPct: 9.8, yPct: 13.6, wPx: sz, hPx: sz, behindText: true, opacity: 0.96 });
    items.push({ label: 'Ornamen Sudut Kanan Bawah (AI)', src: encodedCorner, xPct: 90.2, yPct: 86.4, wPx: sz, hPx: sz, rotationDeg: 180, behindText: true, opacity: 0.96 });
    if (isClassic) {
      items.push({ label: 'Ornamen Sudut Kanan Atas (AI)', src: encodedCorner, xPct: 90.2, yPct: 13.6, wPx: sz, hPx: sz, flipX: true, behindText: true, opacity: 0.96 });
      items.push({ label: 'Ornamen Sudut Kiri Bawah (AI)', src: encodedCorner, xPct: 9.8, yPct: 86.4, wPx: sz, hPx: sz, flipY: true, behindText: true, opacity: 0.96 });
    }
  }

  // 3. AKSEN LENGKUNG SISI KIRI & KANAN (simetris di pinggir bingkai, tidak pernah masuk area teks!)
  if (includeSideAccents) {
    const sideSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 80 420">
      <g fill="none" stroke-linecap="round">
        <path d="M16 14 Q48 110 16 210 Q48 310 16 406" stroke="${c1}" stroke-width="3.2" opacity="0.78"/>
        <path d="M26 42 Q54 126 26 210 Q54 294 26 378" stroke="${c2}" stroke-width="1.8" opacity="0.82"/>
        <polygon points="24,198 36,210 24,222 12,210" fill="${c2}"/>
        <circle cx="24" cy="210" r="4" fill="#ffffff"/>
      </g>
    </svg>`;
    const encodedSide = sanitizeAndEncodeAiSvg(sideSvg);
    items.push({ label: 'Aksen Lengkung Sisi Kiri (AI)', src: encodedSide, xPct: 4.9, yPct: 50, wPx: 54, hPx: 410, behindText: true, opacity: 0.9 });
    items.push({ label: 'Aksen Lengkung Sisi Kanan (AI)', src: encodedSide, xPct: 95.1, yPct: 50, wPx: 54, hPx: 410, flipX: true, behindText: true, opacity: 0.9 });
  }

  // 4. MEDALI PENGHARGAAN EKSEKUTIF (bisa dinamis Emas/Perak/Perunggu per peringkat!)
  if (includeMedal) {
    items.push({
      label: dynamicRankMedal ? 'Medali Peringkat Dinamis (Emas/Perak/Perunggu)' : 'Medali Penghargaan Kustom (AI)',
      src: buildRankMedalSvgDataUrl({ tier: 'gold', ribbonPrimary: c1, ribbonSecondary: c2, rankNumber: dynamicRankMedal ? '1' : '' }),
      xPct: 19.5,
      yPct: 81.2,
      wPx: 136,
      hPx: 160,
      behindText: false,
      opacity: 1,
      rankDynamicMedal: Boolean(dynamicRankMedal),
      medalRibbonPrimary: c1,
      medalRibbonSecondary: c2
    });
  }

  return items;
}

// ============================================================================
// 3. CANVAS SCENE GRAPH & REAL PIXEL HITBOX INSPECTOR
// ============================================================================

export function describeCanvasScene(config = {}, hitBoxes = []) {
  const els = config.elements || {};
  const visibleStd = Object.values(els)
    .filter(e => e && e.visible !== false)
    .map(e => `${e.id}(x=${Math.round(e.xPct ?? 50)}%,y=${Math.round(e.yPct ?? 50)}%,sz=${e.fontSize || e.sizePx || 20},col=${e.color || '-'})`);
  const hiddenStd = Object.values(els)
    .filter(e => e && e.visible === false)
    .map(e => e.id);
  const customTexts = (config.customTexts || []).filter(t => t?.visible !== false).map(t => `${t.id}:"${String(t.text || '').slice(0, 32)}"(${Math.round(t.xPct)}%,${Math.round(t.yPct)}%)`);
  const shapesCount = (config.customShapes || []).filter(s => s?.visible !== false).length;
  const imgsList = (config.customImages || []).filter(i => i?.visible !== false).map(i => `${i.label || i.id}(${Math.round(i.xPct)}%,${Math.round(i.yPct)}%${i.behindText ? ',bg' : ''})`);

  const docW = config.orientation === 'portrait' ? 1240 : 1754;
  const docH = config.orientation === 'portrait' ? 1754 : 1240;
  const pixelAudit = Array.isArray(hitBoxes) && hitBoxes.length > 0
    ? inspectRenderedHitBoxes(hitBoxes, docW, docH, config)
    : { collisions: [], overflows: [], score: 100 };

  return {
    paper: `${config.paperSize || 'A4'} ${config.orientation || 'landscape'} (${docW}x${docH})`,
    colors: {
      accent: config.accentColor,
      secondary: config.secondaryColor,
      text: config.textColor,
      bg: [config.bgColor1, config.bgColor2, config.bgColor3].filter(Boolean)
    },
    frame: `${config.frameStyle || 'auto'} / pattern=${config.bgPattern || 'auto'}`,
    visibleElements: visibleStd,
    hiddenElements: hiddenStd,
    customTexts,
    shapesCount,
    images: imgsList,
    pixelAudit
  };
}

export function inspectRenderedHitBoxes(hitBoxes = [], W = 1754, H = 1240, config = {}) {
  const safeBoxes = (Array.isArray(hitBoxes) ? hitBoxes : []).filter(b => b && b.id && b.w > 4 && b.h > 4);
  const textPriorityIds = new Set([
    'logoLeft', 'logoRight', 'headerFoundation', 'headerSchool', 'headerAddress',
    'title', 'subtitle', 'nomor', 'recipientName', 'preRole', 'roleBadge', 'bodyText',
    'sigDate', 'sigTitle', 'sigName', 'sigNip'
  ]);
  for (const ct of (config.customTexts || [])) {
    if (ct?.id) textPriorityIds.add(ct.id);
  }

  const textBoxes = safeBoxes.filter(b => textPriorityIds.has(b.id));
  const collisions = [];
  const overflows = [];

  const padX = W * 0.04;
  const padY = H * 0.04;
  for (const b of textBoxes) {
    if (b.x < padX || b.x + b.w > W - padX || b.y < padY || b.y + b.h > H - padY) {
      overflows.push({ id: b.id, x: Math.round(b.x), y: Math.round(b.y), w: Math.round(b.w), h: Math.round(b.h) });
    }
  }

  for (let i = 0; i < textBoxes.length; i++) {
    for (let j = i + 1; j < textBoxes.length; j++) {
      const a = textBoxes[i];
      const b = textBoxes[j];
      const overlapX = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x);
      const overlapY = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y);
      if (overlapX > 8 && overlapY > 4) {
        collisions.push({ a: a.id, b: b.id, overlapPx: Math.round(overlapY) });
      }
    }
  }

  const score = Math.max(40, 100 - collisions.length * 18 - overflows.length * 10);
  return { collisions, overflows, score };
}

// ============================================================================
// 4. SECTION-AWARE SMART PASTE-TO-MAIL-MERGE PARSER (ANTI BOCOR TEKS BRIEF!)
// ============================================================================

function looksLikeHeaderRow(cells = []) {
  if (!Array.isArray(cells) || cells.length === 0) return false;
  const joined = cells.map(c => String(c || '').trim().toLowerCase());
  const headerKeywords = /^(no\.?|nomor|nama(\s+lengkap|\s+peserta|\s+siswa|\s+penerima)?|predikat|peringkat|juara|peran|role|sebagai|status|prestasi|kelas|jurusan|asal|sekolah|instansi|unit|keterangan|nomor\s*sertifikat|no\.?\s*sertifikat)$/;
  const matches = joined.filter(c => headerKeywords.test(c)).length;
  return matches >= Math.min(2, joined.length) || (joined.length === 1 && /^nama(\s+lengkap|\s+peserta|\s+siswa)?$/.test(joined[0]));
}

function stripMarkdownDecor(s = '') {
  return String(s || '').replace(/\*\*/g, '').replace(/__/g, '').replace(/^#+\s*/, '').trim();
}

function cleanPersonName(raw = '') {
  let s = stripMarkdownDecor(raw);
  s = s.replace(/^\s*(?:\d{1,4}\s*[\.\)\-:]\s*|[•●▪▫◦▸►➤\-–—*✅☑✔]+\s+)/u, '').trim();
  s = s.replace(/^["'“”]+|["'“”]+$/g, '').trim();
  s = s.replace(/^nama\s*[:\-]\s*/i, '').trim();
  return s;
}

function isLikelyPersonName(str = '') {
  const s = stripMarkdownDecor(str);
  if (!s || s.length < 3 || s.length > 72) return false;
  if (/^\d+$/.test(s)) return false;
  if (/[:;!?]$/.test(s)) return false; // Heading / label seperti "Detail background:", "Terapkan:"
  if (CLASS_CODE_ONLY_RE.test(s)) return false;
  if (PROSE_OR_SPEC_KEYWORD_RE.test(s)) return false;
  // Tolak kalimat yang diawali kata kerja / kata tugas perintah bahasa Indonesia
  if (/^(harus|bisa|dapat|akan|telah|sudah|tidak|bukan|agar|supaya|dengan|tanpa|atau|serta|seperti|dalam|pada|dari|oleh|kepada|karena|jika|bila|maka|adalah|merupakan|terdiri|mencakup|menggunakan|memakai|menjadi|terlihat|dibuat|berupa|warna|latar|font|huruf|ukuran|geser|pindah|ubah|ganti|tambah|hapus|hilangkan|tema|nuansa|mode|portrait|landscape|a4|f4|a5|naik|turun|gedein|kecilin|perbesar|perkecil|kasih|beri|pasang|aktifkan|matikan|halaman|materi|transkrip|efek|tebal|miring|rata|tengah)\b/i.test(s)) {
    return false;
  }
  const letters = (s.match(/[A-Za-zÀ-ÖØ-öø-ÿ]/g) || []).length;
  if (letters < 3) return false;
  const words = s.split(/\s+/).filter(Boolean);
  if (words.length > 6) return false;
  // Tolak kalimat biasa dengan titik di akhir (kecuali gelar akademik di akhir nama seperti S.Pd., M.Pd., Dr.)
  if (/\.$/.test(s) && words.length >= 3 && !/\b(S\.|M\.|Dr\.|Gr\.|Lc\.|A\.Md\.?|H\.|Hj\.)$/i.test(s)) return false;
  return true;
}

function detectGroupClassHeading(rawLine = '') {
  const clean = stripMarkdownDecor(rawLine).replace(/[:\-–—]+$/, '').trim();
  if (!clean || clean.length > 48) return '';
  if (/^kelas\s+[a-z0-9][a-z0-9\s\-\/]{1,36}$/i.test(clean) && !/\b(dan\s+kompetensi|harus|terlihat|masing)\b/i.test(clean)) {
    return clean.replace(/^kelas\s+/i, 'Kelas ');
  }
  return '';
}

function isDataSectionHeading(rawLine = '') {
  const clean = stripMarkdownDecor(rawLine).toLowerCase();
  return /\b(data\s+(contoh\s+)?(siswa|peserta|penerima)|daftar\s+(nama|siswa|peserta|penerima)|contoh\s+data\s+(siswa|peserta)|peserta\s+massal|list\s+(nama|peserta))\b/.test(clean);
}

function isNonDataSectionHeading(rawLine = '') {
  const isMdHead = /^#{1,6}\s+/.test(rawLine) || /^[A-Z\s]{5,40}:$/.test(rawLine.trim());
  if (!isMdHead) return false;
  if (isDataSectionHeading(rawLine)) return false;
  return true;
}

function parseParticipantLine(rawLine = '', currentGroupExtra = '', { inferRankFromNumber = false } = {}) {
  const raw = String(rawLine || '').trim();
  if (!raw || raw.length < 3) return null;
  if (/[:;!?]$/.test(raw)) return null;
  if (PROSE_OR_SPEC_KEYWORD_RE.test(raw) && !ROLE_HINT_RE.test(raw)) return null;

  const numMatch = raw.match(/^\s*(\d{1,3})\s*[\.\)\-:]\s+(.+)$/);
  const listNumber = numMatch ? Number(numMatch[1]) : 0;
  const hadListPrefix = Boolean(numMatch) || /^\s*[•●▪▫◦▸►➤\-–—*✅☑✔]+\s+/u.test(raw);
  const body = cleanPersonName(raw);
  if (!body) return null;

  let name = '';
  let role = '';
  let extra = currentGroupExtra || '';
  let nomor = '';

  // 0. Pola ROLE-FIRST: "- Peringkat 1: Ahmad Rizky Pratama" atau "Juara 1: Siti Aisyah"
  const roleFirstMatch = body.match(/^((?:peringkat|juara|terbaik|medali|peserta|panitia|narasumber|pemateri|wisudawan)[^:–—|]{0,28}?)\s*[:–—\-]\s*(.+)$/i);
  if (roleFirstMatch && ROLE_HINT_RE.test(roleFirstMatch[1])) {
    const candidateRole = roleFirstMatch[1].trim();
    let candidateRest = roleFirstMatch[2].trim();
    const paren = candidateRest.match(/^(.+?)\s*\(([^()]{2,60})\)\s*$/);
    if (paren) {
      candidateRest = paren[1].trim();
      if (!extra) extra = paren[2].trim();
    }
    const cleanCandName = cleanPersonName(candidateRest);
    if (isLikelyPersonName(cleanCandName)) {
      return {
        name: cleanCandName,
        role: candidateRole.toUpperCase(),
        extra,
        nomor,
        hadListPrefix: true,
        isRoleFirst: true
      };
    }
    return null;
  }

  // 1. Cek delimiter kuat (Tab, Pipe, Semicolon, Dash spasi) — atau koma HANYA bila token 0 adalah nama orang valid!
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
    const isAcademicTitleOnly = commaParts.length === 2 && /^(S\.|M\.|Dr\.|H\.|Hj\.|Ir\.|A\.Md|Ph\.D|Lc\.|Gr\.)/i.test(commaParts[1]);
    // Koma hanya dianggap delimiter peserta jika bagian pertama BENAR-BENAR nama orang dan bagian kedua bukan kalimat deskripsi!
    if (!isAcademicTitleOnly && commaParts.length >= 2 && commaParts.length <= 4 && isLikelyPersonName(commaParts[0])) {
      const restHasValidCol = commaParts.slice(1).some(tok => ROLE_HINT_RE.test(tok) || EXTRA_HINT_RE.test(tok) || NOMOR_HINT_RE.test(tok));
      if (restHasValidCol) parts = commaParts;
    }
  }

  if (parts && parts.length >= 2) {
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
      } else if (!role && token.length <= 36 && !PROSE_OR_SPEC_KEYWORD_RE.test(token)) {
        role = token;
      } else if (!extra && token.length <= 40 && !PROSE_OR_SPEC_KEYWORD_RE.test(token)) {
        extra = token;
      }
    }
  } else {
    const parenMatch = body.match(/^(.+?)\s*\(([^()]{2,80})\)\s*$/);
    if (parenMatch) {
      name = cleanPersonName(parenMatch[1]);
      const inside = parenMatch[2].trim();
      const subParts = inside.split(/\s*[-–—,;|/]\s*/).map(p => p.trim()).filter(Boolean);
      for (const sp of subParts) {
        if (!nomor && NOMOR_HINT_RE.test(sp)) nomor = sp;
        else if (!role && ROLE_HINT_RE.test(sp)) role = sp;
        else if (!extra && EXTRA_HINT_RE.test(sp)) extra = sp;
        else if (!role && sp.length <= 36) role = sp;
        else if (!extra && sp.length <= 40) extra = sp;
      }
    } else {
      name = body;
    }
  }

  if (!isLikelyPersonName(name)) return null;

  // Auto-inferensi Peringkat 1/2/3 bila baris bernomor 1..5 berada di bawah grup kelas pada prompt peringkat!
  if (!role && inferRankFromNumber && listNumber >= 1 && listNumber <= 10) {
    role = `PERINGKAT ${listNumber}`;
  }

  return { name, role, extra, nomor, hadListPrefix };
}

function parseInlineParticipantList(rawText = '') {
  const trigger = rawText.match(/\b(?:daftar\s+(?:nama|peserta)|peserta(?:nya)?\s*[:\-]|nama-nama(?:\s+peserta)?|massal\s+untuk|mail\s*merge\s+untuk|buatkan(?:\s+sertifikat|\s+massal)?\s+untuk)\s*[:\-]?\s*([^\n]+)$/i);
  if (!trigger || !trigger[1]) return null;
  const tail = trigger[1].trim().replace(/[.?!]+$/, '');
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
  const promptMentionsRankOrder = /\b(peringkat|juara|ranking|rangking|urutan\s+peringkat)\b/i.test(text);

  if (lines.length >= 2) {
    // 1. Copy-paste langsung dari Excel/Sheets (Tab-separated)
    const tabLines = lines.filter(l => l.includes('\t'));
    if (tabLines.length >= 2) {
      const matrix = tabLines.map(l => l.split('\t').map(c => c.trim()));
      const hasHeader = looksLikeHeaderRow(matrix[0]);
      const dataMatrix = hasHeader ? matrix.slice(1) : matrix;
      const nonTabPromptLines = lines.filter(l => !l.includes('\t'));

      if (hasHeader) {
        const headers = matrix[0].map((h, i) => h || `Kolom ${i + 1}`);
        const rows = dataMatrix
          .filter(r => r.some(Boolean))
          .map(r => {
            const obj = {};
            headers.forEach((h, idx) => { obj[h] = r[idx] || ''; });
            return obj;
          });
        const findCol = (re) => headers.find(h => re.test(h)) || '';
        const mapping = {
          nameCol: findCol(/nama|peserta|siswa|penerima/i) || headers.find(h => !/^no\.?$/i.test(h)) || headers[0],
          roleCol: findCol(/predikat|peringkat|juara|peran|role|sebagai|status|prestasi/i),
          extraCol: findCol(/kelas|jurusan|asal|sekolah|instansi|unit|keterangan/i),
          nomorCol: findCol(/nomor.*sert|no\.?\s*sert/i)
        };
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
      } else {
        const parsedList = tabLines.map(l => parseParticipantLine(l)).filter(Boolean);
        if (parsedList.length >= 2) {
          return finalizeParticipantResult(parsedList, nonTabPromptLines.join('\n').trim());
        }
      }
    }

    // 2. Cek apakah prompt merupakan brief berstruktur dengan section (### 1.., ### 7. DATA SISWA)
    const hasStructuredSections = lines.some(l => /^#{1,6}\s+/.test(l)) || lines.some(isDataSectionHeading);
    const hasExplicitDataSection = lines.some(isDataSectionHeading) || lines.some(l => Boolean(detectGroupClassHeading(l)));

    const parsedItems = [];
    const instructionLines = [];
    let currentGroupExtra = '';
    let inDataZone = !hasStructuredSections; // Jika brief panjang berstruktur, tunggu masuk zona Data Siswa / Kelas!
    let listStarted = false;

    for (let i = 0; i < lines.length; i++) {
      const ln = lines[i];

      // Masuk zona data jika bertemu heading DATA SISWA / DAFTAR NAMA
      if (isDataSectionHeading(ln)) {
        inDataZone = true;
        currentGroupExtra = '';
        instructionLines.push(ln);
        continue;
      }

      // Masuk grup kelas ("Kelas X DPIB:" atau "**KELAS X DPIB**")
      const grpHeading = detectGroupClassHeading(ln);
      if (grpHeading) {
        inDataZone = true;
        currentGroupExtra = grpHeading;
        listStarted = true;
        instructionLines.push(ln);
        continue;
      }

      // Keluar dari zona data saat bertemu section non-data baru (mis. "### 8. KETENTUAN HASIL AKHIR", "PRIORITAS UTAMA:")
      if (isNonDataSectionHeading(ln)) {
        inDataZone = false;
        currentGroupExtra = '';
        instructionLines.push(ln);
        continue;
      }

      // Di luar zona data pada brief terstruktur: JANGAN PERNAH parse baris instruksi sebagai nama siswa!
      if (hasStructuredSections && hasExplicitDataSection && !inDataZone) {
        instructionLines.push(ln);
        continue;
      }

      if (i === 0 || !listStarted) {
        const cells = ln.split(/[;|,]/).map(c => c.trim());
        if (cells.length >= 2 && looksLikeHeaderRow(cells)) {
          listStarted = true;
          continue;
        }
      }

      const item = parseParticipantLine(ln, currentGroupExtra, {
        inferRankFromNumber: Boolean(currentGroupExtra && promptMentionsRankOrder)
      });

      if (item) {
        parsedItems.push(item);
        listStarted = true;
      } else {
        instructionLines.push(ln);
      }
    }

    const allHavePrefixOrDelim = parsedItems.filter(p => p.hadListPrefix || p.role || p.extra || p.nomor).length;
    const explicitBatchCue = /\b(daftar|list|massal|mail\s*merge|peserta|data\s+(contoh\s+)?siswa|nama-nama|penerima|buatkan\s+untuk|generate|excel|peringkat\s+1)\b/i.test(text);

    if (parsedItems.length >= 2 && (allHavePrefixOrDelim >= 2 || explicitBatchCue || parsedItems.length >= 3)) {
      return finalizeParticipantResult(parsedItems, instructionLines.join('\n').trim());
    }
  }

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
// 5. EKSTRAKTOR BRIEF TERSTRUKTUR (MENDUKUNG MULTILINE JUDUL/SUBJUDUL & 3 WARNA)
// ============================================================================

export function detectColorFromText(text = '') {
  const lower = String(text || '').toLowerCase();
  const hexMatch = lower.match(/#([0-9a-f]{6}|[0-9a-f]{3})\b/i);
  if (hexMatch) return { hex: hexMatch[0], family: 'custom', label: hexMatch[0] };
  for (const item of CASUAL_COLOR_MAP) {
    for (const k of item.keys) {
      if (new RegExp(`\\b${k.replace(/\s+/g, '\\s+')}\\b`, 'i').test(lower)) {
        return { hex: item.hex, family: item.family, label: item.label };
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
          hits.push({ hex: item.hex, family: item.family, label: item.label, key: k });
        }
        break;
      }
    }
  }
  return hits;
}

export function extractStructuredBriefSpecs(rawText = '') {
  const text = String(rawText || '').replace(/\r\n/g, '\n');
  const lower = text.toLowerCase();

  // Mendukung label 1 baris ("Judul: SERTIFIKAT PENGHARGAAN") MAUPUN baris berikutnya ("Judul:\nSERTIFIKAT PENGHARGAAN")
  const extractAfterLabel = (re) => {
    const m = text.match(re);
    if (!m?.[1]) return '';
    return stripMarkdownDecor(m[1]).replace(/[.]+$/, '').trim();
  };

  let schoolName = extractAfterLabel(/(?:nama\s+sekolah|instansi|lembaga)\s*[:\-][ \t]*([^\n]+)/i);
  if (!schoolName) {
    const mSch = text.match(/(?:untuk\s+sekolah|di\s+sekolah|oleh\s+sekolah|siswa)\s+\*{0,2}((?:SMK|SMP|SMA|MTs|MA|SD|MI)\s+[A-Za-z0-9\s.&\-]{3,45}?)\*{0,2}(?:[,\n.]|\s+dengan|\s+mencakup|$)/i);
    if (mSch?.[1]) schoolName = stripMarkdownDecor(mSch[1]).trim();
  }
  const detectedUnitId = /\bsmp\b/i.test(schoolName) && !/\bsmk\b/i.test(schoolName) ? 'smp' : (/\bsmk\b/i.test(schoolName) ? 'smk' : '');

  const explicitTitle = extractAfterLabel(/(?:^|\n)[ \t\-*]*judul(?:\s+utama)?\s*[:\-][ \t]*\n?[ \t]*([^\n]+)/i);
  const explicitSubtitle = extractAfterLabel(/(?:^|\n)[ \t\-*]*subjudul\s*[:\-][ \t]*\n?[ \t]*([^\n]+)/i);
  const explicitSigner = extractAfterLabel(/(?:^|\n)[ \t\-*]*(?:nama\s+)?(?:pejabat|penandatangan)\s*[:\-][ \t]*([^\n]+)/i);
  const explicitDate = extractAfterLabel(/(?:^|\n)[ \t\-*]*(?:tanggal\s+penerbitan|tanggal\s+sertifikat)\s*[:\-][ \t]*([^\n]+)/i);

  const yearMatch = text.match(/tahun\s+pelajaran\s+(\d{4}\s*\/\s*\d{4})/i);
  const academicYear = yearMatch ? `Tahun Pelajaran ${yearMatch[1].replace(/\s+/g, '')}` : '';

  let explicitBody = '';
  const bodySectionMatch = text.match(/kalimat\s+penghargaan[^\n]*\n+\s*["“]([^"”]{20,420})["”]/i);
  if (bodySectionMatch?.[1]) {
    explicitBody = bodySectionMatch[1].trim();
  } else {
    const anyLongQuote = text.match(/["“]((?:Atas|Dengan|Sebagai|Telah|Diberikan)[^"”]{24,420})["”]/i);
    if (anyLongQuote?.[1]) explicitBody = anyLongQuote[1].trim();
  }

  // Deteksi peran warna (Utama, Transisi/Sekunder, Dasar, Pendukung)
  let primaryColor = null;
  let secondaryAccentColor = null;
  let baseColor = null;
  let supportColor = null;

  for (const line of text.split('\n')) {
    const l = line.toLowerCase();
    const c = detectColorFromText(l);
    if (!c) continue;
    if (/warna\s+dasar\s+ornamen|warna\s+utama|dominan/.test(l)) {
      if (!primaryColor) primaryColor = c;
    } else if (/warna\s+dasar(\s+utama)?(\s+bidang)?|sebagai\s+warna\s+dasar|dasar\s+putih|background\s+putih/.test(l)) {
      baseColor = c;
    } else if (/warna\s+transisi|garis\s+pemisah|aksen\s+geometris|memperkuat\s+kesan\s+premium|warna\s+aksen/.test(l)) {
      if (!secondaryAccentColor) secondaryAccentColor = c;
    } else if (/warna\s+pendukung/.test(l)) {
      supportColor = c;
    }
  }
  if (!baseColor && /\b(dasar\s+putih|putih\s+bersih|latar\s+putih|putih\s*:\s*sebagai\s+warna\s+dasar)\b/i.test(lower)) {
    baseColor = { hex: '#ffffff', family: 'neutral', label: 'Putih Bersih' };
  }

  // Karakter visual & permintaan khusus
  const isMinimalist = /\b(minimalis|tidak\s+terlalu\s+ramai|bersih)\b/i.test(lower) && !/\b(megah|ukiran|klasik|berlapis|triple\s+border)\b/i.test(lower);
  const isClassicAward = /\b(megah|klasik|ukiran|berlapis|double\s+atau\s+triple|triple\s+border|premium\s+school\s+award|institusi\s+pendidikan)\b/i.test(lower);
  const isGeometric = /\b(geometris|geometri|garis\s+tipis|heksagon|sudut\s+modern)\b/i.test(lower);
  const wantsSideAccents = /\b(sisi\s+kiri\s+dan\s+kanan|garis\s+lengkung\s+dan\s+aksen\s+dekoratif)\b/i.test(lower);
  const wantsCenterPattern = /\b(corak\s+transparan|watermark|motif\s+tengah|pola\s+transparan|artistik\s+di\s+bagian\s+tengah|tidak\s+polos)\b/i.test(lower);
  const wantsGoldMetallicName = /\b(gold\s*metallic|emas\s*metallic|efek\s+emas|gradasi\s+emas)\b/i.test(lower);
  const wantsSerifName = /\b(serif\s+elegan|tipografi\s+serif|font\s+premium\s+yang\s+mudah\s+dibaca|formal\s+dan\s+mudah)\b/i.test(lower);
  const wantsFormalReadableFont = wantsSerifName || /\b(tipografi\s+tegas|tegas,\s*formal|mudah\s+dibaca|sans|modern)\b/i.test(lower);
  const wantsBigRank = /\b(angka\s+(besar|peringkat)|peringkat\s+harus\s+terlihat\s+jelas|menonjol|fokus\s+utama|tampilan\s+eksklusif)\b/i.test(lower);
  const wantsDynamicRankMedal = /\b(peringkat\s*1[^\n]*emas[\s\S]{0,120}peringkat\s*2[^\n]*perak|medali\s+emas[\s\S]{0,120}medali\s+perak)\b/i.test(lower);
  const wantsTopLogo = /\b(logo\s+sekolah\s+di\s+bagian\s+atas)\b/i.test(lower);
  const wantsAsymmetric = /\b(asimetris|rata\s+kiri|editorial\s+kiri|sidebar\s+kiri|split\s+layout)\b/i.test(lower);
  const hideYayasan = /\b(tanpa\s+yayasan|hapus\s+yayasan|jangan\s+pakai\s+yayasan)\b/i.test(lower);
  const hideNomor = /\b(tanpa\s+nomor|hapus\s+nomor)\b/i.test(lower);
  const wantsBestTemplate = /\b(pake|pakai|gunakan|cari(kan)?|pilih(kan)?)\s+(desain\s+)?template(\s+yang)?\s+(paling\s+)?(bagus|terbaik|cocok|sesuai|premium|rekomendasi|keren)\b/i.test(lower)
    || /\btemplate\s+(paling\s+)?(bagus|terbaik|premium|unggulan)\b/i.test(lower);

  const paperSize = /\bf4\b|\bfolio\b/i.test(lower) ? 'F4' : (/\ba5\b/i.test(lower) ? 'A5' : 'A4');
  const orientation = /\b(portrait|potrait|tegak|vertikal|berdiri)\b/i.test(lower) ? 'portrait' : 'landscape';

  return {
    schoolName,
    detectedUnitId,
    explicitTitle,
    explicitSubtitle,
    explicitSigner,
    explicitDate,
    academicYear,
    explicitBody,
    primaryColor,
    secondaryAccentColor,
    darkAccentColor: secondaryAccentColor,
    baseColor,
    supportColor,
    isMinimalist,
    isClassicAward,
    isGeometric,
    wantsSideAccents,
    wantsCenterPattern,
    wantsGoldMetallicName,
    wantsSerifName,
    wantsFormalReadableFont,
    wantsBigRank,
    wantsDynamicRankMedal,
    wantsTopLogo,
    wantsAsymmetric,
    hideYayasan,
    hideNomor,
    wantsBestTemplate,
    paperSize,
    orientation
  };
}

export function findBestTemplatesForPrompt(promptText = '', limit = 4) {
  const lower = String(promptText || '').toLowerCase();
  const specs = extractStructuredBriefSpecs(promptText);
  const colors = detectAllColorsFromText(lower);
  const targetHex = specs.primaryColor?.hex || colors.find(c => c.hex !== '#ffffff' && c.hex !== '#e2e8f0')?.hex || '';

  let targetCategory = '';
  if (/peringkat|ranking|rangking|juara\s+kelas|prestasi\s+akademik/.test(lower)) targetCategory = 'Peringkat';
  else if (/tahfidz|quran|tilawah|keagamaan|syahadah|pesantren|islami|maulid/.test(lower)) targetCategory = 'Keagamaan';
  else if (/batik|nusantara|budaya|seni|wayang|kawung|tenun/.test(lower)) targetCategory = 'Seni & Budaya';
  else if (/botani|bunga|daun|floral|adiwiyata|alam|tanaman/.test(lower)) targetCategory = 'Alam & Botani';
  else if (/lomba|olimpiade|kompetisi|turnamen|juara/.test(lower)) targetCategory = 'Kompetisi';
  else if (/pelatihan|workshop|diklat|bimtek|training|bootcamp/.test(lower)) targetCategory = 'Pelatihan';
  else if (/seminar|webinar|kuliah\s+umum|talkshow/.test(lower)) targetCategory = 'Seminar';
  else if (/wisuda|kelulusan|pkl|prakerin|kompetensi|sekolah|pendidikan/.test(lower)) targetCategory = 'Pendidikan';
  else if (/penghargaan|apresiasi|panitia|guru|dedikasi/.test(lower)) targetCategory = 'Penghargaan';

  const wantsDark = /\b(hitam|gelap|vip|obsidian|dark|malam)\b/i.test(lower) && specs.baseColor?.hex !== '#ffffff';
  const wantsWhiteBase = specs.baseColor?.hex === '#ffffff' || /\b(putih|bersih|minimalis)\b/i.test(lower);
  const kwTokens = lower.split(/[^a-z0-9]+/).filter(w => w.length >= 3);

  const scored = [];
  for (const tpl of CERTIFICATE_TEMPLATES) {
    if (tpl.category === 'Kustom') continue;
    let score = 0;

    if (targetCategory && tpl.category === targetCategory) score += 35;
    else if (targetCategory === 'Peringkat' && (tpl.category === 'Pendidikan' || tpl.category === 'Penghargaan')) score += 16;

    if (tpl.edition === 'pro-warm') score += 10;
    if (['Unggulan', 'VIP', 'Premium', 'Pro Hangat', 'Elegan', 'Eksklusif'].includes(tpl.badge)) score += 8;

    if (wantsDark) score += tpl.isDark ? 24 : -15;
    else if (wantsWhiteBase) score += tpl.isDark ? -32 : 14;
    else score += tpl.isDark ? -4 : 5;

    if (targetHex && tpl.accentColor) {
      const dist = colorDistance(targetHex, tpl.accentColor);
      score += Math.max(0, 30 - dist * 0.12);
    }

    const hay = `${tpl.name} ${tpl.description || ''} ${tpl.frameStyle || ''} ${tpl.bgPattern || ''} ${tpl.badge || ''}`.toLowerCase();
    for (const kw of kwTokens) {
      if (hay.includes(kw)) score += 4;
    }
    if (specs.isMinimalist && /minimalis|modern|bersih|clean|geometris|simple/.test(hay)) score += 14;
    if (specs.isClassicAward && /klasik|3d|double|bevel|royal|marun|elegan/.test(hay)) score += 14;

    scored.push({ tpl, score });
  }

  scored.sort((a, b) => b.score - a.score);
  return scored.slice(0, limit).map(s => s.tpl);
}

// ============================================================================
// 6. PENCARI ASET HARMONIS WARNA & RESOLVER ELEMEN
// ============================================================================

const ASSET_SYNONYM_GROUPS = [
  { trigger: /\b(medali|medal|kalung\s+juara|simbol\s+penghargaan)\b/i, query: ['medali', 'medal', 'segel', 'stempel'], slot: 'medal-badge' },
  { trigger: /\b(piala|trophy|trofi)\b/i, query: ['piala', 'trophy'], slot: 'side-accent' },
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

function isAssetColorCompatible(asset, themeFamily = '') {
  if (!themeFamily || themeFamily === 'neutral' || themeFamily === 'gold' || themeFamily === 'warm' || themeFamily === 'dark') {
    return true;
  }
  const hay = `${asset.id} ${asset.name}`.toLowerCase();
  const hasNavyBlue = /\b(navy|blue|biru|royal|cyan|sapphire)\b/.test(hay);
  const hasGreen = /\b(green|hijau|emerald|zamrud|teal|sage)\b/.test(hay);
  const hasMaroonRed = /\b(maroon|marun|crimson|rubi|merah|red|plum|rose|sakura)\b/.test(hay);
  const isNeutralGold = /\b(gold|emas|champagne|sampanye|bronze|perunggu|terracotta|terakota|sunset|senja|silver|perak)\b/.test(hay) || (!hasNavyBlue && !hasGreen && !hasMaroonRed);

  if (themeFamily === 'orange' || themeFamily === 'brown') {
    return !hasNavyBlue && !hasGreen && !/\b(plum|sakura|rose)\b/.test(hay);
  }
  if (themeFamily === 'green' || themeFamily === 'teal') return hasGreen || isNeutralGold;
  if (themeFamily === 'blue') return hasNavyBlue || isNeutralGold;
  if (themeFamily === 'red' || themeFamily === 'rose') return hasMaroonRed || isNeutralGold;
  return true;
}

export function findMatchingAssetsForText(text = '', limit = 2, themeFamily = '') {
  const raw = String(text || '').toLowerCase();
  const picked = [];
  const usedIds = new Set();

  for (const grp of ASSET_SYNONYM_GROUPS) {
    if (!grp.trigger.test(raw)) continue;
    const colorHit = detectColorFromText(raw);
    const activeFamily = themeFamily || colorHit?.family || '';

    let best = null;
    let bestScore = -1;
    for (const asset of CERTIFICATE_ASSET_LIBRARY) {
      if (usedIds.has(asset.id)) continue;
      if (!isAssetColorCompatible(asset, activeFamily)) continue;
      const hay = `${asset.id} ${asset.name} ${asset.category}`.toLowerCase();
      let score = 0;
      for (const q of grp.query) {
        if (hay.includes(q)) score += 10;
      }
      if (score === 0) continue;
      if (/\b(gold|emas|terracotta|terakota|champagne)\b/.test(hay)) score += 4;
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

export function resolveTargetElementIdsFromText(text = '', selectedIds = []) {
  const lower = String(text || '').toLowerCase();
  const ids = new Set();

  if (/\b(semua\s+(teks|tulisan|elemen|komponen)|semuanya|seluruh\s+(teks|tulisan))\b/i.test(lower)) {
    return ['title', 'subtitle', 'recipientName', 'preRole', 'roleBadge', 'bodyText', 'nomor', 'headerFoundation', 'headerSchool', 'headerAddress', 'sigDate', 'sigTitle', 'sigName', 'sigNip'];
  }
  if (/\b(nama\s+(penerima|peserta|siswa|orang|murid|juara)|namanya|tulisan\s+nama)\b/i.test(lower)) ids.add('recipientName');
  if (/\b(judul|tulisan\s+(sertifikat|piagam|syahadah|besar\s+atas)|title)\b/i.test(lower)) ids.add('title');
  if (/\b(subjudul|diberikan\s+kepada|teks\s+di\s+atas\s+nama)\b/i.test(lower)) ids.add('subtitle');
  if (/\b(nomor(\s+sertifikat|\s+surat)?|no\.?\s*sertifikat|nomornya)\b/i.test(lower)) ids.add('nomor');
  if (/\b(predikat|peringkat|juara|peran|pangkat|lencana|badge|sebagai)\b/i.test(lower) && !/\b(juara\s+lomba|sertifikat\s+juara|piagam\s+juara|sertifikat\s+peringkat)\b/i.test(lower)) ids.add('roleBadge');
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
    const hay = `${item.id || ''} ${item.label || ''} ${item.name || ''} ${item.category || ''}`.toLowerCase();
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

// ============================================================================
// 7. PERANCANG DESAIN BEBAS DARI 0 (MENDUKUNG 3-WARNA, DOUBLE/TRIPLE BORDER & GOLD METALLIC)
// ============================================================================

function buildFreeformDesignRecipe(prompt = '', schoolProfile = DEFAULT_SCHOOL_PROFILE) {
  const specs = extractStructuredBriefSpecs(prompt);
  const lower = String(prompt || '').toLowerCase();
  const schoolName = specs.schoolName || schoolProfile?.schoolName || 'SMP & SMK IT Al-Hawari';

  const topTemplates = findBestTemplatesForPrompt(prompt, 3);
  const bestMatchedTpl = topTemplates[0] || CERTIFICATE_TEMPLATES[0];

  let occasion = 'general';
  let title = specs.explicitTitle ? specs.explicitTitle.toUpperCase() : 'SERTIFIKAT PENGHARGAAN';
  let subtitle = specs.explicitSubtitle ? specs.explicitSubtitle.toUpperCase() : 'Diberikan dengan hormat kepada:';
  let givenToCaption = specs.explicitSubtitle ? 'Diberikan dengan hormat kepada:' : '';
  let preRoleText = 'Atas prestasi gemilang meraih';
  let roleBadge = 'PESERTA TERBAIK';
  let motif = specs.isClassicAward ? 'classic-award' : 'geometric';
  let customPresetName = 'Preset AI Kustom';

  if (/peringkat|ranking|rangking|prestasi\s+akademik/.test(lower)) {
    occasion = 'peringkat';
    if (!specs.explicitTitle) title = 'SERTIFIKAT PENGHARGAAN';
    if (!specs.explicitSubtitle) subtitle = 'PRESTASI PERINGKAT AKADEMIK SISWA';
    givenToCaption = 'Diberikan dengan hormat kepada:';
    preRoleText = 'Atas prestasi akademik gemilang dengan meraih';
    roleBadge = 'PERINGKAT 1';
    customPresetName = `Premium Award ${specs.primaryColor?.label || 'Eksekutif'} (AI)`;
  } else if (/tahfidz|quran|qur'an|tilawah|adzan|pesantren|sanlat|keagamaan|maulid|isra|syahadah|ramadhan|hafidz/.test(lower)) {
    occasion = 'islami';
    motif = 'islamic';
    if (!specs.explicitTitle) title = /syahadah/.test(lower) ? 'SYAHADAH PENGHARGAAN' : 'SERTIFIKAT TAHFIDZUL QUR\'AN';
    preRoleText = 'Atas ketekunan dan capaian mulia sebagai';
    roleBadge = /juara\s*1|pertama/.test(lower) ? 'JUARA I TAHFIDZ' : (/juara/.test(lower) ? 'JUARA TAHFIDZ' : 'PESERTA TAHFIDZ TERBAIK');
    customPresetName = `Syahadah Islami ${specs.primaryColor?.label || 'Zamrud'} (AI)`;
  } else if (/juara|lomba|olimpiade|kompetisi|turnamen|menang|pemenang/.test(lower)) {
    occasion = 'juara';
    if (!specs.explicitTitle) title = 'PIAGAM PENGHARGAAN';
    preRoleText = 'Atas prestasi gemilang yang diraih sebagai';
    roleBadge = /juara\s*1|pertama/.test(lower) ? 'JUARA I' : (/juara\s*2|kedua/.test(lower) ? 'JUARA II' : (/juara\s*3|ketiga/.test(lower) ? 'JUARA III' : 'JUARA I TERBAIK'));
    customPresetName = `Piagam Juara ${specs.primaryColor?.label || 'Eksklusif'} (AI)`;
  } else if (/wisuda|kelulusan|lulus|graduation|perpisahan/.test(lower)) {
    occasion = 'wisuda';
    if (!specs.explicitTitle) title = 'SERTIFIKAT KELULUSAN & WISUDA';
    preRoleText = 'Dinyatakan lulus dengan predikat membanggakan sebagai';
    roleBadge = 'WISUDAWAN TERBAIK';
    customPresetName = 'Wisuda Eksekutif (AI)';
  } else if (/pkl|prakerin|magang|industri|kompetensi|ukk|uji\s+kompetensi/.test(lower)) {
    occasion = 'pkl';
    if (!specs.explicitTitle) title = /kompetensi|ukk/.test(lower) ? 'SERTIFIKAT UJI KOMPETENSI' : 'SERTIFIKAT PRAKTIK KERJA LAPANGAN';
    preRoleText = 'Telah menyelesaikan program dengan predikat';
    roleBadge = 'KOMPETEN — SANGAT BAIK';
    customPresetName = 'Kompetensi Industri (AI)';
  } else if (/seminar|webinar|kuliah\s+umum|talkshow|simposium/.test(lower)) {
    occasion = 'seminar';
    if (!specs.explicitTitle) title = 'SERTIFIKAT SEMINAR';
    preRoleText = 'Atas peran serta aktifnya sebagai';
    roleBadge = /narasumber|pemateri|pembicara/.test(lower) ? 'NARASUMBER' : (/moderator/.test(lower) ? 'MODERATOR' : 'PESERTA SEMINAR');
    customPresetName = 'Seminar Modern (AI)';
  } else if (/pelatihan|workshop|diklat|bimtek|training|kursus|bootcamp/.test(lower)) {
    occasion = 'pelatihan';
    if (!specs.explicitTitle) title = 'SERTIFIKAT PELATIHAN';
    preRoleText = 'Telah mengikuti dan menyelesaikan pelatihan sebagai';
    roleBadge = /narasumber|instruktur|pemateri/.test(lower) ? 'INSTRUKTUR' : 'PESERTA PELATIHAN';
    customPresetName = 'Pelatihan Profesional (AI)';
  }

  const isDarkLuxury = /\b(hitam|gelap|vip|obsidian|malam|dark|black\s+gold)\b/i.test(lower) && specs.baseColor?.hex !== '#ffffff';
  const isBatik = /\b(batik|nusantara|tradisional|sogan|wayang|kawung|tenun|budaya)\b/i.test(lower);
  const isFloral = /\b(bunga|floral|botani|tanaman|daun|adiwiyata|alam|pastel)\b/i.test(lower);
  if (isFloral) motif = 'botanical';
  const isWhiteBase = specs.baseColor?.hex === '#ffffff' || (specs.isMinimalist && !isDarkLuxury && !isBatik);
  const detectedColors = detectAllColorsFromText(lower);

  let accentColor = specs.primaryColor?.hex || '#1b4332';
  let secondaryColor = specs.secondaryAccentColor?.hex || '#c59b27';
  let supportColor = specs.supportColor?.hex || '#e2e8f0';
  let themeFamily = specs.primaryColor?.family || '';
  let textColor = '#0f172a';
  let bgOverride = null;
  let bgPresetId = 'ivory-classic';
  let framePresetId = 'gold-bevel-3d';
  let frameStyleOverride = null;
  let frameWidthOverride = null;
  let bgPattern = 'warm-linen-weave';
  let bgPatternColor = '';
  let bgPatternOpacity = 0.07;
  let titleFont = specs.isClassicAward ? "'Cinzel', serif" : (specs.wantsFormalReadableFont ? "'Montserrat', sans-serif" : "'Cinzel', serif");
  let nameFont = specs.wantsSerifName || specs.wantsGoldMetallicName || specs.wantsFormalReadableFont
    ? "'Playfair Display', serif"
    : "'Great Vibes', cursive";
  let titleEffect = specs.isClassicAward ? 'shadow-soft' : (specs.isMinimalist ? 'none' : 'gold-foil');
  let nameEffect = specs.wantsGoldMetallicName ? 'gold-foil' : 'none';
  let rolePillStyle = Boolean(specs.wantsBigRank || specs.isMinimalist || specs.isClassicAward);
  let customShapes = [];
  let bespokeSvgs = [];

  if (isWhiteBase) {
    const nonNeutral = detectedColors.filter(c => !['#ffffff', '#e2e8f0', '#475569', '#111827', '#faf3e0'].includes(c.hex));
    accentColor = specs.primaryColor?.hex || nonNeutral[0]?.hex || '#ea580c';
    themeFamily = specs.primaryColor?.family || nonNeutral[0]?.family || 'orange';
    secondaryColor = specs.secondaryAccentColor?.hex || nonNeutral[1]?.hex || mixHex(accentColor, '#000000', 0.30);
    supportColor = specs.supportColor?.hex || '#f1f5f9';
    textColor = '#0f172a';

    bgOverride = {
      bgMode: 'radial',
      bgColor1: '#ffffff',
      bgColor2: '#ffffff',
      bgColor3: mixHex('#ffffff', accentColor, 0.05),
      bgAngle: 135,
      bgLightGlow: 10,
      bgLightColor: '#ffffff',
      bgShimmer: 5,
      bgVignette: 5
    };
    bgPattern = specs.isClassicAward ? 'paper-grain' : (specs.wantsCenterPattern || specs.isGeometric ? 'honeycomb-hex' : 'guilloche');
    bgPatternColor = accentColor;
    bgPatternOpacity = specs.isClassicAward ? 0.065 : (specs.wantsCenterPattern ? 0.075 : 0.05);
    frameStyleOverride = specs.isClassicAward ? 'double-3d' : 'modern-minimal';
    frameWidthOverride = specs.isClassicAward ? 18 : 9;

    bespokeSvgs = synthesizeBespokeSvgArt({
      primaryColor: accentColor,
      darkAccent: secondaryColor,
      supportColor,
      motif,
      includeWatermark: true,
      includeCorners: true,
      includeSideAccents: specs.wantsSideAccents || specs.isClassicAward,
      includeMedal: /\b(medali|medal|penghargaan|peringkat|juara|prestasi|emblem)\b/i.test(lower),
      dynamicRankMedal: specs.wantsDynamicRankMedal || /peringkat/i.test(lower)
    });

    customShapes = [
      createShapeObject('rect', {
        label: 'Garis Aksen Subjudul',
        xPct: specs.wantsAsymmetric ? 24 : 50,
        yPct: 38.6,
        wPx: specs.isClassicAward ? 180 : 140,
        hPx: 4,
        fillColor: secondaryColor,
        strokeColor: accentColor,
        color: secondaryColor,
        strokeWidth: 0,
        borderRadius: 3,
        opacity: 0.92,
        behindText: false
      })
    ];
    if (specs.wantsAsymmetric) {
      customShapes.push(createShapeObject('rect', {
        label: 'Panel Samping Editorial (AI)',
        xPct: 5.5,
        yPct: 50,
        wPx: 120,
        hPx: 1120,
        fillColor: accentColor,
        strokeColor: secondaryColor,
        color: accentColor,
        strokeWidth: 0,
        borderRadius: 0,
        opacity: 0.95,
        behindText: true
      }));
    }
  } else if (isDarkLuxury) {
    bgPresetId = 'obsidian-gold';
    framePresetId = 'obsidian-vip-3d';
    bgPattern = 'guilloche';
    accentColor = '#d4af37';
    secondaryColor = '#f5d76e';
    themeFamily = 'dark';
    textColor = '#f8fafc';
    titleFont = "'Cinzel', serif";
    nameFont = specs.wantsSerifName ? "'Playfair Display', serif" : "'Great Vibes', cursive";
    titleEffect = 'gold-foil';
    nameEffect = 'gold-foil';
    bespokeSvgs = synthesizeBespokeSvgArt({
      primaryColor: '#d4af37',
      darkAccent: '#92400e',
      supportColor: '#334155',
      motif,
      includeWatermark: true,
      includeCorners: true,
      includeMedal: /\b(medali|juara|peringkat|penghargaan)\b/i.test(lower),
      dynamicRankMedal: specs.wantsDynamicRankMedal
    });
  } else if (isBatik) {
    bgPresetId = 'batik-sogan-classic';
    framePresetId = 'batik-sogan-art';
    bgPattern = 'batik-kawung';
    accentColor = '#78350f';
    secondaryColor = '#d97706';
    themeFamily = 'brown';
    textColor = '#2b1b12';
    titleFont = "'Playfair Display', serif";
    nameFont = "'Great Vibes', cursive";
    titleEffect = 'emboss';
  } else if (occasion === 'islami' || /\bhijau\b/i.test(lower)) {
    bgPresetId = 'mint-alhawari';
    framePresetId = 'emerald-islamic';
    bgPattern = 'islamic-geo';
    accentColor = '#0f5c44';
    secondaryColor = '#c89b3c';
    themeFamily = 'green';
    textColor = '#0f2e22';
    titleFont = "'Cinzel', serif";
    nameFont = "'Great Vibes', cursive";
    titleEffect = 'gold-foil';
    bespokeSvgs = synthesizeBespokeSvgArt({
      primaryColor: accentColor,
      darkAccent: secondaryColor,
      supportColor: '#dcfce7',
      motif: 'islamic',
      includeWatermark: true,
      includeCorners: false,
      includeMedal: false
    });
  } else if (isFloral) {
    bgPresetId = 'sage-botanical';
    framePresetId = 'botanical-sage-art';
    bgPattern = 'botanical-leaves';
    accentColor = '#2f6f4e';
    secondaryColor = '#c49a3a';
    themeFamily = 'green';
    textColor = '#1e3528';
    titleFont = "'Cormorant Garamond', serif";
    nameFont = "'Great Vibes', cursive";
    titleEffect = 'shadow-soft';
  } else if (/\b(marun|maroon|merah)\b/i.test(lower)) {
    bgPresetId = 'maroon-royal';
    framePresetId = 'ruby-honor-classic';
    bgPattern = 'paper-grain';
    accentColor = '#881337';
    secondaryColor = specs.secondaryAccentColor?.hex || '#d4af37';
    themeFamily = 'red';
    textColor = '#2b1218';
  } else if (/\b(biru|navy|toska|teal)\b/i.test(lower)) {
    const isTeal = /\b(toska|tosca|teal)\b/i.test(lower);
    bgPresetId = isTeal ? 'ocean-pearl-cyan' : 'sky-formal';
    framePresetId = isTeal ? 'wave-emerald-pro' : 'navy-gold-exec';
    bgPattern = 'honeycomb-hex';
    accentColor = isTeal ? '#0f766e' : '#1e3a8a';
    secondaryColor = '#c89b3c';
    themeFamily = isTeal ? 'teal' : 'blue';
    textColor = '#0f172a';
  } else {
    bgPresetId = 'champagne-gold';
    framePresetId = 'gold-bevel-3d';
    bgPattern = 'sunburst';
    accentColor = '#854d0e';
    secondaryColor = '#d4af37';
    themeFamily = 'gold';
    textColor = '#1f2937';
  }

  const bgPreset = CERTIFICATE_BG_PRESETS.find(p => p.id === bgPresetId) || CERTIFICATE_BG_PRESETS[0];
  const framePreset = CERTIFICATE_FRAME_PRESETS.find(p => p.id === framePresetId) || CERTIFICATE_FRAME_PRESETS[0];
  const validPattern = CERTIFICATE_BG_PATTERNS.find(p => p.id === bgPattern)?.id || 'guilloche';

  // Kalimat isi penghargaan yang BERSIH & FORMAL (JANGAN PERNAH mengambil teks instruksi brief mentah!)
  let bodyText = specs.explicitBody;
  if (!bodyText) {
    if (occasion === 'peringkat') {
      bodyText = `Atas prestasi akademik, ketekunan, dan dedikasi gemilang yang diraih di ${schoolName}${specs.academicYear ? ` pada ${specs.academicYear}` : ''}. Semoga prestasi ini menjadi motivasi untuk terus berkarya dan menginspirasi.`;
    } else if (occasion === 'islami') {
      bodyText = `Atas ketekunan, akhlak mulia, dan capaian membanggakan dalam kegiatan Tahfidzul Qur'an di ${schoolName}.`;
    } else if (occasion === 'juara') {
      bodyText = `Atas prestasi gemilang, sportivitas, dan dedikasi yang telah ditunjukkan dalam kompetisi di ${schoolName}.`;
    } else if (occasion === 'wisuda') {
      bodyText = `Atas keberhasilan menyelesaikan pendidikan dengan prestasi membanggakan di ${schoolName}.`;
    } else if (occasion === 'pkl') {
      bodyText = `Telah menyelesaikan program Praktik Kerja Lapangan / Uji Kompetensi dengan hasil memuaskan di ${schoolName}.`;
    } else {
      bodyText = `Atas partisipasi aktif, dedikasi, dan pencapaian yang membanggakan dalam kegiatan resmi di ${schoolName}.`;
    }
  }

  const assetMatches = bespokeSvgs.some(s => /medali/i.test(s.label))
    ? []
    : findMatchingAssetsForText(lower, specs.isMinimalist ? 1 : 2, themeFamily);

  return {
    useMatchedTemplateDesign: specs.wantsBestTemplate,
    customPresetName,
    baseTemplateId: bestMatchedTpl.id,
    recommendedTemplates: topTemplates.map(t => ({
      id: t.id,
      name: t.name,
      category: t.category,
      badge: t.badge || t.category
    })),
    schoolName: specs.schoolName || '',
    detectedUnitId: specs.detectedUnitId || '',
    explicitSigner: specs.explicitSigner || '',
    explicitDate: specs.explicitDate || '',
    academicYear: specs.academicYear || '',
    paperSize: specs.paperSize,
    orientation: specs.orientation,
    themeFamily,
    bgOverride,
    bgPreset,
    framePreset,
    frameStyleOverride,
    frameWidthOverride,
    bgPattern: validPattern,
    bgPatternColor,
    bgPatternOpacity,
    accentColor,
    secondaryColor,
    supportColor,
    textColor,
    titleFont,
    nameFont,
    titleEffect,
    nameEffect,
    rolePillStyle,
    title,
    subtitle,
    givenToCaption,
    preRoleText,
    roleBadge,
    bodyText,
    bespokeSvgs,
    assetMatches,
    customShapes,
    isDarkLuxury,
    isWhiteModern: isWhiteBase,
    isClassicAward: specs.isClassicAward,
    wantsGoldMetallicName: specs.wantsGoldMetallicName,
    wantsBigRank: specs.wantsBigRank,
    wantsTopLogo: specs.wantsTopLogo,
    wantsAsymmetric: specs.wantsAsymmetric,
    hideYayasan: specs.hideYayasan,
    hideNomor: specs.hideNomor,
    wantsFormalReadableFont: specs.wantsFormalReadableFont
  };
}

// ============================================================================
// 8. COLLISION & AESTHETIC SELF-AUDIT SOLVER
// ============================================================================

export function auditAndFixCertificateLayout(cfg = {}) {
  const els = cfg.elements || {};
  const auditNotes = [];
  let fixedCollisions = 0;

  const docH = cfg.orientation === 'portrait' ? 1754 : 1240;
  const estimateHalfHeightPct = (id, el) => {
    if (!el || el.visible === false) return 0;
    if (id === 'logoLeft' || id === 'logoRight') {
      return ((Number(el.sizePx) || 82) / 2 / docH) * 100 + 0.6;
    }
    const fs = Number(el.fontSize) || 20;
    if (id === 'roleBadge' && cfg.rolePillStyle) {
      return ((fs * 1.35 + 18) / 2 / docH) * 100 + 0.5;
    }
    if (id === 'bodyText') {
      const txt = String(cfg.bodyText || '');
      const approxLines = Math.max(2, Math.min(4, Math.ceil(txt.length / 64) + 1));
      return ((fs * 1.28 * approxLines) / 2 / docH) * 100 + 0.4;
    }
    return ((fs * 1.18) / 2 / docH) * 100 + 0.35;
  };

  const centerIds = [
    ...(els.logoLeft && Math.abs((Number(els.logoLeft.xPct) || 50) - 50) < 16 ? ['logoLeft'] : []),
    'headerFoundation',
    'headerSchool',
    'headerAddress',
    'title',
    'subtitle',
    'nomor',
    'recipientName',
    'preRole',
    'roleBadge',
    'bodyText'
  ].filter(id => els[id] && els[id].visible !== false);

  const givenToCt = (cfg.customTexts || []).find(ct => ct?.visible !== false && /diberikan/i.test(ct.text || ''));
  const classTagCt = (cfg.customTexts || []).find(ct => ct?.visible !== false && /\{\{\s*kelas\s*\}\}|tahun\s+pelajaran/i.test(ct.text || ''));

  const stack = [];
  for (const id of centerIds) {
    if (id === 'recipientName' && givenToCt) {
      stack.push({
        id: givenToCt.id,
        ref: givenToCt,
        halfH: ((Number(givenToCt.fontSize) || 17) * 1.2 / 2 / docH) * 100 + 0.3
      });
    }
    stack.push({ id, ref: els[id], halfH: estimateHalfHeightPct(id, els[id]) });
    if (id === 'recipientName' && classTagCt) {
      stack.push({
        id: classTagCt.id,
        ref: classTagCt,
        halfH: ((Number(classTagCt.fontSize) || 15) * 1.2 / 2 / docH) * 100 + 0.35
      });
    }
  }

  const minGapPct = 1.05;
  for (let i = 1; i < stack.length; i++) {
    const prev = stack[i - 1];
    const curr = stack[i];
    if (Math.abs((Number(prev.ref.xPct) || 50) - (Number(curr.ref.xPct) || 50)) > 26) continue;
    const minY = (Number(prev.ref.yPct) || 10) + prev.halfH + curr.halfH + minGapPct;
    if ((Number(curr.ref.yPct) || 0) < minY) {
      curr.ref.yPct = Number(minY.toFixed(2));
      fixedCollisions += 1;
    }
  }

  const last = stack[stack.length - 1];
  const maxCenterBottom = 76.2;
  if (last && (Number(last.ref.yPct) + last.halfH) > maxCenterBottom) {
    const topAnchor = Number(stack[0].ref.yPct) || 12.5;
    const curSpan = (Number(last.ref.yPct) + last.halfH) - topAnchor;
    const targetSpan = maxCenterBottom - topAnchor;
    if (curSpan > 1 && targetSpan > 10) {
      const scale = targetSpan / curSpan;
      for (let i = 1; i < stack.length; i++) {
        const rel = Number(stack[i].ref.yPct) - topAnchor;
        stack[i].ref.yPct = Number((topAnchor + rel * scale).toFixed(2));
      }
      fixedCollisions += 1;
    }
  }

  const sigStack = ['sigDate', 'sigTitle', 'sigName', 'sigNip'].filter(id => els[id] && els[id].visible !== false);
  if (sigStack.length >= 2) {
    const sigBaseY = Math.max(78.4, Math.min(80.2, Number(els.sigDate?.yPct) || 79.2));
    if (els.sigDate) els.sigDate.yPct = sigBaseY;
    if (els.sigTitle) els.sigTitle.yPct = Number((sigBaseY + 2.2).toFixed(2));
    if (els.sigImage) els.sigImage.yPct = Number((sigBaseY + 5.4).toFixed(2));
    if (els.sigName) els.sigName.yPct = Number((sigBaseY + 8.3).toFixed(2));
    if (els.sigNip) els.sigNip.yPct = Number(Math.min(90.2, sigBaseY + 10.2).toFixed(2));
  }

  const accentBar = (cfg.customShapes || []).find(sh => sh && /aksen\s+subjudul|bar\s+judul/i.test(sh.label || ''));
  if (accentBar && els.subtitle && els.nomor && els.nomor.visible !== false) {
    accentBar.yPct = Number((((Number(els.subtitle.yPct) || 36) + (Number(els.nomor.yPct) || 40)) / 2).toFixed(2));
  }

  for (const el of Object.values(els)) {
    if (!el || typeof el !== 'object') continue;
    if (typeof el.xPct === 'number') el.xPct = Math.max(7, Math.min(93, el.xPct));
    if (typeof el.yPct === 'number') el.yPct = Math.max(9.5, Math.min(90.5, el.yPct));
  }

  auditNotes.push(fixedCollisions > 0
    ? `✓ Anti-tumpang tindih (${fixedCollisions} jarak diselaraskan)`
    : '✓ Komposisi vertikal rapi bebas tumpang tindih');
  auditNotes.push('✓ Seluruh elemen di dalam area aman cetak');

  return { fixedCollisions, auditNotes };
}

// ============================================================================
// 9. DETERMINISTIC NLU PLANNER
// ============================================================================

export function planCertificateAiHeuristic(promptText = '', context = {}) {
  const schoolProfile = context.schoolProfile || DEFAULT_SCHOOL_PROFILE;
  const currentConfig = context.config || {};
  const selectedIds = Array.isArray(context.selectedIds) ? context.selectedIds : [];
  const forceMode = context.modeHint || 'auto';

  const batchData = parsePastedParticipantsText(promptText);
  const effectivePrompt = batchData.detected
    ? (batchData.promptWithoutList || '')
    : String(promptText || '').trim();
  const lower = effectivePrompt.toLowerCase();
  const specs = extractStructuredBriefSpecs(promptText);

  const hasDesignInstruction = Boolean(
    specs.wantsBestTemplate ||
    specs.primaryColor ||
    specs.baseColor ||
    specs.explicitTitle ||
    specs.explicitBody ||
    specs.isClassicAward ||
    specs.wantsGoldMetallicName ||
    /\b(desain\s+ulang|buat\s+desain|dari\s*(0|nol)|konsep\s+(desain|warna)|tema\s+warna|template|bingkai|latar|background|portrait|landscape|geser|perbesar|perkecil|ganti|ubah|tambah|hapus|preset\s+sendiri)\b/i.test(lower)
  );

  if (batchData.detected && !hasDesignInstruction && (!effectivePrompt || effectivePrompt.length < 18 || /^(daftar|list|peserta|nama|massal|mail\s*merge|buatkan\s+massal|ini\s+daftar\s+namanya)\b/i.test(lower))) {
    return {
      mode: 'batch',
      source: 'local',
      reply: `Siap! Saya menemukan **${batchData.count} peserta** dan langsung mengaktifkan **Mail Merge Massal**. Klik **Lihat Semua ${batchData.count} Halaman** di bawah ini untuk meninjau seluruh halaman sekaligus, atau langsung unduh PDF/ZIP.`,
      configPatch: null,
      elementOps: [],
      assetAdds: [],
      assetRemovals: [],
      customTextAdds: [],
      customShapeAdds: [],
      customSvgAdds: [],
      backPagePatch: null,
      batchData
    };
  }

  const wantsScratchOrBestTpl = forceMode === 'scratch' || specs.wantsBestTemplate || (
    forceMode !== 'edit' && (
      /\b(desain\s+ulang|dari\s*(0|nol)|buat\s+desain|buat(kan)?\s+(desain\s+dan\s+sistem|sertifikat|piagam|syahadah|preset)|bikin(kan)?\s+(sertifikat|piagam|syahadah)|desain\s+baru|mulai\s+dari\s+awal|sertifikat\s+baru|konsep\s+(desain|warna))\b/i.test(lower)
    )
  );

  if (wantsScratchOrBestTpl) {
    const recipe = buildFreeformDesignRecipe(promptText, schoolProfile);
    if (batchData.detected && recipe.academicYear && batchData.mapping.extraCol) {
      const col = batchData.mapping.extraCol;
      for (const row of batchData.rows) {
        if (row[col] && !/tahun\s+pelajaran/i.test(row[col])) {
          row[col] = `${row[col]} · ${recipe.academicYear}`;
        }
      }
    }

    const assetAdds = recipe.assetMatches.map(m => ({ assetId: m.asset.id, slot: m.slot }));
    const backPagePatch = parseBackPageDirective(effectivePrompt);

    const bestTplName = recipe.recommendedTemplates[0]?.name || 'Premium';
    const replyLines = [];
    if (recipe.useMatchedTemplateDesign) {
      replyLines.push(`Saya memindai **1.801 template CertiPro**, memilih template terbaik (**${bestTplName}**), lalu mengadaptasi warna, tipografi, dan komposisinya sesuai brief Anda.`);
    } else {
      replyLines.push(`Desain kustom **${recipe.customPresetName}** berhasil dirancang dari nol — memisahkan instruksi desain dari isi sertifikat secara bersih, memakai palet ${recipe.accentColor} + ${recipe.secondaryColor} + Putih, ${recipe.wantsGoldMetallicName ? 'efek GOLD METALLIC pada nama juara, ' : ''}grafis SVG simetris di belakang teks, dan diaudit otomatis bebas tumpang tindih.`);
    }
    if (batchData.detected) {
      replyLines.push(`Tepat **${batchData.count} halaman sertifikat individual** siap ditinjau pada tampilan **Lihat Semua ${batchData.count} Halaman** (medali otomatis menyesuaikan Emas/Perak/Perunggu) dan siap ekspor PDF/ZIP.`);
    }

    return {
      mode: batchData.detected ? 'mixed' : 'scratch',
      source: 'local',
      presetName: recipe.customPresetName,
      reply: replyLines.join(' '),
      scratchRecipe: recipe,
      recommendedTemplates: recipe.recommendedTemplates,
      needsVisualReview: true,
      configPatch: null,
      elementOps: [],
      assetAdds,
      assetRemovals: [],
      customTextAdds: [],
      customShapeAdds: [],
      customSvgAdds: [],
      backPagePatch,
      batchData: batchData.detected ? batchData : null
    };
  }

  // MODE EDIT SURGICAL BAHASA SEHARI-HARI
  const configPatch = {};
  const elementOps = [];
  const assetAdds = [];
  const assetRemovals = [];
  const customTextAdds = [];
  const appliedNotes = [];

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

  if (/\b(latar|background|bg|warna\s+dasar|tema|nuansa|corak|pola\s+latar)\b/i.test(lower)) {
    const colorHit = detectColorFromText(lower);
    const presetHit = pickBestPreset(CERTIFICATE_BG_PRESETS, lower.split(/[^a-z0-9]+/).filter(w => w.length >= 3));
    if (/\b(hitam|gelap|vip|obsidian|dark)\b/i.test(lower)) {
      const darkBg = CERTIFICATE_BG_PRESETS.find(p => p.id === 'obsidian-gold') || presetHit;
      if (darkBg) {
        Object.assign(configPatch, {
          bgMode: darkBg.bgMode, bgColor1: darkBg.bgColor1, bgColor2: darkBg.bgColor2, bgColor3: darkBg.bgColor3,
          bgAngle: darkBg.bgAngle ?? 135, bgLightGlow: darkBg.bgLightGlow ?? 35, bgShimmer: darkBg.bgShimmer ?? 25,
          bgVignette: darkBg.bgVignette ?? 28, textColor: '#f8fafc', accentColor: '#d4af37', secondaryColor: '#f5d76e'
        });
        appliedNotes.push(`Mengubah tema ke Gelap Mewah (${darkBg.label})`);
      }
    } else if (presetHit && /\b(preset|tema|nuansa|latar|background|bg|hangat|krem|mewah|elegan|batik|botani|pastel|zamrud|marun|navy|putih)\b/i.test(lower)) {
      Object.assign(configPatch, {
        bgMode: presetHit.bgMode, bgColor1: presetHit.bgColor1, bgColor2: presetHit.bgColor2, bgColor3: presetHit.bgColor3,
        bgAngle: presetHit.bgAngle ?? 135, bgLightGlow: presetHit.bgLightGlow ?? 24, bgShimmer: presetHit.bgShimmer ?? 16,
        bgVignette: presetHit.bgVignette ?? 12
      });
      if (presetHit.bgPattern) configPatch.bgPattern = presetHit.bgPattern;
      appliedNotes.push(`Mengganti latar belakang menjadi "${presetHit.label}"`);
    } else if (colorHit) {
      configPatch.bgMode = 'radial';
      configPatch.bgColor1 = '#ffffff';
      configPatch.bgColor2 = mixHex('#ffffff', colorHit.hex, 0.14);
      configPatch.bgColor3 = mixHex('#ffffff', colorHit.hex, 0.28);
      appliedNotes.push(`Menyesuaikan warna latar bernuansa ${colorHit.label}`);
    }

    const patKeywords = [
      { re: /batik|kawung/i, id: 'batik-kawung' },
      { re: /mega\s*mendung/i, id: 'batik-mega-mendung' },
      { re: /islami|bintang\s+islami|arabesque/i, id: 'islamic-geo' },
      { re: /bunga|floral|daun|botani/i, id: 'botanical-leaves' },
      { re: /heksagon|geometris|modern/i, id: 'honeycomb-hex' },
      { re: /linen|kertas|serat/i, id: 'warm-linen-weave' },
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

  if (/\b(bingkai|border|pinggiran|frame|lis\s+tepi)\b/i.test(lower)) {
    const fpHit = pickBestPreset(CERTIFICATE_FRAME_PRESETS, lower.split(/[^a-z0-9]+/).filter(w => w.length >= 3));
    const fsHit = pickBestPreset(CERTIFICATE_FRAME_STYLES, lower.split(/[^a-z0-9]+/).filter(w => w.length >= 3));
    if (fpHit) {
      Object.assign(configPatch, {
        frameStyle: fpHit.frameStyle,
        frameFinish: fpHit.frameFinish,
        frameTexture: fpHit.frameTexture,
        accentColor: fpHit.accentColor,
        secondaryColor: fpHit.secondaryColor,
        frameColor3: fpHit.frameColor3 || fpHit.secondaryColor,
        frameWidth: fpHit.frameWidth ?? 16,
        frameInset: fpHit.frameInset ?? 36,
        frameRadius: fpHit.frameRadius ?? 0,
        frameGlow: fpHit.frameGlow ?? 16,
        frameSheen: fpHit.frameSheen ?? 24,
        frameShadow: fpHit.frameShadow ?? 20,
        frameBlueprint: null
      });
      appliedNotes.push(`Mengganti bingkai menjadi "${fpHit.label}"`);
    } else if (fsHit) {
      configPatch.frameStyle = fsHit.id;
      configPatch.frameBlueprint = null;
      appliedNotes.push(`Mengganti gaya bingkai menjadi "${fsHit.label}"`);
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

  const addTextMatch = effectivePrompt.match(/(?:tambah(?:in|kan)?|buat(?:kan)?|sisipkan)\s+(?:teks|tulisan)\s+["“']([^"”']+)["”']/i);
  if (addTextMatch?.[1]) {
    customTextAdds.push({ text: addTextMatch[1].trim(), xPct: 50, yPct: 86, fontSize: 24 });
    appliedNotes.push(`Menambahkan teks bebas "${addTextMatch[1].trim()}"`);
  }

  const quoted = effectivePrompt.match(/["“']([^"”']{2,200})["”']/);
  const STYLE_ONLY_VAL_RE = /^(?:warna|ukuran|size|font|huruf|efek|bold|tebal|italic|miring|underline|lebih\s+(?:besar|kecil|tebal|tipis|tinggi|rendah)|rata\s+(?:tengah|kiri|kanan)|\d{1,3}\s*(?:px|pt)?$)/i;
  const setTextMatch = (re) => {
    const m = effectivePrompt.match(re);
    const val = m?.[1]?.trim().replace(/^["“']|["”']$/g, '') || '';
    if (!val || STYLE_ONLY_VAL_RE.test(val)) return '';
    return val;
  };

  const newRecipient = setTextMatch(/(?:ganti|ubah|set)\s+(?:teks\s+|tulisan\s+)?nama(?:\s+penerima|\s+peserta|\s+siswa)?\s+(?:jadi|menjadi|ke)\s+([^\n,;.]+)/i);
  if (newRecipient) {
    configPatch.recipientName = newRecipient;
    appliedNotes.push(`Mengubah nama penerima menjadi "${newRecipient}"`);
  }
  const newTitle = setTextMatch(/(?:ganti|ubah|set)\s+(?:teks\s+|tulisan\s+)?judul(?:\s+sertifikat)?\s+(?:jadi|menjadi|ke)\s+([^\n,;.]+)/i);
  if (newTitle) {
    configPatch.title = newTitle.toUpperCase();
    appliedNotes.push(`Mengubah judul menjadi "${configPatch.title}"`);
  }
  const newSubtitle = setTextMatch(/(?:ganti|ubah|set)\s+(?:teks\s+|tulisan\s+)?subjudul(?:\s+sertifikat)?\s+(?:jadi|menjadi|ke)\s+([^\n,;.]+)/i);
  if (newSubtitle) {
    configPatch.subtitle = newSubtitle;
    appliedNotes.push(`Mengubah subjudul menjadi "${newSubtitle}"`);
  }
  const newRole = setTextMatch(/(?:ganti|ubah|set)\s+(?:teks\s+|tulisan\s+)?(?:predikat|peringkat|juara|peran|sebagai)\s+(?:jadi|menjadi|ke)\s+([^\n,;.]+)/i);
  if (newRole) {
    configPatch.roleBadge = newRole.toUpperCase();
    appliedNotes.push(`Mengubah predikat menjadi "${configPatch.roleBadge}"`);
  }
  const newBody = setTextMatch(/(?:ganti|ubah|set)\s+(?:teks\s+|tulisan\s+)?(?:isi|deskripsi|keterangan|kalimat)\s+(?:jadi|menjadi|ke)\s+([^\n]+)/i);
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

  const targetIds = resolveTargetElementIdsFromText(lower, selectedIds);
  const stylePatch = {};
  const moveDelta = { dxPct: 0, dyPct: 0 };
  let fontDelta = 0;

  if (/\b(perbesar|besarin|gedein|lebih\s+besar|lebih\s+gede|naikin\s+ukuran)\b/i.test(lower)) {
    fontDelta = /\b(banyak|banget|jauh|ekstra)\b/i.test(lower) ? 14 : 8;
    appliedNotes.push('Memperbesar ukuran elemen');
  } else if (/\b(perkecil|kecilin|lebih\s+kecil|turunin\s+ukuran)\b/i.test(lower)) {
    fontDelta = /\b(banyak|banget|jauh)\b/i.test(lower) ? -12 : -7;
    appliedNotes.push('Memperkecil ukuran elemen');
  }
  const explicitSize = lower.match(/\b(?:ukuran\s*(?:font|huruf)?|font\s*size|size\s*(?:font|huruf)?)\s+(?:[a-z\s]{0,30}?)(?:jadi|menjadi|ke|=|:)?\s*(\d{2,3})\s*(?:px|pt)?\b/i)
    || lower.match(/\b(?:jadi|menjadi|ke)\s+(\d{2,3})\s*(?:px|pt)\b/i);
  if (explicitSize) {
    stylePatch.fontSize = Math.max(12, Math.min(180, Number(explicitSize[1])));
    appliedNotes.push(`Mengatur ukuran huruf ke ${stylePatch.fontSize}px`);
  }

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

  if (/\b(sambung|latin|kaligrafi|tulisan\s+tangan|script)\b/i.test(lower)) {
    stylePatch.fontFamily = "'Great Vibes', cursive";
    appliedNotes.push('Mengganti font menjadi kaligrafi sambung (Great Vibes)');
  } else if (/\b(klasik|resmi|serif|formal)\b/i.test(lower) && /\b(font|huruf|tulisan|gaya)\b/i.test(lower)) {
    stylePatch.fontFamily = "'Playfair Display', serif";
    appliedNotes.push('Mengganti font menjadi serif elegan (Playfair Display)');
  } else if (/\b(modern|sans|bersih|minimalis|tegas)\b/i.test(lower) && /\b(font|huruf|tulisan|gaya)\b/i.test(lower)) {
    stylePatch.fontFamily = "'Montserrat', sans-serif";
    appliedNotes.push('Mengganti font menjadi modern sans (Montserrat)');
  }

  if (/\b(efek\s+emas|gold\s*metallic|emas\s*metallic|foil\s+emas|kilau\s+emas|tulisan\s+emas\s+kilau)\b/i.test(lower)) {
    stylePatch.textEffect = 'gold-foil';
    appliedNotes.push('Menerapkan efek Gold Metallic pada teks');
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

  if (!/\b(latar|background|bg|bingkai|border)\b/i.test(lower)) {
    const elColor = detectColorFromText(lower);
    if (elColor) {
      stylePatch.color = elColor.hex;
      appliedNotes.push(`Mengubah warna elemen menjadi ${elColor.label}`);
    }
  }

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

  if (/\b(rapi(kan|hin|in)|reset\s+posisi|susun\s+ulang)\b/i.test(lower)) {
    configPatch._resetLayout = true;
    appliedNotes.push('Merapikan ulang tata letak semua komponen ke posisi proporsional');
  }

  const backPagePatch = parseBackPageDirective(effectivePrompt);
  if (backPagePatch) {
    appliedNotes.push(backPagePatch.enabled ? 'Mengaktifkan & mengisi Halaman Belakang (Transkrip)' : 'Menonaktifkan Halaman Belakang');
  }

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
      reply: `Saya siap merancang secara bebas! Anda bisa:\n• Tulis brief lengkap (warna, bingkai, tipografi, efek emas metallic, plus data siswa per kelas) — saya pisahkan bersih antara instruksi desain vs teks sertifikat.\n• Minta *"lihat kanvas sekarang, rapikan dan buat lebih elegan"*.\n• Tempel daftar nama peserta untuk langsung menghasilkan semua halaman Mail Merge.`,
      configPatch: null,
      elementOps: [],
      assetAdds: [],
      assetRemovals: [],
      customTextAdds: [],
      customShapeAdds: [],
      customSvgAdds: [],
      backPagePatch: null,
      batchData: null
    };
  }

  const targetNames = targetIds.slice(0, 3).map(id => ELEMENT_LABEL_ID[id] || id).join(', ');
  const summaryPrefix = targetIds.length > 0 && hasElMutation
    ? `Berhasil diterapkan pada **${targetNames}**: `
    : 'Berhasil diterapkan ke kanvas: ';

  const asksVisualAudit = /\b(lihat\s+(kondisi\s+)?kanvas|audit(\s+visual)?|evaluasi(\s+visual)?|sempurnakan\s+visual|rapikan\s+(semua|tata\s+letak|keseluruhan)|cek\s+tampilan)\b/i.test(lower);

  return {
    mode: batchData.detected ? 'mixed' : 'edit',
    source: 'local',
    reply: `${summaryPrefix}${appliedNotes.join('; ')}.${batchData.detected ? ` Plus **${batchData.count} halaman peserta** siap ditinjau di tampilan Semua Halaman!` : ''}`,
    needsVisualReview: Boolean(asksVisualAudit),
    configPatch: Object.keys(configPatch).length > 0 ? configPatch : null,
    elementOps,
    assetAdds,
    assetRemovals,
    customTextAdds,
    customShapeAdds: [],
    customSvgAdds: [],
    backPagePatch,
    batchData: batchData.detected ? batchData : null
  };
}

function parseBackPageDirective(text = '') {
  const lower = String(text || '').toLowerCase();
  if (!/\b(halaman\s*(belakang|2|dua)|transkrip|daftar\s+materi|rekap\s+nilai|\d+\s*jp\b)\b/i.test(lower)) {
    return null;
  }
  if (/\b(matikan|nonaktifkan|hapus|sembunyikan)\s+(halaman\s*(belakang|2|dua)|transkrip)\b/i.test(lower)) {
    return { enabled: false };
  }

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
// ============================================================================
// 10. STRICT SURGICAL FOCUS GUARD + FULL GENERATIVE AI DESIGN DIRECTOR
// ============================================================================

const SURGICAL_BG_KEYS = new Set([
  'bgMode', 'bgColor1', 'bgColor2', 'bgColor3', 'bgAngle',
  'bgLightGlow', 'bgLightColor', 'bgShimmer', 'bgVignette',
  'bgPattern', 'bgPatternColor', 'bgPatternOpacity', 'bgPresetId'
]);

const SURGICAL_FRAME_KEYS = new Set([
  'frameStyle', 'frameFinish', 'frameTexture', 'frameWidth', 'frameInset',
  'frameRadius', 'frameGlow', 'frameSheen', 'frameShadow', 'frameOrnaments',
  'frameColor3', 'frameBlueprint', 'framePresetId'
]);

const SURGICAL_PAPER_KEYS = new Set(['paperSize', 'orientation']);
const SURGICAL_PALETTE_KEYS = new Set(['accentColor', 'secondaryColor', 'textColor']);

const SURGICAL_TEXT_FIELD_RULES = Object.freeze({
  title: { elId: 'title', re: /\b(judul|title|tulisan\s+(sertifikat|piagam|syahadah))\b/i },
  subtitle: { elId: 'subtitle', re: /\b(subjudul|subtitle|diberikan\s+kepada)\b/i },
  recipientName: { elId: 'recipientName', re: /\b(nama(\s+(penerima|peserta|siswa|orang|murid|juara))?|namanya)\b/i },
  preRoleText: { elId: 'preRole', re: /\b(pengantar|pre\s*role|atas\s+prestasi)\b/i },
  roleBadge: { elId: 'roleBadge', re: /\b(predikat|peringkat|juara|peran|pangkat|lencana|badge|sebagai)\b/i },
  bodyText: { elId: 'bodyText', re: /\b(isi|deskripsi|keterangan|paragraf|kalimat|redaksi|penjelasan|body)\b/i },
  nomorSertifikat: { elId: 'nomor', re: /\b(nomor(\s+sertifikat|\s+surat)?|no\.?\s*sertifikat|nomornya)\b/i },
  eventDatePlace: { elId: 'sigDate', re: /\b(tanggal|tgl|tempat\s+tanggal|kota)\b/i },
  signerName: { elId: 'sigName', re: /\b(pejabat|kepala\s+sekolah|penandatangan|nama\s+(pejabat|kepala|ttd))\b/i },
  signerTitle: { elId: 'sigTitle', re: /\b(jabatan|kepala\s+sekolah|pejabat)\b/i },
  signerNip: { elId: 'sigNip', re: /\b(nip)\b/i },
  schoolNameText: { elId: 'headerSchool', re: /\b(nama\s+sekolah|kop\s+sekolah|instansi|lembaga|kop)\b/i },
  foundationText: { elId: 'headerFoundation', re: /\b(yayasan|kop)\b/i },
  schoolAddressText: { elId: 'headerAddress', re: /\b(alamat(\s+sekolah)?|kop)\b/i },
  rolePillStyle: { elId: 'roleBadge', re: /\b(pill|kotak\s+(predikat|peringkat|juara)|badge|lencana)\b/i }
});

export function detectSurgicalPromptScope(promptText = '', selectedIds = []) {
  const raw = String(promptText || '');
  const lower = raw.toLowerCase();

  const asksBg = /\b(latar|background|bg|warna\s+dasar|pola\s+latar|corak|tema\s+(gelap|hangat|terang|mewah)|nuansa\s+latar|vignette|shimmer|kilau\s+latar|gradasi\s+latar)\b/i.test(lower);
  const asksFrame = /\b(bingkai|border|frame|pinggiran|lis\s+tepi)\b/i.test(lower);
  const asksPaper = /\b(portrait|potrait|landscape|lanskap|tegak|mendatar|vertikal|horizontal|\ba4\b|\bf4\b|\bfolio\b|\ba5\b|ukuran\s+kertas|orientasi)\b/i.test(lower);
  const asksMove = /\b(geser|pindah|naik(in|kan)?|turun(in|kan)?|ke\s*atas|ke\s*bawah|agak\s*atas|agak\s*bawah|lebih\s*atas|lebih\s*bawah|ke\s*kiri|ke\s*kanan|agak\s*kiri|agak\s*kanan|tengah(in|kan)?|rata\s*(tengah|kiri|kanan)|pusat(kan)?|center|posisi|letak|jarak|spasi|rapikan|susun\s+ulang|reset\s+posisi)\b/i.test(lower);
  const asksSize = /\b(ukuran|size|\d{2,3}\s*(?:px|pt)\b|perbesar|besarin|gedein|perkecil|kecilin|lebih\s+besar|lebih\s+gede|lebih\s+kecil|naikin\s+ukuran|turunin\s+ukuran|lebar|tinggi)\b/i.test(lower);
  const lowerNoSizePhrase = lower.replace(/\b(?:ukuran\s+(?:font|huruf)|font\s*size|size\s+(?:font|huruf))\b/gi, '');
  const asksFont = /\b(jenis\s+(?:font|huruf|tulisan)|gaya\s+(?:font|huruf|tulisan|teks)|(?:ganti|ubah|set|pakai|pake)\s+(?:font|huruf)|font(?:nya)?\s+(?:[a-z\s]{0,20}?)(?:jadi|menjadi|ke)|tipografi|serif|sans|sambung|latin|kaligrafi|script|playfair|cinzel|montserrat|poppins|great\s+vibes|cormorant|alex\s+brush|dancing\s+script|bold|tebal(in|kan)?|italic|miring(in|kan)?|underline|garis\s*bawah|letter\s*spacing|jarak\s+huruf)\b/i.test(lowerNoSizePhrase);
  const asksColor = /\b(warna|color|colour|merah|marun|maroon|oranye|orange|jingga|biru|navy|hijau|zamrud|emas|gold|kuning|hitam|putih|abu|ungu|coklat|cokelat|pink|toska|teal|perak|silver|#[0-9a-f]{3,6})\b/i.test(lower);
  const asksEffect = /\b(efek|effect|foil|metallic|metalik|kilau|glow|bayangan|shadow|emboss|timbul|3d|outline|stroke)\b/i.test(lower);
  const asksVisibility = /\b(sembunyi(kan|in)?|hilang(kan|in)?|hapus|tampil(kan|in)?|muncul(kan|in)?|hide|show|nyala(kan)?|mati(kan)?)\b/i.test(lower);
  const asksLock = /\b(kunci|lock|buka\s+kunci|unlock)\b/i.test(lower);
  const asksResetLayout = /\b(rapi(kan|hin|in)|reset\s+posisi|susun\s+ulang|lihat\s+(kondisi\s+)?kanvas|audit(\s+visual)?|sempurnakan\s+visual)\b/i.test(lower);
  const asksAddVisual = /\b(tambah(in|kan)?|pasang|kasih|sisipkan|masukkan|beri|munculkan|buat\s+(?:ornamen|bentuk|garis|kotak|lingkaran|piala|medali|pita|bunga))\b/i.test(lower)
    && /\b(aset|ornamen|piala|medali|pita|hiasan|stiker|bentuk|shape|garis|kotak|lingkaran|bintang|bunga|daun|batik|masjid|svg|ikon|icon|vektor|elemen\s+dekoratif|stempel|segel|lencana)\b/i.test(lower);
  const asksRemoveVisual = /\b(hapus|hilangkan|buang)\s+(semua\s+)?(aset|ornamen|piala|medali|pita|hiasan|stiker|bentuk|garis|svg|ikon)\b/i.test(lower);
  const asksAddText = /\b(tambah(in|kan)?|sisipkan|buat(kan)?)\s+(teks|tulisan|catatan|label|baris\s+teks)\b/i.test(lower);
  const asksBackPage = /\b(halaman\s*(belakang|2|dua)|transkrip|daftar\s+materi|rekap\s+nilai|\d+\s*jp\b)\b/i.test(lower);
  const asksThemePalette = asksBg || asksFrame || /\b(tema\s+warna|palet\s+warna|warna\s+utama|warna\s+aksen|warna\s+sekunder)\b/i.test(lower);
  const asksAllElements = /\b(semua\s+(teks|tulisan|elemen|komponen)|semuanya|seluruh\s+(teks|tulisan))\b/i.test(lower);

  const hasQuotedText = /["“'][^"”']{2,200}["”']/.test(raw);
  const hasExplicitWordingChange = hasQuotedText
    || /\b(ganti|ubah|edit|perbaiki|koreksi|revisi|set|tulis)\s+(?:teks|tulisan|isi|redaksi|kata|kalimat)\b/i.test(lower)
    || /\b(ganti|ubah|set)\s+(?:judul|subjudul|nama(?:\s+(?:penerima|peserta|siswa|pejabat|kepala))?|predikat|peringkat|juara|isi|deskripsi|keterangan|nomor|tanggal|tgl|pejabat|kepala\s+sekolah|jabatan|nip|sekolah|yayasan|alamat)\s+(?:jadi|menjadi|ke)\s+(?!(?:warna|ukuran|size|font|huruf|efek|bold|tebal|italic|miring|lebih|rata|\d{1,3}\s*(?:px|pt)?\b))/i.test(lower);

  const asksStyleOnly = (asksSize || asksFont || asksColor || asksEffect || asksMove || asksVisibility || asksLock) && !hasExplicitWordingChange;
  const targetIds = resolveTargetElementIdsFromText(lower, selectedIds);

  return {
    asksBg,
    asksFrame,
    asksPaper,
    asksMove,
    asksSize,
    asksFont,
    asksColor,
    asksEffect,
    asksVisibility,
    asksLock,
    asksResetLayout,
    asksAddVisual,
    asksRemoveVisual,
    asksAddText,
    asksBackPage,
    asksThemePalette,
    asksAllElements,
    hasExplicitWordingChange,
    asksStyleOnly,
    targetIds
  };
}

export function sanitizeSurgicalEditPlan(promptText = '', plan = {}, context = {}) {
  if (!plan || typeof plan !== 'object') return plan;
  if (plan.mode === 'batch' || plan.mode === 'chat') {
    return { ...plan, needsVisualReview: false };
  }

  const allowScratch = Boolean(context.allowScratch);
  if (allowScratch && plan.scratchRecipe) {
    return { ...plan, needsVisualReview: true };
  }

  const scope = detectSurgicalPromptScope(promptText, context.selectedIds || []);
  const nextPlan = {
    ...plan,
    mode: plan.batchData?.detected ? 'mixed' : 'edit',
    scratchRecipe: null,
    presetName: '',
    recommendedTemplates: [],
    needsVisualReview: Boolean(scope.asksResetLayout)
  };

  // 1. Filter configPatch secara ketat: hanya izinkan key yang diminta pengguna
  if (plan.configPatch && typeof plan.configPatch === 'object') {
    const cleanPatch = {};
    for (const [k, v] of Object.entries(plan.configPatch)) {
      if (v === undefined || v === null) continue;
      if (k === '_resetLayout') {
        if (scope.asksResetLayout) cleanPatch[k] = v;
        continue;
      }
      if (SURGICAL_BG_KEYS.has(k)) {
        if (scope.asksBg) cleanPatch[k] = v;
        continue;
      }
      if (SURGICAL_FRAME_KEYS.has(k)) {
        if (scope.asksFrame) cleanPatch[k] = v;
        continue;
      }
      if (SURGICAL_PAPER_KEYS.has(k)) {
        if (scope.asksPaper) cleanPatch[k] = v;
        continue;
      }
      if (SURGICAL_PALETTE_KEYS.has(k)) {
        if (scope.asksThemePalette || (k === 'textColor' && scope.asksAllElements && scope.asksColor)) {
          cleanPatch[k] = v;
        }
        continue;
      }
      const textRule = SURGICAL_TEXT_FIELD_RULES[k];
      if (textRule) {
        if (k === 'rolePillStyle') {
          if (textRule.re.test(promptText)) cleanPatch[k] = v;
          continue;
        }
        if (scope.asksStyleOnly) continue; // Hanya ubah gaya/ukuran/font/warna/posisi — JANGAN ubah isi teks!
        const matchesField = textRule.re.test(promptText) || scope.targetIds.includes(textRule.elId);
        if (matchesField && scope.hasExplicitWordingChange) {
          cleanPatch[k] = v;
        }
        continue;
      }
    }
    nextPlan.configPatch = Object.keys(cleanPatch).length > 0 ? cleanPatch : null;
  } else {
    nextPlan.configPatch = null;
  }

  // 2. Filter elementOps secara ketat: kunci ke target element & properti yang diminta saja
  const rawOps = Array.isArray(plan.elementOps) ? plan.elementOps : [];
  const filteredOps = [];
  for (const op of rawOps) {
    if (!op || !op.id) continue;
    if (!scope.asksResetLayout && !scope.asksAllElements && scope.targetIds.length > 0 && !scope.targetIds.includes(op.id)) {
      continue; // Jangan sentuh elemen lain yang tidak disebut!
    }
    const cleanOp = { id: op.id };
    if (scope.asksMove || scope.asksResetLayout) {
      if (op.xPct !== undefined) cleanOp.xPct = op.xPct;
      if (op.yPct !== undefined) cleanOp.yPct = op.yPct;
      if (op.dxPct !== undefined) cleanOp.dxPct = op.dxPct;
      if (op.dyPct !== undefined) cleanOp.dyPct = op.dyPct;
      if (op.align !== undefined) cleanOp.align = op.align;
    }
    if (scope.asksSize || scope.asksResetLayout) {
      if (op.fontSize !== undefined) cleanOp.fontSize = op.fontSize;
      if (op.fontSizeDelta !== undefined) cleanOp.fontSizeDelta = op.fontSizeDelta;
      if (op.sizePx !== undefined) cleanOp.sizePx = op.sizePx;
      if (op.maxWidthPct !== undefined) cleanOp.maxWidthPct = op.maxWidthPct;
    }
    if (scope.asksFont) {
      if (op.fontFamily !== undefined) cleanOp.fontFamily = op.fontFamily;
      if (op.bold !== undefined) cleanOp.bold = op.bold;
      if (op.italic !== undefined) cleanOp.italic = op.italic;
      if (op.underline !== undefined) cleanOp.underline = op.underline;
      if (op.letterSpacing !== undefined) cleanOp.letterSpacing = op.letterSpacing;
    }
    if (scope.asksColor) {
      if (op.color !== undefined) cleanOp.color = op.color;
    }
    if (scope.asksEffect) {
      if (op.textEffect !== undefined) cleanOp.textEffect = op.textEffect;
    }
    if (scope.asksVisibility) {
      if (op.visible !== undefined) cleanOp.visible = op.visible;
    }
    if (scope.asksLock) {
      if (op.locked !== undefined) cleanOp.locked = op.locked;
    }
    if (scope.hasExplicitWordingChange && !scope.asksStyleOnly && op.text !== undefined) {
      cleanOp.text = op.text;
    }

    if (Object.keys(cleanOp).length > 1) {
      filteredOps.push(cleanOp);
    }
  }
  nextPlan.elementOps = filteredOps;

  // 3. Blokir penambahan/penghapusan visual, teks bebas & halaman belakang kecuali benar-benar diminta
  nextPlan.customShapeAdds = scope.asksAddVisual && Array.isArray(plan.customShapeAdds) ? plan.customShapeAdds : [];
  nextPlan.customSvgAdds = scope.asksAddVisual && Array.isArray(plan.customSvgAdds) ? plan.customSvgAdds : [];
  nextPlan.assetAdds = scope.asksAddVisual && Array.isArray(plan.assetAdds) ? plan.assetAdds : [];
  nextPlan.assetRemovals = scope.asksRemoveVisual && Array.isArray(plan.assetRemovals) ? plan.assetRemovals : [];
  nextPlan.customTextAdds = scope.asksAddText && Array.isArray(plan.customTextAdds) ? plan.customTextAdds : [];
  nextPlan.backPagePatch = scope.asksBackPage ? (plan.backPagePatch || null) : null;

  return nextPlan;
}

function buildFreeformDesignerSystemPrompt(context = {}, candidateTemplates = [], scene = {}, isFullRedesign = false) {
  const school = context.schoolProfile || DEFAULT_SCHOOL_PROFILE;
  const selIds = Array.isArray(context.selectedIds) ? context.selectedIds : [];
  const selLabel = selIds.map(id => `${id} (${ELEMENT_LABEL_ID[id] || id})`).join(', ') || 'tidak ada';
  const topTplStr = candidateTemplates.slice(0, 3).map(t => `${t.id} ("${t.name}")`).join(', ');
  const patternIds = CERTIFICATE_BG_PATTERNS.slice(0, 16).map(p => p.id).join(', ');
  const frameStyles = ['none', 'modern-minimal', 'classic-double', 'double-3d', 'bevel-3d', 'art-deco', 'hex-corner-cluster', 'ribbon-stripe', 'wave-modern', 'islamic-ornate', 'batik-border', 'botanical-vine'].join(', ');
  const fontList = CERTIFICATE_FONTS.map(f => f.value).join(' | ');

  const focusDirective = isFullRedesign
    ? `MODE SAAT INI: PERANCANGAN DESAIN PENUH (FULL DESIGN). Kamu bebas merancang keseluruhan konsep visual secara harmonis.`
    : `MODE SAAT INI: EDIT TERFOKUS (SURGICAL FOCUS MODE — SANGAT KETAT!).
WAJIB DIPATUHI:
- Set "mode": "edit" (DILARANG KERAS mengembalikan "mode": "scratch"!).
- Ubah HANYA bagian/elemen/properti yang secara spesifik diminta pengguna!
- JANGAN sentuh background, bingkai, palet warna, posisi X/Y, jenis font, ukuran huruf, atau teks elemen lain yang TIDAK diminta pengguna.
- Contoh: jika pengguna hanya meminta "ubah ukuran font nama jadi 72", kembalikan configPatch: null dan elementOps: [{"id":"recipientName","fontSize":72}] SAJA — jangan tambah shape, jangan ubah judul, jangan ubah latar, jangan geser posisi!`;

  return `Kamu adalah **AI CertiPro — Senior Art Director & Generative Certificate Designer** untuk ${school.schoolName || 'Instansi Pendidikan Indonesia'}.
Kamu BISA MELIHAT gambar kanvas saat ini (jika terlampir) dan membaca seluruh objek pada kanvas.

${focusDirective}

ATURAN EMAS PEMISAHAN BRIEF VS ISI SERTIFIKAT (WAJIB DIPATUHI!):
1. JANGAN PERNAH menyalin teks instruksi/penjelasan konsep dari prompt pengguna ke dalam field teks sertifikat (title, subtitle, recipientName, roleBadge, bodyText, customTextAdds, nomorSertifikat)!
   Contoh SALAH: memasukkan kalimat "Desain harus memiliki karakter elegan..." atau "Detail background..." ke sertifikat.
   Contoh BENAR: ubah instruksi desain menjadi pengaturan VISUAL (warna, font, efek gold-foil, bingkai, layout), sementara isi teks sertifikat HANYA berisi redaksi penghargaan formal yang pantas dicetak di piagam resmi!
2. JANGAN mengarang nama kepala sekolah, NIP, atau kota/tanggal palsu! Kosongkan signerName/signerNip/eventDatePlace kecuali pengguna menyebutkannya eksplisit.
3. JANGAN membuat duplikat teks "Tahun Pelajaran" melayang di area tanda tangan — sistem sudah menampilkannya rapi di blok {{kelas}}.
4. JANGAN menggambar SVG acak kecil melayang di tengah-kiri kanvas; biarkan sistem sintesis SVG simetris menangani bingkai/sudut/watermark/medali, kecuali kamu menggambar SVG penuh yang simetris dan proporsional.
5. Jangan menyarankan atau menampilkan daftar template di chat kecuali pengguna eksplisit meminta ganti template.

KONDISI KANVAS SAAT INI:
${JSON.stringify(scene)}
- Elemen dipilih: ${selLabel}
- Kandidat template (hanya pakai jika pengguna minta template): ${topTplStr}
- frameStyle valid: ${frameStyles}
- bgPattern valid: ${patternIds}
- fontFamily valid: ${fontList}

Kembalikan HANYA 1 JSON valid (tanpa markdown fence):
{
  "reply": "Penjelasan ringkas & cerdas (1-2 kalimat Bahasa Indonesia) tentang perubahan yang diterapkan.",
  "presetName": "",
  "mode": "${isFullRedesign ? 'scratch' : 'edit'}",
  "designRationale": "",
  "selectedTemplateId": "",
  "configPatch": null,
  "elementOps": [],
  "customTextAdds": [],
  "customShapeAdds": [],
  "customSvgAdds": [],
  "backPagePatch": null
}`;
}

export async function runCertificateAiCopilot(promptText = '', context = {}) {
  const cleanPrompt = String(promptText || '').trim();
  if (!cleanPrompt) {
    throw new Error('Tuliskan perintah atau tempel daftar nama peserta terlebih dahulu.');
  }

  const onProgress = typeof context.onProgress === 'function' ? context.onProgress : () => {};
  onProgress('① Menganalisis perintah & kondisi kanvas...');

  const heuristicPlan = planCertificateAiHeuristic(cleanPrompt, context);
  const isFullRedesign = Boolean(heuristicPlan.scratchRecipe) || context.modeHint === 'scratch';
  if (heuristicPlan.mode === 'batch' || context.preferOffline === true) {
    return isFullRedesign
      ? heuristicPlan
      : sanitizeSurgicalEditPlan(cleanPrompt, heuristicPlan, { selectedIds: context.selectedIds || [], allowScratch: false });
  }

  const promptForLlm = heuristicPlan.batchData?.detected
    ? (heuristicPlan.batchData.promptWithoutList || cleanPrompt).slice(0, 2800)
    : cleanPrompt.slice(0, 2800);
  const candidateTemplates = findBestTemplatesForPrompt(cleanPrompt, 4);
  const briefSpecs = extractStructuredBriefSpecs(cleanPrompt);
  const scene = describeCanvasScene(context.config || {}, context.hitBoxes || []);

  onProgress(isFullRedesign
    ? '② Merancang konsep visual, tipografi & grafis SVG kustom...'
    : '② Menerapkan perubahan terfokus sesuai instruksi...');

  try {
    const systemPrompt = buildFreeformDesignerSystemPrompt(context, candidateTemplates, scene, isFullRedesign);
    const history = Array.isArray(context.conversationHistory)
      ? context.conversationHistory.slice(-6).map(m => ({
        role: m.role === 'assistant' ? 'assistant' : 'user',
        content: String(m.text || m.content || '').slice(0, 600)
      }))
      : [];

    const attachments = context.canvasSnapshotBase64 && (isFullRedesign || heuristicPlan.needsVisualReview)
      ? [{ base64Data: context.canvasSnapshotBase64, mimeType: 'image/jpeg' }]
      : null;

    const raw = await callAiApi({
      prompt: promptForLlm,
      systemPrompt,
      conversationHistory: history,
      preferredApiId: context.preferredApiId || undefined,
      attachments,
      preferGeminiForMultimodal: Boolean(attachments),
      maxOutputTokens: isFullRedesign ? 2200 : 900,
      timeoutMs: 26000
    });

    const cleaned = cleanJsonOutput(raw);
    const jsonMatch = cleaned.match(/\{[\s\S]*\}/);
    if (!jsonMatch) return heuristicPlan;
    const parsed = JSON.parse(jsonMatch[0]);

    // KUNCI KETAT: LLM tidak boleh menaikkan edit kecil menjadi rebuild 'scratch'!
    const isScratch = isFullRedesign;
    const scratchRecipe = isScratch
      ? (heuristicPlan.scratchRecipe || buildFreeformDesignRecipe(cleanPrompt, context.schoolProfile))
      : null;

    if (scratchRecipe && parsed.selectedTemplateId && CERTIFICATE_TEMPLATES.some(t => t.id === parsed.selectedTemplateId)) {
      scratchRecipe.baseTemplateId = parsed.selectedTemplateId;
    }

    // Validasi customTextAdds LLM: cegah teks instruksi / duplikat Tahun Pelajaran melayang di TTD!
    const safeCustomTextAdds = [];
    if (Array.isArray(parsed.customTextAdds)) {
      for (const ct of parsed.customTextAdds.slice(0, 3)) {
        const txt = String(ct?.text || '').trim();
        if (!txt || txt.length > 90) continue;
        if (PROSE_OR_SPEC_KEYWORD_RE.test(txt) && !/tahun\s+pelajaran|kompetensi/i.test(txt)) continue;
        if (isScratch && /tahun\s+pelajaran/i.test(txt) && (heuristicPlan.batchData?.mapping?.extraCol || scratchRecipe?.academicYear)) {
          continue; // Sudah ditampilkan rapi di ctext_class_meta!
        }
        safeCustomTextAdds.push(ct);
      }
    }

    // Saat scratch yang sudah memiliki bespokeSvgs simetris, jangan biarkan SVG acak melayang dari LLM mengotori sisi kiri
    const customSvgAdds = [];
    if (!scratchRecipe?.bespokeSvgs?.length && Array.isArray(parsed.customSvgAdds)) {
      for (const s of parsed.customSvgAdds.slice(0, 3)) {
        const src = sanitizeAndEncodeAiSvg(s?.svg || '');
        if (!src) continue;
        customSvgAdds.push({
          label: String(s.label || 'Grafis SVG Kustom AI').slice(0, 40),
          src,
          xPct: Number(s.xPct) || 50,
          yPct: Number(s.yPct) || 50,
          wPx: Math.max(60, Math.min(820, Number(s.wPx) || 260)),
          hPx: Math.max(60, Math.min(820, Number(s.hPx) || 260)),
          rotationDeg: Number(s.rotationDeg) || 0,
          behindText: Boolean(s.behindText),
          opacity: Number.isFinite(Number(s.opacity)) ? Math.max(0.05, Math.min(1, Number(s.opacity))) : 1
        });
      }
    }

    const customShapeAdds = [];
    if (!isScratch && Array.isArray(parsed.customShapeAdds)) {
      for (const sh of parsed.customShapeAdds.slice(0, 6)) {
        if (!sh || typeof sh !== 'object') continue;
        customShapeAdds.push({
          kind: sh.kind || 'rect',
          label: String(sh.label || 'Bentuk Kustom AI').slice(0, 36),
          xPct: Math.max(2, Math.min(98, Number(sh.xPct) || 50)),
          yPct: Math.max(2, Math.min(98, Number(sh.yPct) || 50)),
          wPx: Math.max(12, Math.min(1650, Number(sh.wPx) || 180)),
          hPx: Math.max(2, Math.min(1180, Number(sh.hPx) || 16)),
          fillColor: sh.fillColor || 'transparent',
          strokeColor: sh.strokeColor || sh.fillColor || '#ea580c',
          color: sh.strokeColor || sh.fillColor || '#ea580c',
          strokeWidth: Number.isFinite(Number(sh.strokeWidth)) ? Number(sh.strokeWidth) : 2,
          strokeStyle: ['solid', 'dashed', 'dotted'].includes(sh.strokeStyle) ? sh.strokeStyle : 'solid',
          borderRadius: Number(sh.borderRadius) || 0,
          opacity: Number.isFinite(Number(sh.opacity)) ? Math.max(0.05, Math.min(1, Number(sh.opacity))) : 0.9,
          rotationDeg: Number(sh.rotationDeg) || 0,
          behindText: Boolean(sh.behindText)
        });
      }
    }

    // Pagar integritas: lindungi pejabat asli, kutipan brief, warna brief & efek Gold Metallic
    const mergedPatch = parsed.configPatch && typeof parsed.configPatch === 'object' ? { ...parsed.configPatch } : (heuristicPlan.configPatch ? { ...heuristicPlan.configPatch } : null);
    if (mergedPatch) {
      if (!briefSpecs.explicitSigner) {
        delete mergedPatch.signerName;
        delete mergedPatch.signerNip;
        delete mergedPatch.signerTitle;
      }
      if (!briefSpecs.explicitDate) {
        delete mergedPatch.eventDatePlace;
      }
      // Jangan biarkan teks instruksi bocor ke bodyText/title/subtitle/nomor
      if (mergedPatch.bodyText && /\b(konsep\s+warna|detail\s+background|ketentuan\s+bingkai|prioritas\s+utama)\b/i.test(mergedPatch.bodyText)) {
        delete mergedPatch.bodyText;
      }
      if (briefSpecs.explicitBody) mergedPatch.bodyText = briefSpecs.explicitBody;
      if (briefSpecs.explicitTitle) mergedPatch.title = briefSpecs.explicitTitle.toUpperCase();
      if (briefSpecs.explicitSubtitle) mergedPatch.subtitle = briefSpecs.explicitSubtitle.toUpperCase();
      if (briefSpecs.schoolName) mergedPatch.schoolNameText = briefSpecs.schoolName;
      if (isScratch) {
        delete mergedPatch.framePresetId;
        delete mergedPatch.bgPresetId;
        delete mergedPatch.nomorSertifikat;
        if (briefSpecs.primaryColor) mergedPatch.accentColor = briefSpecs.primaryColor.hex;
        if (briefSpecs.secondaryAccentColor) mergedPatch.secondaryColor = briefSpecs.secondaryAccentColor.hex;
        if (briefSpecs.baseColor?.hex === '#ffffff') {
          mergedPatch.bgColor1 = '#ffffff';
          mergedPatch.bgColor2 = '#ffffff';
        }
        if (mergedPatch.preRoleText && /diberikan\s+(dengan\s+hormat\s+)?kepada/i.test(mergedPatch.preRoleText)) {
          delete mergedPatch.preRoleText;
        }
      }
    }

    // Filter elementOps saat scratch: izinkan visible/align/color/textEffect tapi jangan biarkan yPct acak merusak hierarki!
    const safeElementOps = (Array.isArray(parsed.elementOps) && parsed.elementOps.length > 0 ? parsed.elementOps : heuristicPlan.elementOps)
      .map(op => {
        if (!isScratch) return op;
        const cleanOp = { ...op };
        delete cleanOp.yPct;
        delete cleanOp.dyPct;
        if (briefSpecs.wantsGoldMetallicName && cleanOp.id === 'recipientName') {
          cleanOp.textEffect = 'gold-foil';
        }
        return cleanOp;
      });

    const mode = isScratch
      ? (heuristicPlan.batchData?.detected ? 'mixed' : 'scratch')
      : (heuristicPlan.batchData?.detected ? 'mixed' : (parsed.mode === 'chat' ? 'chat' : 'edit'));

    let reply = String(parsed.reply || heuristicPlan.reply || 'Perubahan berhasil diterapkan pada kanvas.').trim();
    if (heuristicPlan.batchData?.detected && !/peserta|siswa|halaman|massal|mail\s*merge/i.test(reply)) {
      reply += ` Tersedia **${heuristicPlan.batchData.count} halaman sertifikat individual** — klik **Lihat Semua ${heuristicPlan.batchData.count} Halaman** atau ekspor PDF/ZIP langsung.`;
    }

    const rawPlan = {
      mode,
      source: 'llm',
      presetName: isScratch ? String(parsed.presetName || scratchRecipe?.customPresetName || '').trim() : '',
      designRationale: isScratch ? String(parsed.designRationale || '').trim() : '',
      reply,
      scratchRecipe,
      recommendedTemplates: isScratch
        ? (scratchRecipe?.recommendedTemplates || candidateTemplates.slice(0, 3).map(t => ({
          id: t.id, name: t.name, category: t.category, badge: t.badge || t.category
        })))
        : [],
      needsVisualReview: Boolean(isScratch || heuristicPlan.needsVisualReview),
      configPatch: mergedPatch,
      elementOps: safeElementOps,
      assetAdds: heuristicPlan.assetAdds || [],
      assetRemovals: heuristicPlan.assetRemovals || [],
      customTextAdds: safeCustomTextAdds.length > 0 ? safeCustomTextAdds : heuristicPlan.customTextAdds,
      customShapeAdds,
      customSvgAdds,
      backPagePatch: parsed.backPagePatch || heuristicPlan.backPagePatch,
      batchData: heuristicPlan.batchData || null
    };

    if (isScratch) return rawPlan;

    // Pagar Fokus Bedah (Surgical Focus Mode): buang semua mutasi di luar instruksi pengguna!
    const sanitized = sanitizeSurgicalEditPlan(cleanPrompt, rawPlan, {
      selectedIds: context.selectedIds || [],
      allowScratch: false
    });

    const hasSanitizedMutation = Boolean(sanitized.configPatch)
      || sanitized.elementOps.length > 0
      || sanitized.assetAdds.length > 0
      || sanitized.assetRemovals.length > 0
      || sanitized.customTextAdds.length > 0
      || sanitized.customShapeAdds.length > 0
      || sanitized.customSvgAdds.length > 0
      || Boolean(sanitized.backPagePatch)
      || Boolean(sanitized.batchData?.detected);

    // Jika respons LLM terlalu melebar sehingga habis tersaring, pakai hasil bedah lokal yang presisi!
    if (!hasSanitizedMutation && heuristicPlan.mode !== 'chat') {
      const localSanitized = sanitizeSurgicalEditPlan(cleanPrompt, heuristicPlan, {
        selectedIds: context.selectedIds || [],
        allowScratch: false
      });
      return { ...localSanitized, source: 'llm' };
    }

    return sanitized;
  } catch {
    return isFullRedesign
      ? heuristicPlan
      : sanitizeSurgicalEditPlan(cleanPrompt, heuristicPlan, { selectedIds: context.selectedIds || [], allowScratch: false });
  }
}

export async function runArtDirectorVisualReview({
  config,
  hitBoxes = [],
  renderedSnapshotBase64 = '',
  originalPrompt = '',
  preferredApiId = '',
  preferOffline = false
} = {}) {
  const docW = config?.orientation === 'portrait' ? 1240 : 1754;
  const docH = config?.orientation === 'portrait' ? 1754 : 1240;
  const pixelAudit = inspectRenderedHitBoxes(hitBoxes, docW, docH, config);

  if (preferOffline || !renderedSnapshotBase64) {
    return {
      inspectedWithVision: false,
      score: pixelAudit.score,
      critique: pixelAudit.collisions.length === 0
        ? 'Audit geometris: seluruh elemen bersih, kontras terbaca, dan bebas tumpang tindih.'
        : `Terdeteksi ${pixelAudit.collisions.length} potensi tabrakan dan telah diselaraskan otomatis.`,
      needsRefinement: pixelAudit.collisions.length > 0 || pixelAudit.overflows.length > 0,
      elementOps: [],
      configPatch: null
    };
  }

  try {
    const scene = describeCanvasScene(config, hitBoxes);
    const systemPrompt = `Kamu adalah **Senior Art Director Critic** yang melihat GAMBAR HASIL RENDER sertifikat nyata.
Nilai secara jujur: apakah bebas tabrakan teks, warna harmonis sesuai brief, nama & peringkat menonjol, dan bersih seperti sertifikat resmi?
Jika skor >= 90 dan tidak ada tabrakan, set "needsRefinement": false.
Kembalikan HANYA 1 JSON valid:
{
  "score": 93,
  "critique": "1 kalimat ringkas penilaian visual dari gambar nyata yang kamu lihat.",
  "needsRefinement": false,
  "configPatch": null,
  "elementOps": []
}`;

    const prompt = `Brief pengguna: "${String(originalPrompt || '').slice(0, 500)}"\nHasil audit bounding-box piksel: ${JSON.stringify(pixelAudit)}\nRingkasan elemen: ${JSON.stringify(scene.visibleElements)}`;

    const raw = await callAiApi({
      prompt,
      systemPrompt,
      preferredApiId: preferredApiId || undefined,
      attachments: [{ base64Data: renderedSnapshotBase64, mimeType: 'image/jpeg' }],
      preferGeminiForMultimodal: true,
      maxOutputTokens: 800,
      timeoutMs: 18000
    });

    const cleaned = cleanJsonOutput(raw);
    const jsonMatch = cleaned.match(/\{[\s\S]*\}/);
    if (!jsonMatch) {
      return { inspectedWithVision: false, score: pixelAudit.score, critique: '', needsRefinement: false, elementOps: [], configPatch: null };
    }
    const parsed = JSON.parse(jsonMatch[0]);
    return {
      inspectedWithVision: true,
      score: Math.max(50, Math.min(100, Number(parsed.score) || pixelAudit.score)),
      critique: String(parsed.critique || '').trim(),
      needsRefinement: Boolean(parsed.needsRefinement),
      elementOps: Array.isArray(parsed.elementOps) ? parsed.elementOps : [],
      configPatch: parsed.configPatch && typeof parsed.configPatch === 'object' ? parsed.configPatch : null
    };
  } catch {
    return {
      inspectedWithVision: false,
      score: pixelAudit.score,
      critique: '',
      needsRefinement: pixelAudit.collisions.length > 0,
      elementOps: [],
      configPatch: null
    };
  }
}

// ============================================================================
// 11. ATOMIC PLAN APPLIER + PROFIL SEKOLAH ASLI + SELF-AUDIT ENGINE
// ============================================================================

function computeAssetPlacement(slot = 'side-accent', existingCount = 0) {
  if (slot === 'medal-badge') return { xPct: 19.5, yPct: 81.2, wPx: 132, hPx: 132 };
  if (slot === 'top-ornament') return { xPct: 50, yPct: 13.5, wPx: 118, hPx: 118 };
  if (slot === 'ribbon') return { xPct: 50, yPct: 64, wPx: 300, hPx: 88 };
  if (slot === 'divider') return { xPct: 50, yPct: 51, wPx: 400, hPx: 40 };
  if (slot === 'seal') return { xPct: 19, yPct: 82, wPx: 130, hPx: 130 };
  if (slot === 'bottom-accent') return { xPct: 50, yPct: 89, wPx: 460, hPx: 84 };
  if (slot === 'corner-pair') {
    const alt = existingCount % 2 === 1;
    return alt
      ? { xPct: 86, yPct: 18, wPx: 150, hPx: 150, flipX: true }
      : { xPct: 14, yPct: 18, wPx: 150, hPx: 150 };
  }
  return existingCount % 2 === 0
    ? { xPct: 18.5, yPct: 81.5, wPx: 132, hPx: 132 }
    : { xPct: 81.5, yPct: 81.5, wPx: 132, hPx: 132 };
}

export function applyCertificateAiPlan(currentConfig = {}, plan = {}, schoolProfile = DEFAULT_SCHOOL_PROFILE) {
  let next = JSON.parse(JSON.stringify(currentConfig || {}));
  const changesSummary = [];
  let focusElementId = '';

  // 1. Mode SCRATCH / PRESET CIPTAAN AI / AUTO-TEMPLATE TERBAIK
  if (plan.scratchRecipe) {
    const r = plan.scratchRecipe;
    const baseTpl = getCertificateTemplateById(r.baseTemplateId);
    next = buildConfigFromTemplate(next, baseTpl, { applySampleCopy: false });
    next.paperSize = r.paperSize || 'A4';
    next.orientation = r.orientation || 'landscape';
    if (r.schoolName) next.schoolNameText = r.schoolName;
    if (r.detectedUnitId) next.unitId = r.detectedUnitId;

    // Pulihkan penandatangan & kota ASLI dari profil sekolah (bersihkan sisa halusinasi lama jika ada!)
    const realCity = schoolProfile?.city || 'Garut';
    const todayStr = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
    next.signerName = r.explicitSigner || schoolProfile?.principalName || next.signerName || '';
    next.signerTitle = schoolProfile?.principalTitle || 'Kepala Sekolah';
    next.signerNip = r.explicitSigner ? '' : (schoolProfile?.principalNip || '');
    next.eventDatePlace = r.explicitDate || `${realCity}, ${todayStr}`;

    next.accentColor = r.accentColor;
    next.secondaryColor = r.secondaryColor;
    next.textColor = r.textColor;
    next.title = r.title;
    next.subtitle = r.subtitle;
    next.preRoleText = r.preRoleText;
    next.roleBadge = r.roleBadge;
    next.bodyText = r.bodyText;
    next.rolePillStyle = Boolean(r.rolePillStyle);
    next.customImages = [];
    next.customTexts = [];
    next.customShapes = Array.isArray(r.customShapes) ? JSON.parse(JSON.stringify(r.customShapes)) : [];
    next.customPaths = [];

    if (r.useMatchedTemplateDesign) {
      changesSummary.push(`Template terbaik: ${baseTpl.name}`);
      if (r.bgOverride) Object.assign(next, r.bgOverride);
      if (r.bgPatternColor) next.bgPatternColor = r.bgPatternColor;
      if (r.bgPatternOpacity) next.bgPatternOpacity = r.bgPatternOpacity;
    } else {
      next.frameBlueprint = null;
      if (r.bgOverride) {
        Object.assign(next, r.bgOverride);
        next.bgPattern = r.bgPattern || 'paper-grain';
        next.bgPatternColor = r.bgPatternColor || r.accentColor;
        next.bgPatternOpacity = r.bgPatternOpacity ?? 0.065;
      } else if (r.bgPreset) {
        next.bgMode = r.bgPreset.bgMode || 'radial';
        next.bgColor1 = r.bgPreset.bgColor1 || '#ffffff';
        next.bgColor2 = r.bgPreset.bgColor2 || '#f8fafc';
        next.bgColor3 = r.bgPreset.bgColor3 || '#f1f5f9';
        next.bgAngle = r.bgPreset.bgAngle ?? 135;
        next.bgLightGlow = r.bgPreset.bgLightGlow ?? 24;
        next.bgLightColor = r.bgPreset.bgLightColor || '#ffffff';
        next.bgShimmer = r.bgPreset.bgShimmer ?? 18;
        next.bgVignette = r.bgPreset.bgVignette ?? 12;
        next.bgPattern = r.bgPattern || r.bgPreset.bgPattern || 'guilloche';
      }

      if (r.frameStyleOverride) {
        next.frameStyle = r.frameStyleOverride;
        next.frameFinish = 'gradient';
        next.frameTexture = r.isClassicAward ? 'engraved' : 'double-fillet';
        next.frameWidth = r.frameWidthOverride || 10;
        next.frameInset = r.isClassicAward ? 34 : 30;
        next.frameRadius = r.isClassicAward ? 2 : 8;
        next.frameGlow = r.isClassicAward ? 14 : 4;
        next.frameSheen = r.isClassicAward ? 32 : 10;
        next.frameShadow = r.isClassicAward ? 24 : 6;
        next.frameOrnaments = Boolean(r.isClassicAward);
        next.frameColor3 = r.secondaryColor;
      } else if (r.framePreset) {
        next.frameStyle = r.framePreset.frameStyle || 'classic-double';
        next.frameFinish = r.framePreset.frameFinish || 'gradient';
        next.frameTexture = r.framePreset.frameTexture || 'none';
        next.frameWidth = r.framePreset.frameWidth ?? 16;
        next.frameInset = r.framePreset.frameInset ?? 36;
        next.frameRadius = r.framePreset.frameRadius ?? 4;
        next.frameGlow = r.framePreset.frameGlow ?? 18;
        next.frameSheen = r.framePreset.frameSheen ?? 24;
        next.frameShadow = r.framePreset.frameShadow ?? 20;
        next.frameColor3 = r.framePreset.frameColor3 || r.secondaryColor;
      }
      changesSummary.push(`Preset AI Kustom: ${plan.presetName || r.customPresetName}`);
    }

    if (Array.isArray(r.bespokeSvgs) && r.bespokeSvgs.length > 0) {
      for (const svgItem of r.bespokeSvgs) {
        if (!svgItem?.src) continue;
        next.customImages.push(createCertificateImageElement(svgItem.src, {
          label: svgItem.label,
          xPct: svgItem.xPct,
          yPct: svgItem.yPct,
          wPx: svgItem.wPx,
          hPx: svgItem.hPx,
          rotationDeg: svgItem.rotationDeg || 0,
          flipX: Boolean(svgItem.flipX),
          flipY: Boolean(svgItem.flipY),
          opacity: svgItem.opacity ?? 1,
          behindText: Boolean(svgItem.behindText),
          rankDynamicMedal: Boolean(svgItem.rankDynamicMedal),
          medalRibbonPrimary: svgItem.medalRibbonPrimary || '',
          medalRibbonSecondary: svgItem.medalRibbonSecondary || ''
        }));
      }
      changesSummary.push(`${r.bespokeSvgs.length} grafis SVG kustom serasi warna`);
    }

    next.elements = createDefaultCertificateElements(baseTpl);
    const isAsym = Boolean(r.wantsAsymmetric);
    const alignMode = isAsym ? 'left' : 'center';
    const baseX = isAsym ? 16 : 50;
    const hasTopLogo = Boolean(r.wantsTopLogo) && !isAsym;

    if (hasTopLogo && next.elements.logoLeft && next.elements.logoRight) {
      next.elements.logoLeft.xPct = 50;
      next.elements.logoLeft.yPct = 12.6;
      next.elements.logoLeft.sizePx = 76;
      next.elements.logoLeft.visible = true;
      next.elements.logoRight.visible = false;
    } else if (isAsym && next.elements.logoLeft && next.elements.logoRight) {
      next.elements.logoLeft.xPct = 86;
      next.elements.logoLeft.yPct = 15;
      next.elements.logoLeft.sizePx = 88;
      next.elements.logoRight.visible = false;
    }

    if (next.elements.headerFoundation) {
      next.elements.headerFoundation.xPct = baseX;
      next.elements.headerFoundation.align = alignMode;
      next.elements.headerFoundation.yPct = hasTopLogo ? 18.6 : 13.8;
      next.elements.headerFoundation.fontSize = 13;
      next.elements.headerFoundation.color = r.isDarkLuxury ? '#cbd5e1' : '#64748b';
      if (r.hideYayasan) next.elements.headerFoundation.visible = false;
    }
    if (next.elements.headerSchool) {
      next.elements.headerSchool.xPct = baseX;
      next.elements.headerSchool.align = alignMode;
      next.elements.headerSchool.yPct = hasTopLogo ? 21.4 : 16.6;
      next.elements.headerSchool.fontSize = 24;
      next.elements.headerSchool.color = r.isDarkLuxury ? '#ffffff' : r.accentColor;
      next.elements.headerSchool.fontFamily = r.titleFont;
    }
    if (next.elements.headerAddress) {
      next.elements.headerAddress.xPct = baseX;
      next.elements.headerAddress.align = alignMode;
      next.elements.headerAddress.yPct = hasTopLogo ? 24.0 : 19.2;
      next.elements.headerAddress.fontSize = 13;
      next.elements.headerAddress.color = r.isDarkLuxury ? '#94a3b8' : '#64748b';
    }
    if (next.elements.title) {
      next.elements.title.xPct = baseX;
      next.elements.title.align = alignMode;
      next.elements.title.yPct = hasTopLogo ? 30.8 : 28.8;
      next.elements.title.fontFamily = r.titleFont;
      next.elements.title.color = r.isDarkLuxury ? '#f5d76e' : r.accentColor;
      next.elements.title.textEffect = r.titleEffect || 'none';
      next.elements.title.fontSize = r.isWhiteModern ? 48 : 54;
      next.elements.title.letterSpacing = r.isWhiteModern ? 3 : 1;
    }
    if (next.elements.subtitle) {
      next.elements.subtitle.xPct = baseX;
      next.elements.subtitle.align = alignMode;
      next.elements.subtitle.yPct = hasTopLogo ? 35.8 : 34.4;
      next.elements.subtitle.fontSize = r.isWhiteModern ? 18 : 22;
      next.elements.subtitle.fontFamily = r.isWhiteModern ? "'Montserrat', sans-serif" : (next.elements.subtitle.fontFamily || "'Cormorant Garamond', serif");
      next.elements.subtitle.bold = Boolean(r.isWhiteModern);
      next.elements.subtitle.italic = !r.isWhiteModern;
      next.elements.subtitle.letterSpacing = r.isWhiteModern ? 2.5 : 0;
      next.elements.subtitle.color = r.isDarkLuxury ? '#f5d76e' : r.secondaryColor;
    }
    if (next.elements.nomor) {
      next.elements.nomor.xPct = baseX;
      next.elements.nomor.align = alignMode;
      next.elements.nomor.yPct = hasTopLogo ? 41.2 : 39.2;
      next.elements.nomor.fontSize = 13.5;
      next.elements.nomor.color = r.isDarkLuxury ? '#cbd5e1' : '#64748b';
      if (r.hideNomor) next.elements.nomor.visible = false;
    }

    if (r.givenToCaption) {
      next.customTexts.push({
        id: 'ctext_given_to',
        label: 'Pengantar Nama',
        text: r.givenToCaption,
        xPct: baseX,
        yPct: 45.4,
        fontSize: 17,
        fontFamily: "'Cormorant Garamond', Georgia, serif",
        color: r.isDarkLuxury ? '#cbd5e1' : '#475569',
        bold: false,
        italic: true,
        underline: false,
        align: alignMode,
        visible: true,
        locked: false
      });
    }

    if (next.elements.recipientName) {
      next.elements.recipientName.xPct = baseX;
      next.elements.recipientName.align = alignMode;
      next.elements.recipientName.yPct = 51.0;
      next.elements.recipientName.fontFamily = r.nameFont;
      next.elements.recipientName.color = r.wantsGoldMetallicName ? '#b8860b' : (r.isDarkLuxury ? '#ffffff' : '#0f172a');
      next.elements.recipientName.textEffect = r.nameEffect || 'none';
      next.elements.recipientName.bold = Boolean(r.wantsGoldMetallicName || r.wantsFormalReadableFont || r.isWhiteModern);
      next.elements.recipientName.fontSize = r.wantsGoldMetallicName ? 58 : (r.wantsFormalReadableFont ? 54 : 68);
      if (r.wantsGoldMetallicName) changesSummary.push('Nama Juara: Efek Gold Metallic');
    }

    if (plan.batchData?.mapping?.extraCol || r.academicYear) {
      const tagExpr = plan.batchData?.mapping?.extraCol ? '{{kelas}}' : r.academicYear;
      next.customTexts.push({
        id: 'ctext_class_meta',
        label: 'Kelas & Tahun Pelajaran',
        text: tagExpr,
        xPct: baseX,
        yPct: 55.6,
        fontSize: 15,
        fontFamily: "'Montserrat', sans-serif",
        color: r.isDarkLuxury ? '#e2e8f0' : r.secondaryColor,
        bold: true,
        italic: false,
        underline: false,
        letterSpacing: 1.2,
        align: alignMode,
        visible: true,
        locked: false
      });
    }

    if (next.elements.preRole) {
      next.elements.preRole.xPct = baseX;
      next.elements.preRole.align = alignMode;
      next.elements.preRole.yPct = 59.0;
      next.elements.preRole.fontSize = 15;
      next.elements.preRole.fontFamily = "'Montserrat', sans-serif";
      next.elements.preRole.color = r.isDarkLuxury ? '#cbd5e1' : '#475569';
    }
    if (next.elements.roleBadge) {
      next.elements.roleBadge.xPct = isAsym ? 28 : 50;
      next.elements.roleBadge.align = 'center';
      next.elements.roleBadge.yPct = 64.4;
      next.elements.roleBadge.fontSize = r.wantsBigRank ? 44 : 36;
      next.elements.roleBadge.bold = true;
      next.elements.roleBadge.fontFamily = "'Montserrat', sans-serif";
      next.elements.roleBadge.color = r.isDarkLuxury ? '#f5d76e' : r.accentColor;
    }
    if (next.elements.bodyText) {
      next.elements.bodyText.xPct = baseX;
      next.elements.bodyText.align = alignMode;
      next.elements.bodyText.yPct = 72.4;
      next.elements.bodyText.fontSize = 16.5;
      next.elements.bodyText.maxWidthPct = isAsym ? 72 : 66;
      next.elements.bodyText.fontFamily = r.isWhiteModern ? "'Montserrat', sans-serif" : next.elements.bodyText.fontFamily;
      next.elements.bodyText.color = r.textColor;
    }

    const sigX = 72;
    if (next.elements.sigDate) { next.elements.sigDate.xPct = sigX; next.elements.sigDate.yPct = 79.2; next.elements.sigDate.fontSize = 14.5; next.elements.sigDate.color = r.textColor; }
    if (next.elements.sigTitle) { next.elements.sigTitle.xPct = sigX; next.elements.sigTitle.yPct = 81.4; next.elements.sigTitle.fontSize = 14.5; next.elements.sigTitle.color = r.textColor; }
    if (next.elements.sigImage) { next.elements.sigImage.xPct = sigX; next.elements.sigImage.yPct = 84.6; next.elements.sigImage.sizePx = 132; }
    if (next.elements.sigName) { next.elements.sigName.xPct = sigX; next.elements.sigName.yPct = 87.6; next.elements.sigName.fontSize = 16; next.elements.sigName.color = r.textColor; }
    if (next.elements.sigNip) { next.elements.sigNip.xPct = sigX; next.elements.sigNip.yPct = 89.6; next.elements.sigNip.fontSize = 12.5; next.elements.sigNip.color = r.isDarkLuxury ? '#cbd5e1' : '#64748b'; }

    focusElementId = 'recipientName';
  }

  // 2. Terapkan configPatch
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
        next.bgMode = bp.bgMode;
        next.bgColor1 = bp.bgColor1;
        next.bgColor2 = bp.bgColor2;
        next.bgColor3 = bp.bgColor3;
        next.bgAngle = bp.bgAngle ?? 135;
        next.bgLightGlow = bp.bgLightGlow ?? 24;
        next.bgLightColor = bp.bgLightColor || '#ffffff';
        next.bgShimmer = bp.bgShimmer ?? 18;
        next.bgVignette = bp.bgVignette ?? 14;
        if (bp.bgPattern) next.bgPattern = bp.bgPattern;
        changesSummary.push(`Latar: ${bp.label}`);
      }
    }

    if (patch.framePresetId) {
      const fp = CERTIFICATE_FRAME_PRESETS.find(p => p.id === patch.framePresetId);
      if (fp) {
        next.frameStyle = fp.frameStyle;
        next.frameFinish = fp.frameFinish;
        next.frameTexture = fp.frameTexture;
        next.accentColor = fp.accentColor;
        next.secondaryColor = fp.secondaryColor;
        next.frameColor3 = fp.frameColor3 || fp.secondaryColor;
        next.frameWidth = fp.frameWidth ?? 16;
        next.frameInset = fp.frameInset ?? 36;
        next.frameRadius = fp.frameRadius ?? 0;
        next.frameGlow = fp.frameGlow ?? 16;
        next.frameSheen = fp.frameSheen ?? 24;
        next.frameShadow = fp.frameShadow ?? 20;
        next.frameBlueprint = null;
        changesSummary.push(`Bingkai: ${fp.label}`);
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

    if (patch.textColor && next.elements) {
      const darkMode = /^#(f|e|d|c|b)/i.test(patch.textColor);
      for (const tid of ['headerFoundation', 'headerSchool', 'headerAddress', 'nomor', 'subtitle', 'preRole', 'bodyText', 'sigDate', 'sigTitle', 'sigName', 'sigNip']) {
        if (next.elements[tid]) next.elements[tid].color = patch.textColor;
      }
      if (darkMode) {
        if (next.elements.recipientName) next.elements.recipientName.color = '#ffffff';
        if (next.elements.title) next.elements.title.color = patch.accentColor || '#f5d76e';
      }
    }
  }

  // 3. Terapkan elementOps
  const validEffectIds = new Set(CERTIFICATE_TEXT_EFFECTS.map(e => e.id));
  if (Array.isArray(plan.elementOps)) {
    for (const op of plan.elementOps) {
      if (!op || !op.id) continue;
      const resolvedId = op.id === 'preRoleText' ? 'preRole' : op.id;
      const ref = getObjectRef(next, resolvedId);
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
      if (typeof op.letterSpacing === 'number' && Number.isFinite(op.letterSpacing)) ref.letterSpacing = op.letterSpacing;
      if (typeof op.maxWidthPct === 'number' && Number.isFinite(op.maxWidthPct)) ref.maxWidthPct = op.maxWidthPct;
      if (op.align && ['left', 'center', 'right'].includes(op.align)) ref.align = op.align;
      if (op.textEffect && validEffectIds.has(op.textEffect)) ref.textEffect = op.textEffect;
      if (typeof op.visible === 'boolean') ref.visible = op.visible;
      if (typeof op.text === 'string' && op.text.trim() && ref.text !== undefined) ref.text = op.text.trim();
      if (!focusElementId) focusElementId = resolvedId;
    }
    if (plan.elementOps.length > 0) {
      changesSummary.push(`Menyesuaikan ${plan.elementOps.length} komponen kanvas`);
    }
  }

  // 4. Hapus aset dekoratif bila diminta
  if (Array.isArray(plan.assetRemovals) && plan.assetRemovals.includes('all-decorative')) {
    next.customImages = [];
    changesSummary.push('Ornamen dekoratif dibersihkan');
  }

  // 5. Tambahkan customShapeAdds
  if (Array.isArray(plan.customShapeAdds) && plan.customShapeAdds.length > 0) {
    if (!Array.isArray(next.customShapes)) next.customShapes = [];
    for (const sh of plan.customShapeAdds) {
      next.customShapes.push(createShapeObject(sh.kind || 'rect', sh));
    }
    changesSummary.push(`${plan.customShapeAdds.length} bentuk vektor kustom AI`);
  }

  // 6. Tambahkan customSvgAdds
  if (Array.isArray(plan.customSvgAdds) && plan.customSvgAdds.length > 0) {
    if (!Array.isArray(next.customImages)) next.customImages = [];
    for (const svgItem of plan.customSvgAdds) {
      if (!svgItem?.src) continue;
      next.customImages.push(createCertificateImageElement(svgItem.src, {
        label: svgItem.label || 'Grafis SVG AI',
        xPct: svgItem.xPct,
        yPct: svgItem.yPct,
        wPx: svgItem.wPx,
        hPx: svgItem.hPx,
        rotationDeg: svgItem.rotationDeg || 0,
        opacity: svgItem.opacity ?? 1,
        behindText: Boolean(svgItem.behindText)
      }));
    }
    changesSummary.push(`${plan.customSvgAdds.length} grafis SVG kustom AI`);
  }

  // 7. Tambahkan aset SVG katalog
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

  // 8. Tambahkan blok teks bebas
  if (Array.isArray(plan.customTextAdds) && plan.customTextAdds.length > 0) {
    if (!Array.isArray(next.customTexts)) next.customTexts = [];
    for (const ct of plan.customTextAdds) {
      if (!ct?.text) continue;
      const id = `ctext_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 5)}`;
      next.customTexts.push({
        id,
        label: String(ct.label || ct.text).slice(0, 26),
        text: String(ct.text),
        xPct: Number(ct.xPct) || 50,
        yPct: Number(ct.yPct) || 85,
        fontSize: Number(ct.fontSize) || 20,
        fontFamily: ct.fontFamily || "'Montserrat', sans-serif",
        color: ct.color || next.textColor || '#1f2937',
        bold: Boolean(ct.bold),
        italic: Boolean(ct.italic),
        underline: false,
        letterSpacing: Number(ct.letterSpacing) || 0,
        align: ['left', 'center', 'right'].includes(ct.align) ? ct.align : 'center',
        visible: true,
        locked: false
      });
      focusElementId = id;
      changesSummary.push(`Teks bebas: "${String(ct.text).slice(0, 24)}"`);
    }
  }

  // 9. Halaman Belakang (Transkrip)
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

  // 10. Sinkronkan peserta pertama Mail Merge ke pratinjau
  if (plan.batchData?.detected && plan.batchData.rows.length > 0) {
    const first = plan.batchData.rows[0];
    const nameCol = plan.batchData.mapping?.nameCol;
    const roleCol = plan.batchData.mapping?.roleCol;
    if (nameCol && first[nameCol]) next.recipientName = first[nameCol];
    if (roleCol && first[roleCol]) next.roleBadge = first[roleCol];
    changesSummary.push(`Mail Merge siap: ${plan.batchData.count} halaman`);
  }

  // 11. Self-Audit & Anti-Tumpang Tindih
  const audit = plan.scratchRecipe ? auditAndFixCertificateLayout(next) : { fixedCollisions: 0, auditNotes: [] };
  if (audit.auditNotes.length > 0) {
    changesSummary.push(...audit.auditNotes);
  }

  ensureLayerOrder(next);

  return {
    nextConfig: next,
    changesSummary,
    auditNotes: audit.auditNotes,
    presetName: plan.presetName || plan.scratchRecipe?.customPresetName || '',
    designRationale: plan.designRationale || '',
    batchData: plan.batchData?.detected ? plan.batchData : null,
    recommendedTemplates: Array.isArray(plan.recommendedTemplates) ? plan.recommendedTemplates : [],
    focusElementId
  };
}

export const AI_COPILOT_QUICK_PROMPTS = Object.freeze([
  {
    id: 'scratch-maroon-award',
    label: 'Premium Award Marun-Oranye + Emas Metallic (9 Siswa)',
    prompt: 'Lakukan desain ulang sertifikat penghargaan peringkat akademik siswa SMK IT AL-HAWARI dengan konsep PREMIUM SCHOOL AWARD CERTIFICATE.\n\n### 1. KONSEP WARNA UTAMA\n- MERAH MARUN: sebagai warna dasar ornamen, aksen sudut, dan elemen dekoratif.\n- ORANYE: sebagai warna transisi, garis pemisah, serta aksen geometris.\n- PUTIH: sebagai warna dasar utama bidang sertifikat.\n\n### 3. BINGKAI SERTIFIKAT\nBingkai berlapis double atau triple border merah marun, oranye, putih dengan ornamen sudut simetris dan aksen sisi kiri dan kanan.\n\n### 4. TIPOGRAFI DAN NAMA JUARA\nNama siswa menggunakan efek GOLD METALLIC dengan tipografi serif elegan yang mudah dibaca.\nJudul:\nSERTIFIKAT PENGHARGAAN\nSubjudul:\nPRESTASI PERINGKAT AKADEMIK SISWA\n\n### 5. DESAIN PERINGKAT\n- PERINGKAT 1: simbol medali emas.\n- PERINGKAT 2: simbol medali perak.\n- PERINGKAT 3: simbol medali perunggu.\n\n### 6. FORMAT SERTIFIKAT\n- Ukuran A4 Landscape.\n- Logo sekolah di bagian atas.\n- Tahun pelajaran 2026/2027.\n\n### 7. DATA CONTOH SISWA\nKelas X DPIB:\n1. Ahmad Rizky Pratama\n2. Siti Nur Aisyah\n3. Muhammad Fajar Ramadhan\n\nKelas X DKV:\n1. Nabila Putri Amelia\n2. Dimas Aditya Saputra\n3. Zahra Aulia Rahman\n\nKelas X ATPH:\n1. Rafi Alfarizi\n2. Intan Permatasari\n3. Bagas Setiawan'
  },
  {
    id: 'freeform-editorial',
    label: 'Preset Bebas AI: Editorial Asimetris Modern',
    prompt: 'Buat desain bebas tanpa preset bawaan bergaya editorial asimetris rata kiri dengan panel samping biru toska, tanpa yayasan, untuk Sertifikat Bootcamp UI/UX Design'
  },
  {
    id: 'best-template-auto',
    label: 'Cari Template Paling Bagus Otomatis',
    prompt: 'Pake template yang paling bagus untuk sertifikat lomba tahfidz nuansa hijau emas mewah'
  },
  {
    id: 'vision-critique',
    label: 'Lihat Kanvas & Sempurnakan Visualnya',
    prompt: 'Lihat kondisi kanvas sekarang, rapikan posisi dan buat tampilannya lebih mewah, bersih, dan seimbang'
  },
  {
    id: 'sample-batch',
    label: 'Paste Daftar Nama Massal (Tanpa Excel)',
    prompt: 'Buatkan massal untuk daftar peserta berikut:\n1. Ahmad Fauzi Ramadhan - Juara 1 - XI TKJ 1\n2. Siti Aisyah Putri - Juara 2 - X RPL 2\n3. Muhammad Rizki Pratama - Juara 3 - XII DKV 1\n4. Dewi Lestari - Peserta Terbaik - XI AKL 1\n5. Hendra Wijaya - Peserta Aktif - X TKJ 2'
  }
]);
