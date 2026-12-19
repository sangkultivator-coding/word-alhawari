/**
 * vectorPdfEngine.js - Mesin Generator PDF Vektor Murni (PDF 1.4 Spec-Compliant)
 *
 * Menghasilkan dokumen PDF vektor sejati langsung dari DocumentModel tanpa raster JPEG
 * dan tanpa bergantung pada dialog `window.print()` browser:
 * - Teks vektor asli (bisa diseleksi & dicari Ctrl+F, tajam di zoom 25%–800%).
 * - Garis tabel menggunakan PDF Vector Stroke sejati (`m l S`) setara Microsoft Word
 *   untuk 6 preset (`grid`, `sppd`, `box`, `horizontal`, `header-only`, `none`), gaya
 *   `solid`/`dashed`/`dotted`/`double`, tebal, warna kustom, shading sel, & border per-sel.
 * - Mendukung `colspan`/`rowspan`, `Repeat Header Row`, & `Keep-with-Next` blok TTD.
 * - Deduplikasi gambar XObject (Kop Surat, TTD transparan, QR unik) untuk efisiensi batch Mail Merge.
 * - Berjalan murni di Browser, Web Worker, maupun Node.js tanpa dependensi eksternal.
 */

import { DEFAULT_SCHOOL_PROFILE, normalizeSchoolProfileNaming } from '../letters/schoolProfile.js';
import { formatSignerNipLine, buildQrCaptionLines } from '../letters/verification.js';

function parseDataUrlImageBytes(dataUrl) {
  const s = String(dataUrl || '').trim();
  const m = s.match(/^data:image\/([a-z0-9+.-]+);base64,([A-Za-z0-9+/=\s]+)$/i);
  if (!m) return null;
  const rawMime = m[1].toLowerCase();
  const extension = rawMime === 'jpeg' ? 'jpg' : (rawMime === 'svg+xml' ? 'svg' : rawMime);
  const b64 = m[2].replace(/\s+/g, '');
  let bytes;
  if (typeof Buffer !== 'undefined') {
    bytes = new Uint8Array(Buffer.from(b64, 'base64'));
  } else {
    const bin = atob(b64);
    bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  }
  return { extension, bytes };
}

export const PDF_PAPER_PT = Object.freeze({
  a4: { w: 595.28, h: 841.89, mmW: 210, mmH: 297 },
  f4: { w: 609.45, h: 935.43, mmW: 215, mmH: 330 },
  letter: { w: 612.0, h: 792.0, mmW: 215.9, mmH: 279.4 },
  legal: { w: 612.0, h: 1008.0, mmW: 215.9, mmH: 355.6 }
});

const CM_TO_PT = 72 / 2.54; // 28.3464567 pt per cm
const PX_TO_PT = 0.75; // 96 CSS px = 72 pt
const TWIPS_TO_PT = 0.05; // 20 twips = 1 pt

export function cmToPt(cm) {
  const n = Number(cm);
  return Number.isFinite(n) ? n * CM_TO_PT : 0;
}

export function getPaperPtSize(paperSize = 'a4', orientation = 'portrait') {
  const key = String(paperSize || 'a4').toLowerCase();
  const base = PDF_PAPER_PT[key] || PDF_PAPER_PT.a4;
  const isLandscape = String(orientation || 'portrait').toLowerCase() === 'landscape';
  return {
    ptW: isLandscape ? base.h : base.w,
    ptH: isLandscape ? base.w : base.h,
    mmW: isLandscape ? base.mmH : base.mmW,
    mmH: isLandscape ? base.mmW : base.mmH
  };
}

// =========================================================================
// FONT METRICS (ADOBE AFM WIDTHS IN 1/1000 EM FOR ASCII 32..126)
// =========================================================================

// Times-Roman (ASCII 32..126)
const W_TIMES_R = [
  250, 333, 408, 500, 500, 833, 778, 333, 333, 333, 500, 564, 250, 333, 250, 278,
  500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 278, 278, 564, 564, 564, 444,
  921, 722, 667, 667, 722, 611, 556, 722, 722, 333, 389, 722, 611, 889, 722, 722,
  556, 722, 667, 556, 611, 722, 722, 944, 722, 722, 611, 333, 278, 333, 469, 500,
  333, 444, 500, 444, 500, 444, 333, 500, 500, 278, 278, 500, 278, 778, 500, 500,
  500, 500, 333, 389, 278, 500, 500, 722, 500, 500, 444, 480, 200, 480, 541
];

// Times-Bold (ASCII 32..126)
const W_TIMES_B = [
  250, 333, 555, 500, 500, 1000, 833, 333, 333, 333, 500, 570, 250, 333, 250, 278,
  500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 333, 333, 570, 570, 570, 500,
  930, 722, 667, 722, 722, 667, 611, 778, 778, 389, 500, 778, 667, 944, 722, 778,
  611, 778, 722, 556, 667, 722, 722, 1000, 722, 722, 667, 333, 278, 333, 581, 500,
  333, 500, 556, 444, 556, 444, 333, 500, 556, 278, 333, 556, 278, 833, 556, 500,
  556, 556, 444, 389, 333, 556, 500, 722, 500, 500, 444, 394, 220, 394, 520
];

// Times-Italic (ASCII 32..126)
const W_TIMES_I = [
  250, 333, 420, 500, 500, 833, 778, 333, 333, 333, 500, 675, 250, 333, 250, 278,
  500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 333, 333, 675, 675, 675, 500,
  920, 611, 611, 667, 722, 611, 611, 722, 722, 333, 444, 667, 556, 833, 667, 722,
  611, 722, 611, 500, 556, 722, 611, 833, 611, 556, 556, 389, 278, 389, 422, 500,
  333, 500, 500, 444, 500, 444, 278, 500, 500, 278, 278, 444, 278, 722, 500, 500,
  500, 500, 389, 389, 278, 500, 444, 667, 444, 444, 389, 400, 275, 400, 541
];

// Helvetica (ASCII 32..126)
const W_HELV_R = [
  278, 278, 355, 556, 556, 889, 667, 222, 333, 333, 389, 584, 278, 333, 278, 278,
  556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,
  1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778,
  667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,
  222, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556,
  556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584
];

// Helvetica-Bold (ASCII 32..126)
const W_HELV_B = [
  278, 333, 474, 556, 556, 889, 722, 278, 333, 333, 389, 584, 278, 333, 278, 278,
  556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 333, 333, 584, 584, 584, 611,
  975, 722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778,
  667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 333, 278, 333, 584, 556,
  278, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889, 611, 611,
  611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584
];

const STANDARD_FONTS = {
  F1: { baseFont: 'Times-Roman', widths: W_TIMES_R, fallback: 500 },
  F2: { baseFont: 'Times-Bold', widths: W_TIMES_B, fallback: 520 },
  F3: { baseFont: 'Times-Italic', widths: W_TIMES_I, fallback: 480 },
  F4: { baseFont: 'Times-BoldItalic', widths: W_TIMES_B, fallback: 520 },
  F5: { baseFont: 'Helvetica', widths: W_HELV_R, fallback: 556 },
  F6: { baseFont: 'Helvetica-Bold', widths: W_HELV_B, fallback: 580 },
  F7: { baseFont: 'Helvetica-Oblique', widths: W_HELV_R, fallback: 556 },
  F8: { baseFont: 'Helvetica-BoldOblique', widths: W_HELV_B, fallback: 580 },
  F9: { baseFont: 'Courier', widths: null, fallback: 600 },
  F10: { baseFont: 'Courier-Bold', widths: null, fallback: 600 }
};

function resolveFontKey(fontFamily = '', bold = false, italic = false) {
  const f = String(fontFamily || '').toLowerCase();
  if (/courier|mono|consolas/i.test(f)) {
    return bold ? 'F10' : 'F9';
  }
  if (/arial|calibri|helvetica|inter|segoe|tahoma|verdana|sans/i.test(f)) {
    if (bold && italic) return 'F8';
    if (bold) return 'F6';
    if (italic) return 'F7';
    return 'F5';
  }
  // Default resmi persuratan: Times New Roman / Georgia / Cambria / Serif
  if (bold && italic) return 'F4';
  if (bold) return 'F2';
  if (italic) return 'F3';
  return 'F1';
}

// Unicode -> WinAnsi code point map (CP1252)
const UNICODE_TO_WINANSI = new Map([
  [0x20ac, 0x80], [0x201a, 0x82], [0x0192, 0x83], [0x201e, 0x84], [0x2026, 0x85],
  [0x2020, 0x86], [0x2021, 0x87], [0x02c6, 0x88], [0x2030, 0x89], [0x0160, 0x8a],
  [0x2039, 0x8b], [0x0152, 0x8c], [0x017d, 0x8e], [0x2018, 0x91], [0x2019, 0x92],
  [0x201c, 0x93], [0x201d, 0x94], [0x2022, 0x95], [0x2013, 0x96], [0x2014, 0x97],
  [0x02dc, 0x98], [0x2122, 0x99], [0x0161, 0x9a], [0x203a, 0x9b], [0x0153, 0x9c],
  [0x017e, 0x9e], [0x0178, 0x9f], [0x00a0, 0x20]
]);

function normalizeTextForPdf(str) {
  return String(str ?? '')
    .replace(/\r\n?/g, '\n')
    .replace(/\t/g, '    ')
    .replace(/\u00a0/g, ' ')
    .replace(/[\u200b-\u200d\ufeff]/g, '')
    .replace(/[✓✔]/g, 'v')
    .replace(/[✕✖✗]/g, 'x')
    .replace(/[→]/g, '->')
    .replace(/[←]/g, '<-')
    .replace(/[≤]/g, '<=')
    .replace(/[≥]/g, '>=');
}

function toWinAnsiByte(codePoint) {
  if (codePoint >= 0x20 && codePoint <= 0x7e) return codePoint;
  if (codePoint >= 0xa0 && codePoint <= 0xff) return codePoint;
  const mapped = UNICODE_TO_WINANSI.get(codePoint);
  if (mapped !== undefined) return mapped;
  return 0x20;
}

export function encodePdfString(str) {
  const clean = normalizeTextForPdf(str);
  let out = '(';
  for (let i = 0; i < clean.length; i++) {
    const byte = toWinAnsiByte(clean.charCodeAt(i));
    if (byte === 0x28 || byte === 0x29 || byte === 0x5c) {
      out += '\\' + String.fromCharCode(byte);
    } else if (byte < 0x20 || byte > 0x7e) {
      out += '\\' + byte.toString(8).padStart(3, '0');
    } else {
      out += String.fromCharCode(byte);
    }
  }
  return out + ')';
}

export function measureTextWidthPt(text, fontKey = 'F1', sizePt = 12) {
  const clean = normalizeTextForPdf(text);
  const spec = STANDARD_FONTS[fontKey] || STANDARD_FONTS.F1;
  if (!spec.widths) {
    return (clean.length * spec.fallback * sizePt) / 1000;
  }
  let total = 0;
  for (let i = 0; i < clean.length; i++) {
    const b = toWinAnsiByte(clean.charCodeAt(i));
    if (b >= 32 && b <= 126) {
      total += spec.widths[b - 32];
    } else if (b === 0x95) {
      total += 350; // bullet
    } else if (b === 0x96) {
      total += 500; // en-dash
    } else if (b === 0x97) {
      total += 1000; // em-dash
    } else if (b === 0x91 || b === 0x92) {
      total += 333; // single quotes
    } else if (b === 0x93 || b === 0x94) {
      total += 444; // double quotes
    } else {
      total += spec.fallback;
    }
  }
  return (total * sizePt) / 1000;
}

// =========================================================================
// COLOR & BORDER SPEC PARSERS
// =========================================================================

function parseColorToRgb01(raw, fallback = [0, 0, 0]) {
  const s = String(raw || '').trim();
  if (!s || /^transparent$/i.test(s) || /^none$/i.test(s)) return null;
  const hexMatch = s.match(/^#?([0-9a-f]{3}|[0-9a-f]{6})$/i);
  if (hexMatch) {
    let h = hexMatch[1];
    if (h.length === 3) h = `${h[0]}${h[0]}${h[1]}${h[1]}${h[2]}${h[2]}`;
    const r = parseInt(h.slice(0, 2), 16) / 255;
    const g = parseInt(h.slice(2, 4), 16) / 255;
    const b = parseInt(h.slice(4, 6), 16) / 255;
    return [r, g, b];
  }
  const rgbMatch = s.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (rgbMatch) {
    return [
      Math.max(0, Math.min(255, parseInt(rgbMatch[1], 10))) / 255,
      Math.max(0, Math.min(255, parseInt(rgbMatch[2], 10))) / 255,
      Math.max(0, Math.min(255, parseInt(rgbMatch[3], 10))) / 255
    ];
  }
  return fallback;
}

function fmtNum(n) {
  const v = Number(n);
  if (!Number.isFinite(v)) return '0';
  return Math.abs(v) < 1e-4 ? '0' : Number(v.toFixed(3)).toString();
}

function fmtRgbStroke(rgb) {
  const [r, g, b] = rgb || [0, 0, 0];
  return `${fmtNum(r)} ${fmtNum(g)} ${fmtNum(b)} RG`;
}

function fmtRgbFill(rgb) {
  const [r, g, b] = rgb || [0, 0, 0];
  return `${fmtNum(r)} ${fmtNum(g)} ${fmtNum(b)} rg`;
}

function parseBorderSpecCss(spec, fallbackColor = '#000000') {
  const s = String(spec || '').trim();
  if (!s) return null;
  if (/^none$/i.test(s) || /^0(px|pt)?\b/i.test(s)) return { style: 'none', widthPt: 0, rgb: [0, 0, 0] };
  const styleMatch = s.match(/\b(double|dashed|dotted|solid)\b/i);
  const style = styleMatch ? styleMatch[1].toLowerCase() : 'solid';
  const pxMatch = s.match(/(\d+(?:\.\d+)?)\s*px/i);
  const ptMatch = s.match(/(\d+(?:\.\d+)?)\s*pt/i);
  let widthPt = ptMatch ? parseFloat(ptMatch[1]) : (pxMatch ? parseFloat(pxMatch[1]) * PX_TO_PT : 0.75);
  if (style === 'double') {
    widthPt = Math.max(0.55, Math.min(1.2, widthPt / 3));
  } else {
    widthPt = Math.max(0.5, Math.min(4.0, widthPt));
  }
  const colorTok = s.match(/#[0-9a-f]{3,6}|rgba?\([^)]+\)/i);
  const rgb = parseColorToRgb01(colorTok ? colorTok[0] : fallbackColor, [0, 0, 0]) || [0, 0, 0];
  return { style, widthPt, rgb };
}

// =========================================================================
// IMAGE DECODER & XOBJECT PREPARER (JPEG + PNG + TRANSPARENT SMASK)
// =========================================================================

function paethPredictor(a, b, c) {
  const p = a + b - c;
  const pa = Math.abs(p - a);
  const pb = Math.abs(p - b);
  const pc = Math.abs(p - c);
  if (pa <= pb && pa <= pc) return a;
  if (pb <= pc) return b;
  return c;
}

function unfilterPngScanlines(raw, width, height, bpp) {
  const stride = width * bpp;
  const out = new Uint8Array(height * stride);
  let inPos = 0;
  for (let y = 0; y < height; y++) {
    const filter = raw[inPos++];
    const rowStart = y * stride;
    const prevStart = (y - 1) * stride;
    for (let x = 0; x < stride; x++) {
      const val = raw[inPos++] || 0;
      const a = x >= bpp ? out[rowStart + x - bpp] : 0;
      const b = y > 0 ? out[prevStart + x] : 0;
      const c = (y > 0 && x >= bpp) ? out[prevStart + x - bpp] : 0;
      let recon = val;
      if (filter === 1) recon = (val + a) & 0xff;
      else if (filter === 2) recon = (val + b) & 0xff;
      else if (filter === 3) recon = (val + ((a + b) >> 1)) & 0xff;
      else if (filter === 4) recon = (val + paethPredictor(a, b, c)) & 0xff;
      out[rowStart + x] = recon;
    }
  }
  return out;
}

async function zlibInflateBytes(compressed) {
  if (typeof DecompressionStream === 'function') {
    const ds = new DecompressionStream('deflate');
    const writer = ds.writable.getWriter();
    writer.write(compressed);
    writer.close();
    const res = await new Response(ds.readable).arrayBuffer();
    return new Uint8Array(res);
  }
  if (typeof process !== 'undefined' && process.versions?.node) {
    const zlib = await import('node:zlib');
    return new Uint8Array(zlib.inflateSync(Buffer.from(compressed)));
  }
  throw new Error('DecompressionStream/zlib tidak tersedia.');
}

async function zlibDeflateBytes(raw) {
  if (typeof CompressionStream === 'function') {
    const cs = new CompressionStream('deflate');
    const writer = cs.writable.getWriter();
    writer.write(raw);
    writer.close();
    const res = await new Response(cs.readable).arrayBuffer();
    return new Uint8Array(res);
  }
  if (typeof process !== 'undefined' && process.versions?.node) {
    const zlib = await import('node:zlib');
    return new Uint8Array(zlib.deflateSync(Buffer.from(raw)));
  }
  return null;
}

function parseJpegInfo(bytes) {
  if (!bytes || bytes.length < 4 || bytes[0] !== 0xff || bytes[1] !== 0xd8) return null;
  let offset = 2;
  while (offset + 4 < bytes.length) {
    if (bytes[offset] !== 0xff) { offset++; continue; }
    const marker = bytes[offset + 1];
    offset += 2;
    if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) continue;
    if (marker === 0xd9 || marker === 0xda) break;
    const len = (bytes[offset] << 8) | bytes[offset + 1];
    if (len < 2) break;
    if (marker === 0xc0 || marker === 0xc1 || marker === 0xc2) {
      const height = (bytes[offset + 3] << 8) | bytes[offset + 4];
      const width = (bytes[offset + 5] << 8) | bytes[offset + 6];
      const components = bytes[offset + 7] || 3;
      if (components !== 1 && components !== 3) {
        // CMYK / non-RGB JPEG (4 komponen) harus dirasterisasi ulang ke RGB agar tidak kosong/korup di PDF
        return null;
      }
      return {
        kind: 'jpeg',
        width,
        height,
        colorSpace: components === 1 ? '/DeviceGray' : '/DeviceRGB',
        dataBytes: bytes,
        filter: '/DCTDecode',
        alphaBytes: null
      };
    }
    offset += len;
  }
  return null;
}

async function decodePngNative(bytes) {
  if (!bytes || bytes.length < 24 || bytes[0] !== 0x89 || bytes[1] !== 0x50 || bytes[2] !== 0x4e || bytes[3] !== 0x47) {
    return null;
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let offset = 8;
  let width = 0;
  let height = 0;
  let bitDepth = 8;
  let colorType = 2;
  let interlace = 0;
  let palette = null;
  let trns = null;
  const idatChunks = [];

  while (offset + 12 <= bytes.length) {
    const len = view.getUint32(offset);
    const type = String.fromCharCode(bytes[offset + 4], bytes[offset + 5], bytes[offset + 6], bytes[offset + 7]);
    const dataStart = offset + 8;
    if (dataStart + len > bytes.length) break;

    if (type === 'IHDR' && len >= 13) {
      width = view.getUint32(dataStart);
      height = view.getUint32(dataStart + 4);
      bitDepth = bytes[dataStart + 8];
      colorType = bytes[dataStart + 9];
      interlace = bytes[dataStart + 12];
    } else if (type === 'PLTE') {
      palette = bytes.subarray(dataStart, dataStart + len);
    } else if (type === 'tRNS') {
      trns = bytes.subarray(dataStart, dataStart + len);
    } else if (type === 'IDAT') {
      idatChunks.push(bytes.subarray(dataStart, dataStart + len));
    } else if (type === 'IEND') {
      break;
    }
    offset = dataStart + len + 4;
  }

  if (!width || !height || interlace !== 0 || bitDepth !== 8 || idatChunks.length === 0) {
    return null;
  }

  const totalIdat = idatChunks.reduce((s, c) => s + c.length, 0);
  const idatAll = new Uint8Array(totalIdat);
  let pos = 0;
  for (const ch of idatChunks) { idatAll.set(ch, pos); pos += ch.length; }

  const inflated = await zlibInflateBytes(idatAll);
  const bppMap = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 };
  const bpp = bppMap[colorType];
  if (!bpp) return null;

  const pixels = unfilterPngScanlines(inflated, width, height, bpp);
  const pixelCount = width * height;

  let colorSpace = '/DeviceRGB';
  let rgbRaw = null;
  let alphaRaw = null;

  if (colorType === 0) {
    colorSpace = '/DeviceGray';
    rgbRaw = pixels;
  } else if (colorType === 2) {
    rgbRaw = pixels;
  } else if (colorType === 3 && palette) {
    rgbRaw = new Uint8Array(pixelCount * 3);
    const hasAlpha = Boolean(trns && trns.length > 0);
    if (hasAlpha) alphaRaw = new Uint8Array(pixelCount);
    for (let i = 0; i < pixelCount; i++) {
      const idx = pixels[i];
      rgbRaw[i * 3] = palette[idx * 3] || 0;
      rgbRaw[i * 3 + 1] = palette[idx * 3 + 1] || 0;
      rgbRaw[i * 3 + 2] = palette[idx * 3 + 2] || 0;
      if (hasAlpha) alphaRaw[i] = idx < trns.length ? trns[idx] : 255;
    }
  } else if (colorType === 4) {
    colorSpace = '/DeviceGray';
    rgbRaw = new Uint8Array(pixelCount);
    alphaRaw = new Uint8Array(pixelCount);
    let anyTransparent = false;
    for (let i = 0; i < pixelCount; i++) {
      rgbRaw[i] = pixels[i * 2];
      const a = pixels[i * 2 + 1];
      alphaRaw[i] = a;
      if (a < 255) anyTransparent = true;
    }
    if (!anyTransparent) alphaRaw = null;
  } else if (colorType === 6) {
    rgbRaw = new Uint8Array(pixelCount * 3);
    alphaRaw = new Uint8Array(pixelCount);
    let anyTransparent = false;
    for (let i = 0; i < pixelCount; i++) {
      rgbRaw[i * 3] = pixels[i * 4];
      rgbRaw[i * 3 + 1] = pixels[i * 4 + 1];
      rgbRaw[i * 3 + 2] = pixels[i * 4 + 2];
      const a = pixels[i * 4 + 3];
      alphaRaw[i] = a;
      if (a < 255) anyTransparent = true;
    }
    if (!anyTransparent) alphaRaw = null;
  } else {
    return null;
  }

  const deflatedColor = await zlibDeflateBytes(rgbRaw);
  const deflatedAlpha = alphaRaw ? await zlibDeflateBytes(alphaRaw) : null;

  return {
    kind: 'flate',
    width,
    height,
    colorSpace,
    dataBytes: deflatedColor || rgbRaw,
    filter: deflatedColor ? '/FlateDecode' : null,
    alphaBytes: deflatedAlpha || alphaRaw,
    alphaFilter: deflatedAlpha ? '/FlateDecode' : null
  };
}

async function decodeImageViaBrowserCanvas(src, { preserveAlpha = false } = {}) {
  // Fallback Worker menggunakan OffscreenCanvas + createImageBitmap bila berjalan di Web Worker tanpa DOM
  if (typeof document === 'undefined' || typeof Image === 'undefined') {
    if (typeof OffscreenCanvas !== 'undefined' && typeof createImageBitmap === 'function' && typeof fetch === 'function') {
      try {
        const res = await fetch(src);
        const blob = await res.blob();
        const bitmap = await createImageBitmap(blob);
        const rawW = bitmap.width || 600;
        const rawH = bitmap.height || 160;
        const isSvg = /^data:image\/svg\+xml|\.svg(\?|$)/i.test(src);
        const scale = isSvg ? Math.min(2.5, 1800 / Math.max(1, rawW)) : 1;
        const w = Math.max(1, Math.min(2400, Math.round(rawW * scale)));
        const h = Math.max(1, Math.min(2400, Math.round(rawH * scale)));
        const oc = new OffscreenCanvas(w, h);
        const ctx = oc.getContext('2d');
        if (!ctx) return null;
        if (!preserveAlpha) {
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, w, h);
          ctx.drawImage(bitmap, 0, 0, w, h);
          const jpgBlob = await oc.convertToBlob({ type: 'image/jpeg', quality: 0.92 });
          const jpgBytes = new Uint8Array(await jpgBlob.arrayBuffer());
          return parseJpegInfo(jpgBytes);
        }
        ctx.clearRect(0, 0, w, h);
        ctx.drawImage(bitmap, 0, 0, w, h);
        const imgData = ctx.getImageData(0, 0, w, h).data;
        const pixelCount = w * h;
        const rgbRaw = new Uint8Array(pixelCount * 3);
        const alphaRaw = new Uint8Array(pixelCount);
        let hasAlpha = false;
        for (let i = 0; i < pixelCount; i++) {
          rgbRaw[i * 3] = imgData[i * 4];
          rgbRaw[i * 3 + 1] = imgData[i * 4 + 1];
          rgbRaw[i * 3 + 2] = imgData[i * 4 + 2];
          const a = imgData[i * 4 + 3];
          alphaRaw[i] = a;
          if (a < 255) hasAlpha = true;
        }
        const deflatedColor = await zlibDeflateBytes(rgbRaw);
        const deflatedAlpha = hasAlpha ? await zlibDeflateBytes(alphaRaw) : null;
        return {
          kind: 'flate',
          width: w,
          height: h,
          colorSpace: '/DeviceRGB',
          dataBytes: deflatedColor || rgbRaw,
          filter: deflatedColor ? '/FlateDecode' : null,
          alphaBytes: hasAlpha ? (deflatedAlpha || alphaRaw) : null,
          alphaFilter: deflatedAlpha ? '/FlateDecode' : null
        };
      } catch {
        return null;
      }
    }
    return null;
  }
  const img = await new Promise((resolve, reject) => {
    const el = new Image();
    el.crossOrigin = 'anonymous';
    el.onload = () => resolve(el);
    el.onerror = () => reject(new Error('Gagal memuat gambar'));
    el.src = src;
  });
  const isSvg = /^data:image\/svg\+xml|\.svg(\?|$)/i.test(src);
  const rawW = img.naturalWidth || img.width || 600;
  const rawH = img.naturalHeight || img.height || 160;
  const scale = isSvg ? Math.min(2.5, 1800 / Math.max(1, rawW)) : 1;
  const w = Math.max(1, Math.min(2400, Math.round(rawW * scale)));
  const h = Math.max(1, Math.min(2400, Math.round(rawH * scale)));
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d');
  if (!ctx) return null;

  if (!preserveAlpha) {
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, w, h);
    ctx.drawImage(img, 0, 0, w, h);
    const jpegUrl = canvas.toDataURL('image/jpeg', 0.92);
    const parsed = parseDataUrlImageBytes(jpegUrl);
    return parsed?.bytes ? parseJpegInfo(parsed.bytes) : null;
  }

  ctx.clearRect(0, 0, w, h);
  ctx.drawImage(img, 0, 0, w, h);
  const imgData = ctx.getImageData(0, 0, w, h).data;
  const pixelCount = w * h;
  const rgbRaw = new Uint8Array(pixelCount * 3);
  const alphaRaw = new Uint8Array(pixelCount);
  let hasAlpha = false;
  for (let i = 0; i < pixelCount; i++) {
    rgbRaw[i * 3] = imgData[i * 4];
    rgbRaw[i * 3 + 1] = imgData[i * 4 + 1];
    rgbRaw[i * 3 + 2] = imgData[i * 4 + 2];
    const a = imgData[i * 4 + 3];
    alphaRaw[i] = a;
    if (a < 255) hasAlpha = true;
  }
  const deflatedColor = await zlibDeflateBytes(rgbRaw);
  const deflatedAlpha = hasAlpha ? await zlibDeflateBytes(alphaRaw) : null;
  return {
    kind: 'flate',
    width: w,
    height: h,
    colorSpace: '/DeviceRGB',
    dataBytes: deflatedColor || rgbRaw,
    filter: deflatedColor ? '/FlateDecode' : null,
    alphaBytes: hasAlpha ? (deflatedAlpha || alphaRaw) : null,
    alphaFilter: deflatedAlpha ? '/FlateDecode' : null
  };
}

async function preparePdfImageEntry(src, { preserveAlpha = false } = {}) {
  const s = String(src || '').trim();
  if (!s) return null;
  const parsed = parseDataUrlImageBytes(s);
  if (parsed?.bytes?.length) {
    if (parsed.extension === 'jpg' || parsed.extension === 'jpeg') {
      const jpg = parseJpegInfo(parsed.bytes);
      if (jpg) return jpg;
    }
    if (parsed.extension === 'png') {
      try {
        const png = await decodePngNative(parsed.bytes);
        if (png) return png;
      } catch {}
    }
  }
  // Fallback browser canvas (untuk SVG, WebP, interlaced PNG, atau URL relatif)
  try {
    return await decodeImageViaBrowserCanvas(s, { preserveAlpha });
  } catch {
    return null;
  }
}

// =========================================================================
// PDF VECTOR BUILDER STATE
// =========================================================================

class VectorPdfDocument {
  constructor() {
    this.pages = [];
    this.imageCache = new Map(); // cacheKey -> { name, width, height, imgInfo }
    this.imagesList = [];
    this.usedFonts = new Set(['F1']);
  }

  async registerImage(src, { preserveAlpha = false } = {}) {
    const key = `${preserveAlpha ? 'a:' : 'o:'}${String(src || '')}`;
    if (!src) return null;
    if (this.imageCache.has(key)) return this.imageCache.get(key);
    const info = await preparePdfImageEntry(src, { preserveAlpha });
    if (!info) {
      this.imageCache.set(key, null);
      return null;
    }
    const name = `Im${this.imagesList.length + 1}`;
    const entry = { name, ...info };
    this.imagesList.push(entry);
    this.imageCache.set(key, entry);
    return entry;
  }

  addPage({ ptW, ptH, marginTop, marginRight, marginBottom, marginLeft, pageNumberPos = 'none', docPageIdx = 0 }) {
    const page = {
      ptW,
      ptH,
      marginTop,
      marginRight,
      marginBottom,
      marginLeft,
      contentWidth: Math.max(100, ptW - marginLeft - marginRight),
      contentBottomY: ptH - marginBottom,
      pageNumberPos,
      docPageIdx,
      ops: [],
      behindOps: [],
      frontOps: [],
      usedImages: new Set(),
      textLines: [],
      signatureGaps: []
    };
    this.pages.push(page);
    return page;
  }

  useFont(fontKey) {
    this.usedFonts.add(fontKey);
  }

  pushOp(page, op, layer = 'main') {
    if (layer === 'behind') page.behindOps.push(op);
    else if (layer === 'front') page.frontOps.push(op);
    else page.ops.push(op);
  }

  drawFillRect(page, x, yTop, w, h, rgb, layer = 'main') {
    if (!rgb || w <= 0 || h <= 0) return;
    const pdfY = page.ptH - yTop - h;
    this.pushOp(page, `q ${fmtRgbFill(rgb)} ${fmtNum(x)} ${fmtNum(pdfY)} ${fmtNum(w)} ${fmtNum(h)} re f Q`, layer);
  }

  drawVectorLine(page, x1, y1Top, x2, y2Top, { widthPt = 0.75, rgb = [0, 0, 0], style = 'solid' } = {}, layer = 'main') {
    if (style === 'none' || widthPt <= 0) return;
    const py1 = page.ptH - y1Top;
    const py2 = page.ptH - y2Top;
    const strokeCol = fmtRgbStroke(rgb);

    if (style === 'double') {
      const lw = Math.max(0.55, Math.min(1.1, widthPt));
      const gap = Math.max(1.3, lw * 1.6);
      const isHoriz = Math.abs(py1 - py2) < 0.01;
      const dx = isHoriz ? 0 : gap / 2;
      const dy = isHoriz ? gap / 2 : 0;
      this.pushOp(
        page,
        `q ${fmtNum(lw)} w 0 J [] 0 d ${strokeCol} ` +
        `${fmtNum(x1 - dx)} ${fmtNum(py1 + dy)} m ${fmtNum(x2 - dx)} ${fmtNum(py2 + dy)} l S ` +
        `${fmtNum(x1 + dx)} ${fmtNum(py1 - dy)} m ${fmtNum(x2 + dx)} ${fmtNum(py2 - dy)} l S Q`,
        layer
      );
      return;
    }

    let dash = '[] 0 d';
    if (style === 'dashed') dash = '[4 2.5] 0 d';
    else if (style === 'dotted') dash = '[1.1 2.1] 0 d';

    this.pushOp(
      page,
      `q ${fmtNum(widthPt)} w 0 J ${dash} ${strokeCol} ${fmtNum(x1)} ${fmtNum(py1)} m ${fmtNum(x2)} ${fmtNum(py2)} l S Q`,
      layer
    );
  }

  drawTextSpan(page, text, x, baselineTopY, {
    fontKey = 'F1',
    sizePt = 12,
    rgb = [0, 0, 0],
    underline = false,
    strike = false,
    wordSpacingPt = 0
  } = {}, layer = 'main') {
    if (!text) return;
    this.useFont(fontKey);
    const pdfY = page.ptH - baselineTopY;
    const twCmd = wordSpacingPt > 0.001 ? `${fmtNum(wordSpacingPt)} Tw ` : '';
    const enc = encodePdfString(text);
    this.pushOp(
      page,
      `q ${fmtRgbFill(rgb)} BT /${fontKey} ${fmtNum(sizePt)} Tf ${twCmd}1 0 0 1 ${fmtNum(x)} ${fmtNum(pdfY)} Tm ${enc} Tj ET Q`,
      layer
    );

    if (underline || strike) {
      const spaceCount = (text.match(/ /g) || []).length;
      const spanW = measureTextWidthPt(text, fontKey, sizePt) + (wordSpacingPt > 0 ? spaceCount * wordSpacingPt : 0);
      if (spanW > 0.1) {
        if (underline) {
          this.drawVectorLine(page, x, baselineTopY + sizePt * 0.14, x + spanW, baselineTopY + sizePt * 0.14, {
            widthPt: Math.max(0.55, sizePt * 0.055),
            rgb
          }, layer);
        }
        if (strike) {
          this.drawVectorLine(page, x, baselineTopY - sizePt * 0.28, x + spanW, baselineTopY - sizePt * 0.28, {
            widthPt: Math.max(0.55, sizePt * 0.055),
            rgb
          }, layer);
        }
      }
    }
  }

  drawWatermarkText(page, text, {
    fontKey = 'F2',
    sizePt = 54,
    rgb = [0.39, 0.45, 0.55],
    opacity = 0.16
  } = {}) {
    const cleanText = String(text || '').trim();
    if (!cleanText) return;
    this.useFont(fontKey);
    const op = Math.max(0.06, Math.min(0.45, Number(opacity) || 0.16));
    const fadedRgb = rgb.map(ch => Number((1 - (1 - ch) * op).toFixed(3)));
    const availDiag = Math.min(page.ptW, page.ptH) * 0.78;
    let chosenSize = sizePt;
    let w = measureTextWidthPt(cleanText, fontKey, chosenSize);
    if (w > availDiag && w > 0) {
      chosenSize = Math.max(20, chosenSize * (availDiag / w));
      w = measureTextWidthPt(cleanText, fontKey, chosenSize);
    }
    const cx = page.ptW / 2;
    const cy = page.ptH / 2;
    const enc = encodePdfString(cleanText);
    this.pushOp(
      page,
      `q 0.7071 0.7071 -0.7071 0.7071 ${fmtNum(cx)} ${fmtNum(cy)} cm ${fmtRgbFill(fadedRgb)} BT /${fontKey} ${fmtNum(chosenSize)} Tf 1 0 0 1 ${fmtNum(-w / 2)} ${fmtNum(-chosenSize * 0.32)} Tm ${enc} Tj ET Q`,
      'behind'
    );
  }

  drawImage(page, imgEntry, x, yTop, wPt, hPt, layer = 'main') {
    if (!imgEntry || wPt <= 0 || hPt <= 0) return;
    page.usedImages.add(imgEntry.name);
    const pdfY = page.ptH - yTop - hPt;
    this.pushOp(
      page,
      `q ${fmtNum(wPt)} 0 0 ${fmtNum(hPt)} ${fmtNum(x)} ${fmtNum(pdfY)} cm /${imgEntry.name} Do Q`,
      layer
    );
  }

  /**
   * Serialisasi seluruh objek ke PDF 1.4 biner valid dengan xref table presisi.
   */
  async toBytes() {
    const encoder = new TextEncoder();
    const chunks = [];
    let byteOffset = 0;

    const pushBytes = (u8) => { chunks.push(u8); byteOffset += u8.length; };
    const pushText = (str) => pushBytes(encoder.encode(str));

    // Allocate object IDs
    let nextId = 1;
    const catalogId = nextId++;
    const pagesId = nextId++;

    const fontIds = new Map();
    for (const fKey of this.usedFonts) {
      fontIds.set(fKey, nextId++);
    }

    const imageIds = new Map();
    const smaskIds = new Map();
    for (const img of this.imagesList) {
      imageIds.set(img.name, nextId++);
      if (img.alphaBytes) {
        smaskIds.set(img.name, nextId++);
      }
    }

    const pageObjSpecs = this.pages.map(() => ({
      pageId: nextId++,
      contentId: nextId++
    }));

    const totalObjs = nextId - 1;
    const offsets = new Array(totalObjs + 1).fill(0);

    const beginObj = (id) => {
      offsets[id] = byteOffset;
      pushText(`${id} 0 obj\n`);
    };
    const endObj = () => pushText('\nendobj\n');

    // PDF 1.4 Header + binary marker
    pushBytes(new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x34, 0x0a, 0x25, 0xe2, 0xe3, 0xcf, 0xd3, 0x0a]));

    // 1. Catalog
    beginObj(catalogId);
    pushText(`<< /Type /Catalog /Pages ${pagesId} 0 R >>`);
    endObj();

    // 2. Pages
    beginObj(pagesId);
    pushText(`<< /Type /Pages /Kids [${pageObjSpecs.map(s => `${s.pageId} 0 R`).join(' ')}] /Count ${this.pages.length} >>`);
    endObj();

    // 3. Fonts
    for (const [fKey, fId] of fontIds.entries()) {
      const spec = STANDARD_FONTS[fKey] || STANDARD_FONTS.F1;
      beginObj(fId);
      pushText(`<< /Type /Font /Subtype /Type1 /BaseFont /${spec.baseFont} /Encoding /WinAnsiEncoding >>`);
      endObj();
    }

    // 4. Image XObjects (+ optional SMask alpha channel)
    for (const img of this.imagesList) {
      const imgId = imageIds.get(img.name);
      const smaskId = smaskIds.get(img.name);
      const filterStr = img.filter ? `/Filter ${img.filter} ` : '';
      const smaskStr = smaskId ? `/SMask ${smaskId} 0 R ` : '';

      beginObj(imgId);
      pushText(
        `<< /Type /XObject /Subtype /Image /Width ${img.width} /Height ${img.height} ` +
        `/ColorSpace ${img.colorSpace} /BitsPerComponent 8 ${filterStr}${smaskStr}/Length ${img.dataBytes.length} >>\nstream\n`
      );
      pushBytes(img.dataBytes);
      pushText('\nendstream');
      endObj();

      if (smaskId && img.alphaBytes) {
        const aFilterStr = img.alphaFilter ? `/Filter ${img.alphaFilter} ` : '';
        beginObj(smaskId);
        pushText(
          `<< /Type /XObject /Subtype /Image /Width ${img.width} /Height ${img.height} ` +
          `/ColorSpace /DeviceGray /BitsPerComponent 8 ${aFilterStr}/Length ${img.alphaBytes.length} >>\nstream\n`
        );
        pushBytes(img.alphaBytes);
        pushText('\nendstream');
        endObj();
      }
    }

    // 5. Pages & Content Streams (kompresi FlateDecode bila tersedia agar PDF ekstra kecil)
    const fontResStr = [...fontIds.entries()].map(([k, id]) => `/${k} ${id} 0 R`).join(' ');
    for (let i = 0; i < this.pages.length; i++) {
      const page = this.pages[i];
      const { pageId, contentId } = pageObjSpecs[i];
      const xobjParts = [...page.usedImages].map(name => `/${name} ${imageIds.get(name)} 0 R`).join(' ');
      const xobjRes = xobjParts ? ` /XObject << ${xobjParts} >>` : '';

      beginObj(pageId);
      pushText(
        `<< /Type /Page /Parent ${pagesId} 0 R /MediaBox [0 0 ${fmtNum(page.ptW)} ${fmtNum(page.ptH)}] ` +
        `/Resources << /ProcSet [/PDF /Text /ImageB /ImageC /ImageI] /Font << ${fontResStr} >>${xobjRes} >> ` +
        `/Contents ${contentId} 0 R >>`
      );
      endObj();

      const allOps = [...page.behindOps, ...page.ops, ...page.frontOps].join('\n');
      const rawContent = encoder.encode(allOps);
      const compressed = await zlibDeflateBytes(rawContent);
      const streamBytes = compressed || rawContent;
      const streamFilter = compressed ? '/Filter /FlateDecode ' : '';

      beginObj(contentId);
      pushText(`<< ${streamFilter}/Length ${streamBytes.length} >>\nstream\n`);
      pushBytes(streamBytes);
      pushText('\nendstream');
      endObj();
    }

    // 6. Xref + Trailer
    const xrefStart = byteOffset;
    pushText(`xref\n0 ${totalObjs + 1}\n0000000000 65535 f \n`);
    for (let id = 1; id <= totalObjs; id++) {
      pushText(`${String(offsets[id]).padStart(10, '0')} 00000 n \n`);
    }
    pushText(`trailer\n<< /Size ${totalObjs + 1} /Root ${catalogId} 0 R >>\nstartxref\n${xrefStart}\n%%EOF\n`);

    const merged = new Uint8Array(byteOffset);
    let cursor = 0;
    for (const ch of chunks) {
      merged.set(ch, cursor);
      cursor += ch.length;
    }
    return merged;
  }
}

// =========================================================================
// RICH PARAGRAPH WORD-WRAPPER & MEASURER
// =========================================================================

function resolveRunStyle(run, defaults) {
  const fontFamily = run.fontFamily || defaults.fontFamily || 'Times New Roman';
  const bold = run.bold !== undefined ? Boolean(run.bold) : Boolean(defaults.bold);
  const italic = run.italic !== undefined ? Boolean(run.italic) : Boolean(defaults.italic);
  const underline = run.underline !== undefined ? Boolean(run.underline) : Boolean(defaults.underline);
  const strike = run.strike !== undefined ? Boolean(run.strike) : Boolean(defaults.strike);
  const sizePt = run.fontSizeHalfPt
    ? Number(run.fontSizeHalfPt) / 2
    : (run.fontSizePt ? Number(run.fontSizePt) : (defaults.sizePt || 12));
  const rgb = run.color ? (parseColorToRgb01(run.color, defaults.rgb) || defaults.rgb) : (defaults.rgb || [0, 0, 0]);
  const fontKey = resolveFontKey(fontFamily, bold, italic);
  return { fontKey, sizePt: Math.max(6, Math.min(48, sizePt || 12)), rgb, underline, strike };
}

function layoutRichParagraph(runs = [], {
  maxWidthPt = 450,
  firstLineIndentPt = 0,
  leftIndentPt = 0,
  lineHeight = 1.15,
  align = 'left',
  defaults = {}
} = {}) {
  const safeMaxW = Math.max(24, maxWidthPt - leftIndentPt);
  const rawRuns = Array.isArray(runs) && runs.length > 0 ? runs : [{ text: '' }];

  // Tokenize preserving spaces and hard newlines
  const tokens = [];
  for (const r of rawRuns) {
    const style = resolveRunStyle(r || {}, defaults);
    const norm = normalizeTextForPdf(r?.text ?? '');
    const hardParts = norm.split('\n');
    hardParts.forEach((part, pIdx) => {
      if (pIdx > 0) tokens.push({ type: 'nl', style });
      if (!part) return;
      const segs = part.match(/\S+|\s+/g) || [];
      for (const seg of segs) {
        const isSpace = /^\s+$/.test(seg);
        tokens.push({
          type: isSpace ? 'space' : 'word',
          text: seg,
          style,
          width: measureTextWidthPt(seg, style.fontKey, style.sizePt)
        });
      }
    });
  }

  const lines = [];
  let curItems = [];
  let curW = 0;
  let lineIdx = 0;

  const getAvailW = (idx) => Math.max(20, safeMaxW - (idx === 0 ? firstLineIndentPt : 0));

  const flushLine = (hardBreak = false) => {
    // Trim trailing spaces on wrapped line
    while (curItems.length > 0 && curItems[curItems.length - 1].type === 'space') {
      const removed = curItems.pop();
      curW -= removed.width;
    }
    const maxFontPt = curItems.reduce((m, it) => Math.max(m, it.style.sizePt), defaults.sizePt || 12);
    const lineHeightPt = maxFontPt * Math.max(1.0, Number(lineHeight) || 1.15);
    const indent = leftIndentPt + (lineIdx === 0 ? firstLineIndentPt : 0);
    lines.push({
      items: curItems,
      width: Math.max(0, curW),
      availW: getAvailW(lineIdx),
      indentPt: indent,
      maxFontPt,
      lineHeightPt,
      hardBreak
    });
    curItems = [];
    curW = 0;
    lineIdx++;
  };

  for (const tok of tokens) {
    if (tok.type === 'nl') {
      flushLine(true);
      continue;
    }
    const availW = getAvailW(lineIdx);
    if (tok.type === 'space') {
      if (curItems.length === 0) {
        // Preserve leading spaces when explicit indentation via spaces is used (common in SPPD!)
        curItems.push(tok);
        curW += tok.width;
        continue;
      }
      if (curW + tok.width <= availW) {
        curItems.push(tok);
        curW += tok.width;
      } else {
        flushLine(false);
      }
      continue;
    }

    // Word token
    if (curItems.length > 0 && curW + tok.width > availW + 0.5) {
      flushLine(false);
    }

    // Break ultra-long word if wider than entire column
    const curAvail = getAvailW(lineIdx);
    if (tok.width > curAvail && tok.text.length > 1) {
      let rem = tok.text;
      while (rem.length > 0) {
        const fitAvail = Math.max(12, getAvailW(lineIdx) - curW);
        let cut = 1;
        while (cut < rem.length && measureTextWidthPt(rem.slice(0, cut + 1), tok.style.fontKey, tok.style.sizePt) <= fitAvail) {
          cut++;
        }
        const piece = rem.slice(0, cut);
        const pw = measureTextWidthPt(piece, tok.style.fontKey, tok.style.sizePt);
        curItems.push({ type: 'word', text: piece, style: tok.style, width: pw });
        curW += pw;
        rem = rem.slice(cut);
        if (rem.length > 0) flushLine(false);
      }
    } else {
      curItems.push(tok);
      curW += tok.width;
    }
  }

  flushLine(true);

  const totalHeightPt = lines.reduce((s, l) => s + l.lineHeightPt, 0);
  return { lines, totalHeightPt, align };
}

function drawLaidOutLine(pdfDoc, page, line, xBase, topY, align = 'left') {
  const baselineY = topY + line.maxFontPt * 0.84;
  let xStart = xBase + line.indentPt;
  let extraSpacePerGap = 0;

  const cleanAlign = String(align || 'left').toLowerCase();
  if (cleanAlign === 'center') {
    xStart = xBase + line.indentPt + Math.max(0, (line.availW - line.width) / 2);
  } else if (cleanAlign === 'right') {
    xStart = xBase + line.indentPt + Math.max(0, line.availW - line.width);
  } else if ((cleanAlign === 'both' || cleanAlign === 'justify') && !line.hardBreak) {
    // Count internal spaces after first non-space token
    let firstWordIdx = line.items.findIndex(it => it.type === 'word');
    let gapCount = 0;
    if (firstWordIdx >= 0) {
      for (let i = firstWordIdx + 1; i < line.items.length; i++) {
        if (line.items[i].type === 'space') gapCount += line.items[i].text.length;
      }
    }
    const slack = line.availW - line.width;
    if (gapCount > 0 && slack > 0 && slack < line.availW * 0.45) {
      extraSpacePerGap = slack / gapCount;
    }
  }

  let leadSpaceW = 0;
  let hasWord = false;
  let rawLineTxt = '';
  for (const it of line.items) {
    rawLineTxt += it.text;
    if (!hasWord) {
      if (it.type === 'space') leadSpaceW += it.width;
      else if (it.type === 'word') hasWord = true;
    }
  }

  // Merge adjacent tokens with identical style to minimize PDF text operators
  let cursorX = xStart;
  let firstWordSeen = false;
  let i = 0;
  while (i < line.items.length) {
    const it = line.items[i];
    if (it.type === 'word') firstWordSeen = true;

    const st = it.style;
    let buf = it.text;
    let bufW = it.width;
    let spaceCountInBuf = (it.type === 'space' && firstWordSeen) ? it.text.length : 0;
    let j = i + 1;
    while (j < line.items.length) {
      const nxt = line.items[j];
      const nst = nxt.style;
      const sameStyle = nst.fontKey === st.fontKey &&
        nst.sizePt === st.sizePt &&
        nst.underline === st.underline &&
        nst.strike === st.strike &&
        nst.rgb[0] === st.rgb[0] && nst.rgb[1] === st.rgb[1] && nst.rgb[2] === st.rgb[2];
      // Do not merge leading space before first word with justified segment
      if (!sameStyle || (extraSpacePerGap > 0 && !firstWordSeen && nxt.type === 'word')) break;
      if (nxt.type === 'word') firstWordSeen = true;
      if (nxt.type === 'space' && firstWordSeen) spaceCountInBuf += nxt.text.length;
      buf += nxt.text;
      bufW += nxt.width;
      j++;
    }

    const useWordSpacing = (extraSpacePerGap > 0 && firstWordSeen && spaceCountInBuf > 0) ? extraSpacePerGap : 0;
    pdfDoc.drawTextSpan(page, buf, cursorX, baselineY, {
      fontKey: st.fontKey,
      sizePt: st.sizePt,
      rgb: st.rgb,
      underline: st.underline,
      strike: st.strike,
      wordSpacingPt: useWordSpacing
    });
    cursorX += bufW + (useWordSpacing * spaceCountInBuf);
    i = j;
  }

  const normLineTxt = rawLineTxt.replace(/\s+/g, ' ').trim();
  if (hasWord && normLineTxt && Array.isArray(page.textLines)) {
    page.textLines.push({
      text: normLineTxt,
      normLower: normLineTxt.toLowerCase(),
      xLeft: xStart + leadSpaceW,
      xRight: cursorX,
      yTop: topY,
      yBottom: topY + line.lineHeightPt,
      baselineY
    });
  }
}

// =========================================================================
// LIST NUMBERING FORMATTER
// =========================================================================

function toRoman(num) {
  const pairs = [
    [1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'],
    [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']
  ];
  let n = Math.max(1, Math.floor(num));
  let out = '';
  for (const [v, s] of pairs) {
    while (n >= v) { out += s; n -= v; }
  }
  return out;
}

function formatListMarker(listStyle, ordered, index1Based) {
  if (!ordered || listStyle === 'bullet') return '•';
  const ls = String(listStyle || 'decimal');
  if (ls === 'lower-alpha') return `${String.fromCharCode(96 + ((index1Based - 1) % 26) + 1)}.`;
  if (ls === 'upper-alpha') return `${String.fromCharCode(64 + ((index1Based - 1) % 26) + 1)}.`;
  if (ls === 'lower-roman') return `${toRoman(index1Based).toLowerCase()}.`;
  if (ls === 'upper-roman') return `${toRoman(index1Based)}.`;
  return `${index1Based}.`;
}

// =========================================================================
// TABLE NORMALIZATION & CELL RENDERING
// =========================================================================

function normalizeRowEntry(rowEntry) {
  if (Array.isArray(rowEntry)) {
    return { cells: rowEntry, isHeader: null, minHeightPt: 0 };
  }
  if (rowEntry && typeof rowEntry === 'object' && Array.isArray(rowEntry.cells)) {
    const minH = rowEntry.minHeightCm
      ? cmToPt(rowEntry.minHeightCm)
      : (rowEntry.minHeightTwips ? Number(rowEntry.minHeightTwips) * TWIPS_TO_PT : 0);
    return {
      cells: rowEntry.cells,
      isHeader: rowEntry.isHeader ?? null,
      minHeightPt: Math.max(0, minH)
    };
  }
  return { cells: [], isHeader: false, minHeightPt: 0 };
}

function normalizeCellEntry(cell, fallbackAlign = 'left', fallbackBold = false) {
  if (cell && typeof cell === 'object' && !Array.isArray(cell)) {
    const colspan = Math.max(1, Number(cell.colspan) || 1);
    const rowspan = Math.max(1, Number(cell.rowspan) || 1);
    const align = cell.align || fallbackAlign;
    const bold = cell.bold !== undefined ? Boolean(cell.bold) : fallbackBold;
    const italic = Boolean(cell.italic);
    const underline = Boolean(cell.underline);
    let paragraphs;
    if (Array.isArray(cell.paragraphs) && cell.paragraphs.length > 0) {
      paragraphs = cell.paragraphs.map(p => (typeof p === 'string'
        ? { text: p, align, bold, italic, underline }
        : { align, bold, italic, underline, ...p }));
    } else if (Array.isArray(cell.lines) && cell.lines.length > 0) {
      paragraphs = cell.lines.map(l => (typeof l === 'string'
        ? { text: l, align, bold, italic, underline }
        : { align, bold, italic, underline, ...l }));
    } else {
      const raw = cell.text !== undefined ? String(cell.text) : '';
      paragraphs = [{ text: raw, align, bold, italic, underline }];
    }
    if (cell.qrSlot && paragraphs.length > 0 && !paragraphs[0].qrSlot && !String(paragraphs[0].text || '').trim()) {
      paragraphs[0] = { ...paragraphs[0], qrSlot: true, qrCaption: cell.qrCaption || '' };
    }
    return {
      paragraphs,
      colspan,
      rowspan,
      vAlign: cell.vAlign || 'top',
      shade: cell.shade || '',
      borders: cell.borders && typeof cell.borders === 'object' ? cell.borders : null,
      qrSlot: Boolean(cell.qrSlot),
      qrCaption: cell.qrCaption || ''
    };
  }
  return {
    paragraphs: [{ text: String(cell ?? ''), align: fallbackAlign, bold: fallbackBold }],
    colspan: 1,
    rowspan: 1,
    vAlign: 'top',
    shade: '',
    borders: null,
    qrSlot: false,
    qrCaption: ''
  };
}

function resolveCellEdgeBorder(side, {
  borderStyle,
  tableLine,
  tableWidthPt,
  tableRgb,
  isFirstRow,
  isLastRow,
  isFirstCol,
  isLastCol,
  isHeader,
  cellBorders
}) {
  // 1. Per-cell explicit override always wins
  if (cellBorders && cellBorders[side]) {
    const parsed = parseBorderSpecCss(cellBorders[side], '#000000');
    if (parsed) return parsed;
  }

  const base = { style: tableLine, widthPt: tableWidthPt, rgb: tableRgb };
  const none = { style: 'none', widthPt: 0, rgb: tableRgb };

  if (borderStyle === 'none') return none;
  if (borderStyle === 'grid') return base;
  if (borderStyle === 'sppd') {
    if (side === 'left' && isFirstCol) return none;
    if (side === 'right' && isLastCol) return none;
    return base;
  }
  if (borderStyle === 'box') {
    if (side === 'top' && isFirstRow) return base;
    if (side === 'bottom' && isLastRow) return base;
    if (side === 'left' && isFirstCol) return base;
    if (side === 'right' && isLastCol) return base;
    return none;
  }
  if (borderStyle === 'horizontal') {
    if (side === 'top' || side === 'bottom') return base;
    return none;
  }
  if (borderStyle === 'header-only') {
    if (side === 'top' && isFirstRow) return base;
    if (side === 'bottom' && (isLastRow || isHeader)) return base;
    return none;
  }
  return base;
}

// =========================================================================
// MAIN DOCUMENT RENDERER (SINGLE & BATCH)
// =========================================================================

async function renderSingleDocModelIntoPdf(pdfDoc, docModel = {}, options = {}) {
  const letterData = docModel.letterData || {};
  const school = normalizeSchoolProfileNaming({
    ...DEFAULT_SCHOOL_PROFILE,
    ...(letterData.schoolProfile || {}),
    ...(options.schoolProfile || {})
  });
  const opts = {
    ...(letterData.options || letterData.letterOptions || {}),
    ...(docModel.pageSetup || {}),
    ...(options.letterOptions || {}),
    ...(options || {})
  };

  const paperSize = String(opts.paperSize || docModel.paperSize || (String(docModel.profile || '').toLowerCase() === 'suratdinasf4' ? 'f4' : 'a4')).toLowerCase();
  const orientation = String(opts.orientation || docModel.orientation || 'portrait').toLowerCase();
  const rawMargins = opts.margins || docModel.customMargins || docModel.margins || { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 };
  const normalizeM = (v, fb) => {
    const n = Number(v);
    if (!Number.isFinite(n) || n <= 0) return fb;
    return n > 50 ? n / 567 : n;
  };
  const marginTop = cmToPt(normalizeM(rawMargins.top, 2.0));
  const marginRight = cmToPt(normalizeM(rawMargins.right, 2.0));
  const marginBottom = cmToPt(normalizeM(rawMargins.bottom, 2.0));
  const marginLeft = cmToPt(normalizeM(rawMargins.left, 2.5));

  const baseFontFamily = opts.fontFamily || docModel.fontFamily || 'Times New Roman';
  const baseFontSizePt = Number(opts.fontSize || docModel.fontSize || 12) || 12;
  const baseLineHeight = Number(opts.lineHeight || opts.lineSpacing || docModel.lineHeight || docModel.lineSpacing || 1.15) || 1.15;
  const rawParaAfter = opts.paragraphSpacing ?? docModel.paragraphSpacing;
  const defaultParaAfterPt = (rawParaAfter !== undefined && rawParaAfter !== null && Number.isFinite(Number(rawParaAfter)) && Number(rawParaAfter) >= 0)
    ? Math.min(24, Number(rawParaAfter))
    : 4.5;
  const pnObj = opts.pageNumbering || docModel.pageNumbering || null;
  const pageNumberPos = opts.pageNumberPosition || docModel.pageNumberPosition || (pnObj?.enabled ? (pnObj.position || 'bottom-center') : 'none');
  const { ptW, ptH } = getPaperPtSize(paperSize, orientation);

  const docPages = [];
  let currentPage = null;
  let cursorY = marginTop;

  const startNewPage = () => {
    currentPage = pdfDoc.addPage({
      ptW,
      ptH,
      marginTop,
      marginRight,
      marginBottom,
      marginLeft,
      pageNumberPos,
      docPageIdx: docPages.length
    });
    docPages.push(currentPage);
    cursorY = marginTop;
    return currentPage;
  };

  startNewPage();

  const ensureSpace = (neededPt) => {
    if (cursorY > marginTop + 2 && cursorY + neededPt > currentPage.contentBottomY) {
      startNewPage();
    }
  };

  const drawParagraph = (runs, {
    align = 'left',
    firstLineIndentPt = 0,
    leftIndentPt = 0,
    spacingBeforePt = 0,
    spacingAfterPt = 4,
    lineHeight = baseLineHeight,
    defaults = {}
  } = {}) => {
    const paraDefaults = { fontFamily: baseFontFamily, sizePt: baseFontSizePt, rgb: [0, 0, 0], ...defaults };
    const layout = layoutRichParagraph(runs, {
      maxWidthPt: currentPage.contentWidth,
      firstLineIndentPt,
      leftIndentPt,
      lineHeight,
      align,
      defaults: paraDefaults
    });

    if (spacingBeforePt > 0 && cursorY > marginTop + 0.5) {
      cursorY += spacingBeforePt;
    }

    for (const line of layout.lines) {
      if (cursorY > marginTop + 2 && cursorY + line.lineHeightPt > currentPage.contentBottomY) {
        startNewPage();
      }
      drawLaidOutLine(pdfDoc, currentPage, line, currentPage.marginLeft, cursorY, align);
      cursorY += line.lineHeightPt;
    }
    cursorY += spacingAfterPt;
  };

  const defaultQrDataUrl = options.qrDataUrl || letterData.qrImage || '';
  const blocks = Array.isArray(docModel.blocks) ? docModel.blocks : [];

  // Evaluasi status Floating QR lebih awal agar blok letterSignature bisa memberi ruang vertikal yang cukup
  const hasInlineQrDrawn = blocks.some(b =>
    (b?.type === 'letterSignature' && b.signatureMode === 'qr' && (b.qrImage || defaultQrDataUrl)) ||
    (b?.type === 'table' && Array.isArray(b.rows) && b.rows.some(r => {
      const cells = Array.isArray(r) ? r : (r?.cells || []);
      return cells.some(c => c && typeof c === 'object' && (c.qrSlot || (Array.isArray(c.paragraphs) && c.paragraphs.some(p => p?.qrSlot))));
    }))
  );
  const floatingQrPlacement = options.qrPlacement || docModel.qrPlacement || letterData.qrPlacement || null;
  const shouldDrawFloatingQr = Boolean(
    floatingQrPlacement &&
    floatingQrPlacement.enabled !== false &&
    defaultQrDataUrl &&
    options.signatureMode !== 'manual' &&
    (!hasInlineQrDrawn || floatingQrPlacement.customPositioned)
  );
  const totalSigBlocks = blocks.filter(b => b?.type === 'letterSignature').length;

  for (let bIdx = 0; bIdx < blocks.length; bIdx++) {
    const block = blocks[bIdx];
    if (!block || typeof block !== 'object') continue;

    switch (block.type) {
      case 'pageBreak':
      case 'sectionBreak': {
        startNewPage();
        break;
      }

      case 'letterKop': {
        if (block.hidden) break;
        const kopSrc = block.image || block.school?.kopImage || letterData.kopImage || school.kopImage || '';
        const imgEntry = kopSrc ? await pdfDoc.registerImage(kopSrc, { preserveAlpha: false }) : null;
        if (imgEntry) {
          const maxW = currentPage.contentWidth;
          const targetW = block.widthCm ? Math.min(maxW, cmToPt(block.widthCm)) : maxW;
          const aspect = imgEntry.height / Math.max(1, imgEntry.width);
          const targetH = Math.min(cmToPt(4.8), Math.max(cmToPt(1.6), targetW * aspect));
          ensureSpace(targetH + 6);
          const x = currentPage.marginLeft + (maxW - targetW) / 2;
          pdfDoc.drawImage(currentPage, imgEntry, x, cursorY, targetW, targetH);
          cursorY += targetH + 8;
        } else {
          // Fallback kop teks formal + garis ganda
          const sc = block.school || school;
          ensureSpace(64);
          const foundationText = sc.foundation || sc.foundationName || '';
          if (foundationText) {
            drawParagraph([{ text: String(foundationText).toUpperCase(), bold: true, fontSizePt: 11 }], { align: 'center', spacingAfterPt: 1, lineHeight: 1.1 });
          }
          if (sc.schoolName) {
            drawParagraph([{ text: String(sc.schoolName).toUpperCase(), bold: true, fontSizePt: 14 }], { align: 'center', spacingAfterPt: 2, lineHeight: 1.1 });
          }
          const addrLine = [sc.address, sc.city, sc.postalCode].filter(Boolean).join(' ');
          if (addrLine) {
            drawParagraph([{ text: addrLine, fontSizePt: 9.5 }], { align: 'center', spacingAfterPt: 4, lineHeight: 1.1 });
          }
          pdfDoc.drawVectorLine(currentPage, currentPage.marginLeft, cursorY, currentPage.marginLeft + currentPage.contentWidth, cursorY, { widthPt: 1.8, rgb: [0, 0, 0] });
          pdfDoc.drawVectorLine(currentPage, currentPage.marginLeft, cursorY + 2.5, currentPage.marginLeft + currentPage.contentWidth, cursorY + 2.5, { widthPt: 0.6, rgb: [0, 0, 0] });
          cursorY += 10;
        }
        break;
      }

      case 'letterTitle': {
        ensureSpace(34);
        if (block.title) {
          drawParagraph([{ text: String(block.title), bold: true, underline: true, fontSizePt: Math.max(baseFontSizePt, 12.5) }], {
            align: 'center',
            spacingBeforePt: 2,
            spacingAfterPt: block.nomor ? 1.5 : 8,
            lineHeight: 1.15
          });
        }
        if (block.nomor) {
          drawParagraph([{ text: String(block.nomor), fontSizePt: baseFontSizePt }], {
            align: 'center',
            spacingAfterPt: 8,
            lineHeight: 1.15
          });
        }
        if (block.metaRecipient) {
          await renderMetaRecipientBlock(block.metaRecipient);
        }
        break;
      }

      case 'letterMetaRecipient': {
        await renderMetaRecipientBlock(block);
        break;
      }

      case 'heading': {
        const lvl = Number(block.level) || 1;
        const sizePt = lvl === 1 ? baseFontSizePt + 2 : (lvl === 2 ? baseFontSizePt + 1 : baseFontSizePt);
        ensureSpace(sizePt * 2.2);
        drawParagraph([{ text: String(block.text || ''), bold: true, fontSizePt: sizePt }], {
          align: block.alignment || 'left',
          spacingBeforePt: 6,
          spacingAfterPt: 4,
          lineHeight: 1.2
        });
        break;
      }

      case 'paragraph': {
        const baseRuns = Array.isArray(block.runs) && block.runs.length > 0
          ? block.runs
          : [{ text: String(block.text ?? '') }];
        const runs = baseRuns.map(r => ({
          ...r,
          ...(block.fontFamily && !r.fontFamily ? { fontFamily: block.fontFamily } : {}),
          ...(block.fontSizePt && !r.fontSizeHalfPt && !r.fontSizePt ? { fontSizePt: block.fontSizePt } : {}),
          ...(block.bold !== undefined && r.bold === undefined ? { bold: Boolean(block.bold) } : {}),
          ...(block.italic !== undefined && r.italic === undefined ? { italic: Boolean(block.italic) } : {}),
          ...(block.underline !== undefined && r.underline === undefined ? { underline: Boolean(block.underline) } : {})
        }));
        const firstInd = block.firstLineIndentCm
          ? cmToPt(block.firstLineIndentCm)
          : (block.firstLineIndentTwips ? Number(block.firstLineIndentTwips) * TWIPS_TO_PT : 0);
        const leftInd = block.leftIndentCm
          ? cmToPt(block.leftIndentCm)
          : (block.leftIndentTwips ? Number(block.leftIndentTwips) * TWIPS_TO_PT : 0);
        const spBefore = block.spacingBefore !== undefined ? Number(block.spacingBefore) * TWIPS_TO_PT : 0;
        const spAfter = block.spacingAfter !== undefined ? Number(block.spacingAfter) * TWIPS_TO_PT : defaultParaAfterPt;
        const lh = block.lineSpacing ? Number(block.lineSpacing) : baseLineHeight;
        drawParagraph(runs, {
          align: block.alignment || 'left',
          firstLineIndentPt: firstInd,
          leftIndentPt: leftInd,
          spacingBeforePt: spBefore,
          spacingAfterPt: spAfter,
          lineHeight: lh
        });
        break;
      }

      case 'list': {
        const ordered = block.ordered !== false;
        const startAt = Math.max(1, Number(block.startAt) || 1);
        const extraLeft = block.leftIndentCm ? cmToPt(block.leftIndentCm) : 0;
        const markerXOffset = 14 + extraLeft;
        const textIndent = 30 + extraLeft;
        const lh = block.lineSpacing ? Number(block.lineSpacing) : baseLineHeight;
        const items = Array.isArray(block.items) ? block.items : [];
        items.forEach((item, idx) => {
          const marker = formatListMarker(block.listStyle, ordered, startAt + idx);
          const rawRuns = typeof item === 'string'
            ? [{ text: item }]
            : (Array.isArray(item) ? item : [{ text: String(item?.text ?? '') }]);
          const layout = layoutRichParagraph(rawRuns, {
            maxWidthPt: currentPage.contentWidth,
            leftIndentPt: textIndent,
            lineHeight: lh,
            align: block.alignment || 'left',
            defaults: { fontFamily: block.fontFamily || baseFontFamily, sizePt: block.fontSizePt || baseFontSizePt, rgb: [0, 0, 0] }
          });
          layout.lines.forEach((line, lIdx) => {
            if (cursorY > marginTop + 2 && cursorY + line.lineHeightPt > currentPage.contentBottomY) {
              startNewPage();
            }
            if (lIdx === 0) {
              pdfDoc.drawTextSpan(currentPage, marker, currentPage.marginLeft + markerXOffset, cursorY + line.maxFontPt * 0.84, {
                fontKey: resolveFontKey(block.fontFamily || baseFontFamily, false, false),
                sizePt: line.maxFontPt,
                rgb: [0, 0, 0]
              });
            }
            drawLaidOutLine(pdfDoc, currentPage, line, currentPage.marginLeft, cursorY, block.alignment || 'left');
            cursorY += line.lineHeightPt;
          });
          cursorY += 2.5;
        });
        cursorY += 3;
        break;
      }

      case 'identityTable': {
        const rows = Array.isArray(block.rows) ? block.rows : [];
        if (rows.length === 0) break;
        const indentX = 14;
        const usableW = currentPage.contentWidth - indentX;
        const colPcts = Array.isArray(block.colWidthsPct) && block.colWidthsPct.length >= 2
          ? block.colWidthsPct
          : [30, 70];
        const sum = (Number(colPcts[0]) || 30) + (Number(colPcts[1]) || 70);
        const w1 = usableW * ((Number(colPcts[0]) || 30) / sum);
        const w2 = usableW - w1;
        for (const r of rows) {
          const lLayout = layoutRichParagraph([{ text: String(r?.label ?? '') }], {
            maxWidthPt: w1 - 6,
            lineHeight: baseLineHeight,
            defaults: { fontFamily: baseFontFamily, sizePt: baseFontSizePt, rgb: [0, 0, 0] }
          });
          const vLayout = layoutRichParagraph([{ text: String(r?.value ?? '') }], {
            maxWidthPt: w2 - 6,
            lineHeight: baseLineHeight,
            defaults: { fontFamily: baseFontFamily, sizePt: baseFontSizePt, rgb: [0, 0, 0] }
          });
          const rowH = Math.max(lLayout.totalHeightPt, vLayout.totalHeightPt) + 2;
          ensureSpace(rowH);
          let ly = cursorY;
          for (const line of lLayout.lines) {
            drawLaidOutLine(pdfDoc, currentPage, line, currentPage.marginLeft + indentX, ly, 'left');
            ly += line.lineHeightPt;
          }
          let vy = cursorY;
          for (const line of vLayout.lines) {
            drawLaidOutLine(pdfDoc, currentPage, line, currentPage.marginLeft + indentX + w1, vy, 'left');
            vy += line.lineHeightPt;
          }
          cursorY += rowH;
        }
        cursorY += 5;
        break;
      }

      case 'table': {
        await renderRichTableBlock(block);
        break;
      }

      case 'letterSignature': {
        await renderSignatureBlock(block);
        break;
      }

      case 'image': {
        const src = block.src || block.dataUrl || '';
        const imgEntry = src ? await pdfDoc.registerImage(src, { preserveAlpha: true }) : null;
        if (!imgEntry) break;
        const maxW = currentPage.contentWidth;
        const targetW = Math.min(maxW, Math.max(cmToPt(1.5), block.widthCm ? cmToPt(block.widthCm) : cmToPt(9)));
        const targetH = block.heightCm
          ? Math.min(cmToPt(18), cmToPt(block.heightCm))
          : targetW * (imgEntry.height / Math.max(1, imgEntry.width));
        ensureSpace(targetH + (block.caption ? 20 : 8));
        let x = currentPage.marginLeft;
        const al = String(block.alignment || 'center').toLowerCase();
        if (al === 'center') x = currentPage.marginLeft + (maxW - targetW) / 2;
        else if (al === 'right') x = currentPage.marginLeft + maxW - targetW;
        pdfDoc.drawImage(currentPage, imgEntry, x, cursorY, targetW, targetH);
        if (block.border) {
          const borderRgb = [0.8, 0.84, 0.88];
          pdfDoc.drawVectorLine(currentPage, x, cursorY, x + targetW, cursorY, { widthPt: 0.75, rgb: borderRgb });
          pdfDoc.drawVectorLine(currentPage, x, cursorY + targetH, x + targetW, cursorY + targetH, { widthPt: 0.75, rgb: borderRgb });
          pdfDoc.drawVectorLine(currentPage, x, cursorY, x, cursorY + targetH, { widthPt: 0.75, rgb: borderRgb });
          pdfDoc.drawVectorLine(currentPage, x + targetW, cursorY, x + targetW, cursorY + targetH, { widthPt: 0.75, rgb: borderRgb });
        }
        cursorY += targetH + 4;
        if (block.caption) {
          drawParagraph([{ text: String(block.caption), italic: true, fontSizePt: 9.5, color: '#475569' }], {
            align: al === 'left' || al === 'right' ? al : 'center',
            spacingAfterPt: 6
          });
        } else {
          cursorY += 4;
        }
        break;
      }

      case 'divider': {
        ensureSpace(12);
        cursorY += 4;
        const x1 = currentPage.marginLeft;
        const x2 = x1 + currentPage.contentWidth;
        pdfDoc.drawVectorLine(currentPage, x1, cursorY, x2, cursorY, {
          widthPt: block.double ? 1.0 : 0.85,
          rgb: [0, 0, 0],
          style: block.double ? 'double' : 'solid'
        });
        cursorY += 8;
        break;
      }

      case 'blockquote':
      case 'callout': {
        const runs = Array.isArray(block.runs) && block.runs.length > 0 ? block.runs : [{ text: String(block.text || '') }];
        const pad = 8;
        const layout = layoutRichParagraph(runs, {
          maxWidthPt: currentPage.contentWidth - pad * 2 - 4,
          lineHeight: baseLineHeight,
          align: block.alignment || 'left',
          defaults: { fontFamily: baseFontFamily, sizePt: baseFontSizePt, rgb: [0.06, 0.09, 0.16] }
        });
        const boxH = layout.totalHeightPt + pad * 2;
        ensureSpace(boxH + 6);
        pdfDoc.drawFillRect(currentPage, currentPage.marginLeft, cursorY, currentPage.contentWidth, boxH, [0.95, 0.97, 0.99]);
        pdfDoc.drawFillRect(currentPage, currentPage.marginLeft, cursorY, 3, boxH, [0.15, 0.39, 0.92]);
        let y = cursorY + pad;
        for (const line of layout.lines) {
          drawLaidOutLine(pdfDoc, currentPage, line, currentPage.marginLeft + pad + 4, y, block.alignment || 'left');
          y += line.lineHeightPt;
        }
        cursorY += boxH + 6;
        break;
      }

      default:
        break;
    }
  }

  // Render helper: Letter Meta Recipient (2 columns)
  async function renderMetaRecipientBlock(mr) {
    const rawRows = Array.isArray(mr?.metaRows) && mr.metaRows.length > 0
      ? mr.metaRows
      : [
          ...(mr?.sifat ? [{ label: 'Sifat', value: String(mr.sifat) }] : []),
          ...(mr?.lampiran ? [{ label: 'Lampiran', value: String(mr.lampiran) }] : []),
          ...((mr?.perihal || mr?.hal) ? [{ label: 'Perihal', value: String(mr.perihal || mr.hal) }] : [])
        ];
    const metaRows = rawRows;
    const recipientLines = Array.isArray(mr?.recipientLines) ? mr.recipientLines : [];
    if (metaRows.length === 0 && recipientLines.length === 0) return;

    const totalW = currentPage.contentWidth;
    const leftW = totalW * 0.56;
    const rightW = totalW * 0.42;
    const rightX = currentPage.marginLeft + totalW - rightW;
    const labelW = Math.min(72, leftW * 0.32);

    let leftH = 0;
    const leftLaid = metaRows.map(r => {
      const lLay = layoutRichParagraph([{ text: String(r?.label || '') }], { maxWidthPt: labelW - 4, lineHeight: baseLineHeight, defaults: { fontFamily: baseFontFamily, sizePt: baseFontSizePt } });
      const vLay = layoutRichParagraph([{ text: `: ${String(r?.value || '').replace(/^:\s*/, '')}` }], { maxWidthPt: leftW - labelW - 4, lineHeight: baseLineHeight, defaults: { fontFamily: baseFontFamily, sizePt: baseFontSizePt } });
      const h = Math.max(lLay.totalHeightPt, vLay.totalHeightPt) + 1.5;
      leftH += h;
      return { lLay, vLay, h };
    });

    let rightH = 0;
    const rightLaid = recipientLines.map(ln => {
      const lay = layoutRichParagraph([{ text: String(ln || '') }], { maxWidthPt: rightW, lineHeight: baseLineHeight, defaults: { fontFamily: baseFontFamily, sizePt: baseFontSizePt } });
      rightH += lay.totalHeightPt + 1.5;
      return lay;
    });

    const totalH = Math.max(leftH, rightH);
    ensureSpace(totalH + 6);

    let ly = cursorY;
    for (const row of leftLaid) {
      let y1 = ly;
      for (const l of row.lLay.lines) { drawLaidOutLine(pdfDoc, currentPage, l, currentPage.marginLeft, y1, 'left'); y1 += l.lineHeightPt; }
      let y2 = ly;
      for (const l of row.vLay.lines) { drawLaidOutLine(pdfDoc, currentPage, l, currentPage.marginLeft + labelW, y2, 'left'); y2 += l.lineHeightPt; }
      ly += row.h;
    }

    let ry = cursorY;
    for (const lay of rightLaid) {
      for (const l of lay.lines) { drawLaidOutLine(pdfDoc, currentPage, l, rightX, ry, 'left'); ry += l.lineHeightPt; }
      ry += 1.5;
    }

    cursorY += totalH + 8;
  }

  // Render helper: Rich Table with colspan/rowspan, 6 presets, custom borders, repeat header, & true PDF vector strokes
  async function renderRichTableBlock(block) {
    const rawRows = (block.rows || []).map(normalizeRowEntry);
    if (rawRows.length === 0) return;

    const borderStyle = block.borderStyle || 'grid';
    const tableLine = ['solid', 'dashed', 'dotted', 'double'].includes(block.borderLine) ? block.borderLine : 'solid';
    const rawBwPx = Math.max(0.5, Math.min(4, Number(block.borderWidthPx) || 1));
    const tableWidthPt = tableLine === 'double'
      ? Math.max(0.55, Math.min(1.0, (rawBwPx * PX_TO_PT) / 2))
      : Math.max(0.65, rawBwPx * PX_TO_PT);
    const tableRgb = parseColorToRgb01(block.borderColor || '#000000', [0, 0, 0]) || [0, 0, 0];
    const headerShading = block.headerShading !== undefined ? Boolean(block.headerShading) : (borderStyle === 'grid' && block.headerRow !== false);
    const headerBold = block.headerBold !== false;
    const cellPadding = block.cellPadding || 'normal';
    const padV = cellPadding === 'compact' ? 2.5 : (cellPadding === 'relaxed' ? 6.5 : (borderStyle === 'none' ? 2.5 : 4.0));
    const padH = cellPadding === 'compact' ? 4.0 : (cellPadding === 'relaxed' ? 8.5 : (borderStyle === 'none' ? 4.0 : 5.5));

    const widthFactor = (Number(block.tableWidthPct) >= 30 && Number(block.tableWidthPct) < 100)
      ? Number(block.tableWidthPct) / 100
      : 1;
    const tblW = currentPage.contentWidth * widthFactor;
    let tblX = currentPage.marginLeft;
    if (block.tableAlign === 'center') tblX = currentPage.marginLeft + (currentPage.contentWidth - tblW) / 2;
    else if (block.tableAlign === 'right') tblX = currentPage.marginLeft + (currentPage.contentWidth - tblW);

    // 1. Build logical occupancy grid to resolve exact column count & positions
    const tblColWidths = Array.isArray(block.colWidthsPct) && block.colWidthsPct.length > 0
      ? block.colWidthsPct
      : (Array.isArray(block.colWidths) && block.colWidths.length > 0 ? block.colWidths : null);
    let numCols = tblColWidths ? tblColWidths.length : 0;
    const grid = [];
    const placedCells = []; // { cell, r, c, colspan, rowspan, isHeader }

    for (let r = 0; r < rawRows.length; r++) {
      grid[r] = grid[r] || [];
      const rowInfo = rawRows[r];
      const isHead = rowInfo.isHeader !== null ? rowInfo.isHeader : (r === 0 && block.headerRow !== false);
      const defaultAlign = isHead ? 'center' : 'left';
      let cPtr = 0;
      for (const rawCell of rowInfo.cells) {
        while (grid[r][cPtr]) cPtr++;
        const cell = normalizeCellEntry(rawCell, defaultAlign, isHead && headerBold);
        const item = { cell, r, c: cPtr, colspan: cell.colspan, rowspan: cell.rowspan, isHeader: isHead };
        placedCells.push(item);
        for (let dr = 0; dr < cell.rowspan; dr++) {
          grid[r + dr] = grid[r + dr] || [];
          for (let dc = 0; dc < cell.colspan; dc++) {
            grid[r + dr][cPtr + dc] = item;
          }
        }
        cPtr += cell.colspan;
        numCols = Math.max(numCols, cPtr);
      }
    }
    numCols = Math.max(1, numCols);

    const pcts = tblColWidths && tblColWidths.length === numCols
      ? tblColWidths.map(n => Math.max(1, Number(n) || 1))
      : Array.from({ length: numCols }, () => 100 / numCols);
    const pctSum = pcts.reduce((a, b) => a + b, 0) || 100;
    const colWidths = pcts.map(p => (p / pctSum) * tblW);
    const colX = [tblX];
    for (let c = 0; c < numCols; c++) colX.push(colX[c] + colWidths[c]);

    // 2. Measure every placed cell's content layout & prepare QR images if any
    const cellLayouts = new Map();
    const qrImgForTable = defaultQrDataUrl ? await pdfDoc.registerImage(defaultQrDataUrl, { preserveAlpha: false }) : null;

    for (const item of placedCells) {
      const spanW = colX[Math.min(numCols, item.c + item.colspan)] - colX[item.c];
      const innerW = Math.max(12, spanW - padH * 2);
      const paraLayouts = [];
      let contentH = 0;

      for (let pIdx = 0; pIdx < item.cell.paragraphs.length; pIdx++) {
        const p = item.cell.paragraphs[pIdx];
        if (p.qrSlot && qrImgForTable) {
          const qrSizePt = cmToPt(2.0);
          paraLayouts.push({ kind: 'qr', qrSizePt, align: p.align || 'center', caption: p.qrCaption || '' });
          contentH += qrSizePt + (p.qrCaption ? 12 : 4);
          continue;
        }
        const runs = Array.isArray(p.runs) && p.runs.length > 0
          ? p.runs.map(rn => ({
              ...rn,
              bold: rn.bold !== undefined ? rn.bold : p.bold,
              italic: rn.italic !== undefined ? rn.italic : p.italic,
              underline: rn.underline !== undefined ? rn.underline : p.underline,
              fontSizeHalfPt: rn.fontSizeHalfPt || p.fontSizeHalfPt
            }))
          : [{
              text: String(p.text ?? ''),
              bold: Boolean(p.bold),
              italic: Boolean(p.italic),
              underline: Boolean(p.underline),
              fontSizeHalfPt: p.fontSizeHalfPt
            }];
        const pLayout = layoutRichParagraph(runs, {
          maxWidthPt: innerW,
          lineHeight: baseLineHeight,
          align: p.align || 'left',
          defaults: { fontFamily: baseFontFamily, sizePt: baseFontSizePt, rgb: [0, 0, 0] }
        });
        const spBefore = p.spacingBefore ? Number(p.spacingBefore) * TWIPS_TO_PT : 0;
        const spAfter = p.spacingAfter !== undefined ? Number(p.spacingAfter) * TWIPS_TO_PT : (pIdx < item.cell.paragraphs.length - 1 ? 2 : 0);
        paraLayouts.push({ kind: 'text', layout: pLayout, align: p.align || 'left', spBefore, spAfter });
        contentH += spBefore + pLayout.totalHeightPt + spAfter;
      }

      cellLayouts.set(item, { spanW, innerW, paraLayouts, contentH });
    }

    // 3. Compute exact row heights (respecting minHeightPt & rowspan distribution)
    const numRows = rawRows.length;
    const rowHeights = rawRows.map(r => Math.max(baseFontSizePt * baseLineHeight + padV * 2, r.minHeightPt || 0));

    // Single-row cells first
    for (const item of placedCells) {
      if (item.rowspan === 1) {
        const needed = (cellLayouts.get(item)?.contentH || 0) + padV * 2;
        rowHeights[item.r] = Math.max(rowHeights[item.r], needed);
      }
    }
    // Multi-row rowspan cells
    for (const item of placedCells) {
      if (item.rowspan > 1) {
        const needed = (cellLayouts.get(item)?.contentH || 0) + padV * 2;
        const endR = Math.min(numRows, item.r + item.rowspan);
        let curSum = 0;
        for (let r = item.r; r < endR; r++) curSum += rowHeights[r];
        if (needed > curSum) {
          rowHeights[endR - 1] += (needed - curSum);
        }
      }
    }

    // 4. Determine header rows (for Repeat Header on page break) and safe split boundaries (where no rowspan crosses)
    const headerRowIndices = [];
    for (let r = 0; r < numRows; r++) {
      const isHead = rawRows[r].isHeader !== null ? rawRows[r].isHeader : (r === 0 && block.headerRow !== false);
      if (isHead && r === headerRowIndices.length) headerRowIndices.push(r);
      else break;
    }

    const canBreakBeforeRow = (r) => {
      if (r <= 0 || r >= numRows) return true;
      for (const item of placedCells) {
        if (item.r < r && item.r + item.rowspan > r) return false;
      }
      return true;
    };

    // Group rows into indivisible row-groups (so rowspan clusters stay together)
    const rowGroups = [];
    let gStart = 0;
    while (gStart < numRows) {
      let gEnd = gStart + 1;
      while (gEnd < numRows && !canBreakBeforeRow(gEnd)) gEnd++;
      let gH = 0;
      for (let r = gStart; r < gEnd; r++) gH += rowHeights[r];
      rowGroups.push({ start: gStart, end: gEnd, height: gH, isHeaderGroup: gEnd <= headerRowIndices.length });
      gStart = gEnd;
    }

    // Helper to render a slice of row indices on the current page
    const drawRowRangeOnCurrentPage = (rowIndices, { isFirstSlice = true, isLastSlice = true } = {}) => {
      if (rowIndices.length === 0) return;
      const sliceY = new Map();
      let yAcc = cursorY;
      for (const r of rowIndices) {
        sliceY.set(r, yAcc);
        yAcc += rowHeights[r];
      }
      const rowSet = new Set(rowIndices);
      const firstRowInSlice = rowIndices[0];
      const lastRowInSlice = rowIndices[rowIndices.length - 1];

      // Collect cells whose origin row is in this slice
      const sliceCells = placedCells.filter(it => rowSet.has(it.r));

      // Pass A: Cell Shading
      for (const item of sliceCells) {
        const y0 = sliceY.get(item.r);
        let h = 0;
        for (let r = item.r; r < Math.min(numRows, item.r + item.rowspan); r++) {
          if (rowSet.has(r)) h += rowHeights[r];
        }
        const x0 = colX[item.c];
        const w = colX[Math.min(numCols, item.c + item.colspan)] - x0;
        const shadeRgb = item.cell.shade
          ? parseColorToRgb01(item.cell.shade, null)
          : (item.isHeader && headerShading ? [0.945, 0.96, 0.975] : null);
        if (shadeRgb) {
          pdfDoc.drawFillRect(currentPage, x0, y0, w, h, shadeRgb);
        }
      }

      // Pass B: Cell Text & QR
      for (const item of sliceCells) {
        const y0 = sliceY.get(item.r);
        let h = 0;
        for (let r = item.r; r < Math.min(numRows, item.r + item.rowspan); r++) {
          if (rowSet.has(r)) h += rowHeights[r];
        }
        const x0 = colX[item.c];
        const info = cellLayouts.get(item);
        if (!info) continue;

        let textY = y0 + padV;
        const vAl = String(item.cell.vAlign || 'top').toLowerCase();
        if (vAl === 'center' || vAl === 'middle') {
          textY = y0 + Math.max(padV, (h - info.contentH) / 2);
        } else if (vAl === 'bottom') {
          textY = y0 + Math.max(padV, h - info.contentH - padV);
        }

        for (const pl of info.paraLayouts) {
          if (pl.kind === 'qr' && qrImgForTable) {
            const qx = pl.align === 'left'
              ? x0 + padH
              : (pl.align === 'right' ? x0 + info.spanW - padH - pl.qrSizePt : x0 + (info.spanW - pl.qrSizePt) / 2);
            pdfDoc.drawImage(currentPage, qrImgForTable, qx, textY, pl.qrSizePt, pl.qrSizePt);
            textY += pl.qrSizePt + 3;
            if (pl.caption) {
              const capLay = layoutRichParagraph([{ text: pl.caption, italic: true, fontSizePt: 7.5, color: '#166534' }], {
                maxWidthPt: info.innerW,
                lineHeight: 1.15,
                align: pl.align
              });
              for (const cl of capLay.lines) {
                drawLaidOutLine(pdfDoc, currentPage, cl, x0 + padH, textY, pl.align);
                textY += cl.lineHeightPt;
              }
            }
            continue;
          }
          textY += pl.spBefore;
          for (const ln of pl.layout.lines) {
            drawLaidOutLine(pdfDoc, currentPage, ln, x0 + padH, textY, pl.align);
            textY += ln.lineHeightPt;
          }
          textY += pl.spAfter;
        }
      }

      // Pass C: Deduplicated True PDF Vector Stroke Borders (`m l S`)
      const drawnEdges = new Map();
      const addEdge = (x1, y1, x2, y2, spec) => {
        if (!spec || spec.style === 'none' || spec.widthPt <= 0) return;
        const key = `${Math.round(x1 * 2)},${Math.round(y1 * 2)},${Math.round(x2 * 2)},${Math.round(y2 * 2)}`;
        const prev = drawnEdges.get(key);
        // Stronger border (double or thicker) wins over weaker border on shared edges
        if (!prev || spec.style === 'double' || spec.widthPt > prev.widthPt) {
          drawnEdges.set(key, { x1, y1, x2, y2, spec });
        }
      };

      for (const item of sliceCells) {
        const y0 = sliceY.get(item.r);
        let h = 0;
        let lastR = item.r;
        for (let r = item.r; r < Math.min(numRows, item.r + item.rowspan); r++) {
          if (rowSet.has(r)) { h += rowHeights[r]; lastR = r; }
        }
        const x0 = colX[item.c];
        const x1 = colX[Math.min(numCols, item.c + item.colspan)];
        const y1 = y0 + h;

        const edgeCtx = {
          borderStyle,
          tableLine,
          tableWidthPt,
          tableRgb,
          isFirstRow: isFirstSlice && item.r === firstRowInSlice,
          isLastRow: isLastSlice && lastR === lastRowInSlice,
          isFirstCol: item.c === 0,
          isLastCol: item.c + item.colspan >= numCols,
          isHeader: item.isHeader,
          cellBorders: item.cell.borders
        };

        addEdge(x0, y0, x1, y0, resolveCellEdgeBorder('top', edgeCtx));
        addEdge(x0, y1, x1, y1, resolveCellEdgeBorder('bottom', edgeCtx));
        addEdge(x0, y0, x0, y1, resolveCellEdgeBorder('left', edgeCtx));
        addEdge(x1, y0, x1, y1, resolveCellEdgeBorder('right', edgeCtx));
      }

      for (const edge of drawnEdges.values()) {
        pdfDoc.drawVectorLine(currentPage, edge.x1, edge.y1, edge.x2, edge.y2, edge.spec);
      }

      cursorY = yAcc;
    };

    // 5. Paginate rowGroups across pages with automatic Repeat Header Row
    const headerHeight = headerRowIndices.reduce((s, r) => s + rowHeights[r], 0);
    let currentSlice = [];
    let currentSliceH = 0;
    let sliceIndex = 0;

    // Ensure at least header + first body group fit on starting page, else break cleanly before table
    const firstNonHeaderGroup = rowGroups.find(g => !g.isHeaderGroup);
    const minStartH = headerHeight + (firstNonHeaderGroup ? firstNonHeaderGroup.height : 0);
    if (cursorY > marginTop + 2 && cursorY + minStartH > currentPage.contentBottomY && minStartH <= (currentPage.contentBottomY - marginTop)) {
      startNewPage();
    }

    for (let gIdx = 0; gIdx < rowGroups.length; gIdx++) {
      const grp = rowGroups[gIdx];
      const willOverflow = currentSlice.length > 0 && (cursorY + currentSliceH + grp.height > currentPage.contentBottomY);
      if (willOverflow) {
        drawRowRangeOnCurrentPage(currentSlice, { isFirstSlice: sliceIndex === 0, isLastSlice: false });
        sliceIndex++;
        startNewPage();
        currentSlice = [];
        currentSliceH = 0;
        // Repeat table headers on new page!
        if (headerRowIndices.length > 0 && !grp.isHeaderGroup) {
          currentSlice.push(...headerRowIndices);
          currentSliceH += headerHeight;
        }
      }
      for (let r = grp.start; r < grp.end; r++) currentSlice.push(r);
      currentSliceH += grp.height;
    }

    if (currentSlice.length > 0) {
      drawRowRangeOnCurrentPage(currentSlice, { isFirstSlice: sliceIndex === 0, isLastSlice: true });
    }
    cursorY += 6;
  }

  // Render helper: Signature Block (1 or 2 columns, Admin TTD, Kepsek TTD, QR, Keep-with-Next)
  async function renderSignatureBlock(sig) {
    const showLeft = Boolean(sig.showLeftAdminSig);
    const showRight = sig.showRightKepsekSig !== false;
    const sigMode = sig.signatureMode || 'manual';
    const skipInlineQrForCustomFloat = Boolean(floatingQrPlacement?.customPositioned && shouldDrawFloatingQr);
    const qrSrc = (!skipInlineQrForCustomFloat && sigMode === 'qr') ? (sig.qrImage || defaultQrDataUrl) : '';
    const leftSigSrc = (showLeft && sig.useAdminSigImage !== false) ? (sig.leftSignatureImage || '') : '';
    const rightSigSrc = sigMode === 'digital' ? (sig.rightSignatureImage || '') : '';

    const [qrImg, leftSigImg, rightSigImg] = await Promise.all([
      qrSrc ? pdfDoc.registerImage(qrSrc, { preserveAlpha: false }) : Promise.resolve(null),
      leftSigSrc ? pdfDoc.registerImage(leftSigSrc, { preserveAlpha: true }) : Promise.resolve(null),
      rightSigSrc ? pdfDoc.registerImage(rightSigSrc, { preserveAlpha: true }) : Promise.resolve(null)
    ]);

    const qrSizePt = cmToPt(Number(sig.qrSizeCm) || 2.2);
    const adminSigH = leftSigImg ? cmToPt(Number(sig.adminSigSizeCm) || 1.9) : 0;
    const kepsekSigH = rightSigImg ? cmToPt(Number(sig.kepsekSigSizeCm) || 1.9) : 0;

    // Jika dokumen memakai Floating QR pada halaman tanda tangan ini, sediakan ruang celah yang memadai
    // agar QR mengambang tidak terhimpit ke 44pt dan menimpa nama/NIP penandatangan.
    let floatingReserveH = 0;
    const targetQrPageIdx = Math.max(0, Number(floatingQrPlacement?.pageIndex) || 0);
    const sigMayHostFloatingQr = Boolean(
      (sigMode === 'manual' || skipInlineQrForCustomFloat) &&
      shouldDrawFloatingQr &&
      (totalSigBlocks <= 1 || currentPage.docPageIdx === targetQrPageIdx || currentPage.docPageIdx + 1 === targetQrPageIdx)
    );
    if (sigMayHostFloatingQr) {
      const domAnchor = floatingQrPlacement?.domAnchor || null;
      const explicitPt = (Number(floatingQrPlacement?.sizePx) || 94) * PX_TO_PT;
      const fqrSizePt = floatingQrPlacement?.customPositioned
        ? Math.max(36, Math.min(140, Number(domAnchor?.qrSizePt) > 0 ? Number(domAnchor.qrSizePt) : explicitPt))
        : Math.max(57, Math.min(140, Math.max(Number(domAnchor?.qrSizePt) || 0, explicitPt)));
      const capPad = floatingQrPlacement?.showCaption !== false ? 15 : 8;
      const domGapH = (domAnchor?.inGapBetween && Number(domAnchor.gapHeightPt) > 0)
        ? Math.min(165, Number(domAnchor.gapHeightPt))
        : 0;
      floatingReserveH = Math.max(76, Math.min(165, Math.max(fqrSizePt + capPad + 12, domGapH)));
    }

    const midSpaceH = Math.max(44, qrImg ? (qrSizePt + 14) : 0, adminSigH + 6, kepsekSigH + 6, floatingReserveH);
    const estimatedTotalH = baseFontSizePt * 5.2 + midSpaceH + 14;

    // Keep-with-Next: jangan pernah membelah blok tanda tangan ke 2 halaman
    ensureSpace(estimatedTotalH);
    cursorY += 8;

    const totalW = currentPage.contentWidth;
    const hasCustomGap = Number.isFinite(Number(sig.sigGapPct));
    const hasCustomLeft = Number.isFinite(Number(sig.leftColPct));
    let leftColW = totalW * 0.45;
    let rightColW = totalW * (showLeft ? 0.45 : 0.44);
    if (showLeft) {
      if (hasCustomLeft || hasCustomGap) {
        const lp = hasCustomLeft ? Math.max(26, Math.min(50, Number(sig.leftColPct))) : 38;
        const gp = hasCustomGap ? Math.min(Math.max(0, Number(sig.sigGapPct)), Math.max(0, 72 - lp)) : 18;
        const rp = Math.max(28, 100 - lp - gp);
        leftColW = totalW * (lp / 100);
        rightColW = totalW * (rp / 100);
      }
    } else if (hasCustomLeft || hasCustomGap) {
      const lp = hasCustomLeft
        ? Math.max(42, Math.min(68, Number(sig.leftColPct)))
        : Math.max(42, Math.min(68, 42 + Number(sig.sigGapPct)));
      const rp = Math.max(30, 100 - lp);
      leftColW = totalW * (lp / 100);
      rightColW = totalW * (rp / 100);
    }
    const rightColX = currentPage.marginLeft + totalW - rightColW;
    const leftColX = currentPage.marginLeft;

    const drawColLines = (colX, colW, startY, align, linesArr) => {
      let y = startY;
      for (const spec of linesArr) {
        if (!spec || !spec.text) continue;
        const lay = layoutRichParagraph([{ text: spec.text, bold: spec.bold, underline: spec.underline, italic: spec.italic, fontSizePt: spec.sizePt || baseFontSizePt, color: spec.color }], {
          maxWidthPt: colW,
          lineHeight: 1.15,
          align,
          defaults: { fontFamily: baseFontFamily, sizePt: baseFontSizePt }
        });
        for (const l of lay.lines) {
          drawLaidOutLine(pdfDoc, currentPage, l, colX, y, align);
          y += l.lineHeightPt;
        }
      }
      return y;
    };

    const topY = cursorY;
    const dateLine = [sig.city, sig.date].filter(Boolean).join(', ');
    let rightTopEnd = topY;
    if (showRight) {
      rightTopEnd = drawColLines(rightColX, rightColW, topY, 'left', [
        { text: dateLine },
        { text: sig.title || 'Kepala Sekolah,' }
      ]);
    }

    let leftTopEnd = topY;
    if (showLeft) {
      leftTopEnd = drawColLines(leftColX, leftColW, topY, 'center', [
        { text: sig.leftLead || '' },
        { text: sig.leftTitle || 'Administrasi Keuangan,' }
      ]);
    }

    const mediaTopY = Math.max(rightTopEnd, leftTopEnd) + 4;

    if (showLeft && leftSigImg) {
      const aspect = leftSigImg.width / Math.max(1, leftSigImg.height);
      const drawH = adminSigH;
      const drawW = Math.min(leftColW * 0.85, drawH * aspect);
      pdfDoc.drawImage(currentPage, leftSigImg, leftColX + (leftColW - drawW) / 2, mediaTopY, drawW, drawH);
    }

    if (showRight && qrImg) {
      pdfDoc.drawImage(currentPage, qrImg, rightColX, mediaTopY, qrSizePt, qrSizePt);
      const capText = sig.qrCaption || buildQrCaptionLines({
        signerRole: sig.signerRole || 'kepala_sekolah',
        school,
        signerName: sig.name
      }).line1;
      if (capText) {
        drawColLines(rightColX, rightColW, mediaTopY + qrSizePt + 2, 'left', [
          { text: capText, italic: true, sizePt: 8, color: '#166534' }
        ]);
      }
    } else if (showRight && rightSigImg) {
      const aspect = rightSigImg.width / Math.max(1, rightSigImg.height);
      const drawH = kepsekSigH;
      const drawW = Math.min(rightColW * 0.85, drawH * aspect);
      pdfDoc.drawImage(currentPage, rightSigImg, rightColX, mediaTopY, drawW, drawH);
    }

    const nameTopY = mediaTopY + midSpaceH;
    const nipText = formatSignerNipLine(sig.nip);
    let rightBottomEnd = nameTopY;
    if (showRight) {
      rightBottomEnd = drawColLines(rightColX, rightColW, nameTopY, 'left', [
        { text: sig.name || '', bold: true, underline: true },
        { text: nipText }
      ]);
      if (Array.isArray(currentPage.signatureGaps)) {
        currentPage.signatureGaps.push({
          x: rightColX,
          width: rightColW,
          gapTop: rightTopEnd + 2,
          gapBottom: nameTopY,
          title: sig.title || '',
          name: sig.name || ''
        });
      }
    }

    let leftBottomEnd = nameTopY;
    if (showLeft) {
      leftBottomEnd = drawColLines(leftColX, leftColW, nameTopY, 'center', [
        { text: sig.leftName || '', bold: true, underline: true }
      ]);
    }

    cursorY = Math.max(rightBottomEnd, leftBottomEnd) + 8;
  }

  // 6. Floating QR Overlay (presisi terkunci ke jangkar teks DOM kanvas / celah TTD agar tidak pernah bergeser)
  const normalizeAnchorText = (s) => String(s || '').replace(/\s+/g, ' ').trim().toLowerCase();
  const findBestAnchorLineOnPage = (pg, anchorRef, fallbackYPct = 68) => {
    if (!pg || !Array.isArray(pg.textLines) || pg.textLines.length === 0 || !anchorRef?.text) return null;
    const target = normalizeAnchorText(anchorRef.text);
    if (!target) return null;
    const targetWords = target.split(/[^a-z0-9]+/i).filter(w => w.length >= 2);
    const printableW = Math.max(1, pg.contentWidth);
    const printableH = Math.max(1, pg.ptH - pg.marginTop - pg.marginBottom);

    let best = null;
    let bestScore = -Infinity;
    for (const ln of pg.textLines) {
      const cand = ln.normLower || normalizeAnchorText(ln.text);
      if (!cand) continue;
      let textScore = 0;
      if (cand === target) {
        textScore = 100;
      } else {
        const minLen = Math.min(cand.length, target.length);
        const maxLen = Math.max(cand.length, target.length);
        if (minLen >= 5 && (cand.includes(target) || target.includes(cand))) {
          textScore = 76 + (minLen / Math.max(1, maxLen)) * 18;
        } else if (targetWords.length >= 2) {
          const candWords = new Set(cand.split(/[^a-z0-9]+/i).filter(w => w.length >= 2));
          if (candWords.size > 0) {
            let hits = 0;
            for (const w of targetWords) {
              if (candWords.has(w)) hits++;
            }
            const overlap = hits / Math.max(targetWords.length, candWords.size);
            if (overlap >= 0.6) textScore = 52 + overlap * 24;
          }
        }
      }
      if (textScore <= 0) continue;

      const lnXPct = ((ln.xLeft - pg.marginLeft) / printableW) * 100;
      const lnYPct = ((ln.yTop - pg.marginTop) / printableH) * 100;
      const dxPen = Number.isFinite(anchorRef.lineXPct)
        ? Math.min(35, Math.abs(lnXPct - anchorRef.lineXPct) * 0.7)
        : 0;
      const dyPen = Number.isFinite(anchorRef.lineYPct)
        ? Math.min(20, Math.abs(lnYPct - anchorRef.lineYPct) * 0.25)
        : Math.min(15, Math.abs(lnYPct - fallbackYPct) * 0.2);

      const score = textScore - dxPen - dyPen;
      if (score > bestScore) {
        bestScore = score;
        best = ln;
      }
    }
    return bestScore >= 35 ? best : null;
  };

  const resolveFloatingQrPdfCoords = (targetIdx) => {
    const basePage = docPages[targetIdx];
    const showCaption = floatingQrPlacement.showCaption !== false;
    const capH = showCaption ? 11.5 : 0;
    const domAnchor = floatingQrPlacement.domAnchor && typeof floatingQrPlacement.domAnchor === 'object'
      ? floatingQrPlacement.domAnchor
      : null;
    const explicitSizePt = (Number(floatingQrPlacement.sizePx) || 94) * PX_TO_PT;
    const baseQrSizePt = floatingQrPlacement.customPositioned
      ? Math.max(36, Math.min(140, Number(domAnchor?.qrSizePt) > 0 ? Number(domAnchor.qrSizePt) : explicitSizePt))
      : Math.max(57, Math.min(140, Math.max(Number(domAnchor?.qrSizePt) || 0, explicitSizePt)));
    const xPct = Math.max(-10, Math.min(95, Number(floatingQrPlacement.xPct) || 68));
    const yPct = Math.max(-5, Math.min(95, Number(floatingQrPlacement.yPct) || 72));

    const clampCoords = (pg, rawX, rawY, sz) => ({
      page: pg,
      qx: Math.max(8, Math.min(pg.ptW - sz - 8, rawX)),
      qy: Math.max(8, Math.min(pg.ptH - sz - capH - 8, rawY)),
      qrSizePt: sz
    });

    // 1. Coba kunci presisi ke jangkar teks DOM (prioritas halaman target, lalu halaman terdekat bila paginasi bergeser)
    if (domAnchor) {
      const pageOrder = [targetIdx];
      for (let d = 1; d < docPages.length; d++) {
        if (targetIdx + d < docPages.length) pageOrder.push(targetIdx + d);
        if (targetIdx - d >= 0) pageOrder.push(targetIdx - d);
      }

      for (const pIdx of pageOrder) {
        const pg = docPages[pIdx];
        const aboveLine = domAnchor.anchorAbove ? findBestAnchorLineOnPage(pg, domAnchor.anchorAbove, yPct) : null;
        const belowLine = domAnchor.anchorBelow ? findBestAnchorLineOnPage(pg, domAnchor.anchorBelow, yPct) : null;
        const overlapLine = domAnchor.anchorOverlap ? findBestAnchorLineOnPage(pg, domAnchor.anchorOverlap, yPct) : null;

        const fitInsideGap = (gapTop, gapBottom, xPos, ratioPref = 0.5) => {
          const availGap = gapBottom - gapTop;
          const pad = 3.0;
          let effSize = baseQrSizePt;
          let qyRaw;
          if (availGap >= effSize + capH + pad * 2) {
            const freeY = availGap - (effSize + capH) - pad * 2;
            const ratio = Math.max(0, Math.min(1, Number.isFinite(Number(ratioPref)) ? Number(ratioPref) : 0.5));
            qyRaw = gapTop + pad + freeY * ratio;
          } else if (availGap >= 48 + capH + 4) {
            effSize = Math.max(48, availGap - capH - 5);
            qyRaw = gapTop + (availGap - effSize - capH) / 2;
          } else {
            qyRaw = gapTop + (availGap - effSize - capH) / 2;
          }
          return clampCoords(pg, xPos, qyRaw, effSize);
        };

        // Case A: QR berada rapi di dalam celah kosong antara baris atas & baris bawah (mis. Kepala Sekolah <-> Nama Kepsek)
        if (domAnchor.inGapBetween && aboveLine && belowLine && belowLine.yTop >= aboveLine.yBottom - 2) {
          const xAbove = aboveLine.xLeft + (Number(domAnchor.anchorAbove.deltaXPt) || 0);
          const xBelow = belowLine.xLeft + (Number(domAnchor.anchorBelow.deltaXPt) || 0);
          const qxRaw = Math.abs(aboveLine.xLeft - belowLine.xLeft) <= 14 ? (xAbove + xBelow) / 2 : xAbove;
          return fitInsideGap(aboveLine.yBottom, belowLine.yTop, qxRaw, domAnchor.gapRatioY);
        }

        // Case B: User sengaja menumpuk QR di atas/belakang teks tertentu — namun jika mode front & >50% QR
        // berada di atas garis nama (hanya menyerempet leading teks di kanvas), arahkan rapi ke celah TTD di atasnya
        if (overlapLine) {
          const dX = Number(domAnchor.anchorOverlap.deltaXPt) || 0;
          const dY = Number(domAnchor.anchorOverlap.deltaYPt) || 0;
          const qxRaw = overlapLine.xLeft + dX;
          const isGrazingFromAbove = floatingQrPlacement.layer !== 'behind' && dY < -(baseQrSizePt * 0.5);
          if (isGrazingFromAbove && Array.isArray(pg.signatureGaps)) {
            const matchingGap = pg.signatureGaps.find(g =>
              Math.abs(g.gapBottom - overlapLine.yTop) <= 16 &&
              overlapLine.xLeft >= g.x - 16 &&
              overlapLine.xLeft <= g.x + g.width + 16
            );
            if (matchingGap && (matchingGap.gapBottom - matchingGap.gapTop) >= 28) {
              return fitInsideGap(matchingGap.gapTop, matchingGap.gapBottom, qxRaw, 0.5);
            }
          }
          const qyRaw = overlapLine.yTop + dY;
          return clampCoords(pg, qxRaw, qyRaw, baseQrSizePt);
        }

        // Case C: Hanya salah satu jangkar atas atau bawah yang cocok
        if (aboveLine) {
          const qxRaw = aboveLine.xLeft + (Number(domAnchor.anchorAbove.deltaXPt) || 0);
          const qyRaw = aboveLine.yBottom + (Number(domAnchor.anchorAbove.deltaYPt) || 4);
          if (floatingQrPlacement.layer !== 'behind' && Array.isArray(pg.signatureGaps)) {
            const matchingGap = pg.signatureGaps.find(g =>
              Math.abs(g.gapTop - aboveLine.yBottom) <= 16 &&
              aboveLine.xLeft >= g.x - 16 &&
              aboveLine.xLeft <= g.x + g.width + 16
            );
            if (matchingGap && qyRaw + baseQrSizePt + capH > matchingGap.gapBottom - 2) {
              return fitInsideGap(matchingGap.gapTop, matchingGap.gapBottom, qxRaw, 0.5);
            }
          }
          return clampCoords(pg, qxRaw, qyRaw, baseQrSizePt);
        }
        if (belowLine) {
          const qxRaw = belowLine.xLeft + (Number(domAnchor.anchorBelow.deltaXPt) || 0);
          const qyRaw = belowLine.yTop - (Number(domAnchor.anchorBelow.deltaBottomToTopPt) || 4) - baseQrSizePt;
          if (floatingQrPlacement.layer !== 'behind' && Array.isArray(pg.signatureGaps)) {
            const matchingGap = pg.signatureGaps.find(g =>
              Math.abs(g.gapBottom - belowLine.yTop) <= 16 &&
              belowLine.xLeft >= g.x - 16 &&
              belowLine.xLeft <= g.x + g.width + 16
            );
            if (matchingGap && qyRaw < matchingGap.gapTop + 2) {
              return fitInsideGap(matchingGap.gapTop, matchingGap.gapBottom, qxRaw, 0.5);
            }
          }
          return clampCoords(pg, qxRaw, qyRaw, baseQrSizePt);
        }
      }
    }

    // 2. Fallback cerdas tanpa DOM (mis. unduh PDF dari arsip Surat Keluar) untuk penempatan otomatis:
    // kunci rapi ke celah blok letterSignature agar tidak meleset menimpa nama
    if (!floatingQrPlacement.customPositioned) {
      const gapPage = (basePage.signatureGaps?.length > 0)
        ? basePage
        : [...docPages].reverse().find(pg => pg.signatureGaps?.length > 0);
      if (gapPage) {
        const g = gapPage.signatureGaps[gapPage.signatureGaps.length - 1];
        const availGap = Math.max(0, g.gapBottom - g.gapTop);
        const effSize = availGap >= 48 + capH + 4
          ? Math.min(baseQrSizePt, Math.max(48, availGap - capH - 4))
          : baseQrSizePt;
        const qxRaw = g.x + Math.min(12, Math.max(0, (g.width - effSize) * 0.12));
        const qyRaw = g.gapTop + Math.max(2, (availGap - effSize - capH) / 2);
        return clampCoords(gapPage, qxRaw, qyRaw, effSize);
      }
    }

    // 3. Fallback koordinat persentase murni
    const printableW = basePage.contentWidth;
    const printableH = basePage.ptH - basePage.marginTop - basePage.marginBottom;
    const qxRaw = basePage.marginLeft + (printableW * xPct) / 100;
    const qyRaw = basePage.marginTop + (printableH * yPct) / 100;
    return clampCoords(basePage, qxRaw, qyRaw, baseQrSizePt);
  };

  if (shouldDrawFloatingQr) {
    const qrImg = await pdfDoc.registerImage(defaultQrDataUrl, { preserveAlpha: false });
    if (qrImg && docPages.length > 0) {
      const targetIdx = Math.max(0, Math.min(docPages.length - 1, Number(floatingQrPlacement.pageIndex) || 0));
      const resolved = resolveFloatingQrPdfCoords(targetIdx);
      const targetPage = resolved.page;
      const qrSizePt = resolved.qrSizePt;
      const qx = resolved.qx;
      const qy = resolved.qy;
      const layer = floatingQrPlacement.layer === 'behind' ? 'behind' : 'front';
      pdfDoc.drawImage(targetPage, qrImg, qx, qy, qrSizePt, qrSizePt, layer);
      if (floatingQrPlacement.showCaption !== false) {
        const cap = buildQrCaptionLines({
          signerRole: options.signerRole || letterData.signerRole || 'kepala_sekolah',
          school,
          signerName: options.signerName || ''
        }).line1;
        const capFontKey = resolveFontKey(baseFontFamily, false, true);
        const capSizePt = 7.2;
        const capW = measureTextWidthPt(cap, capFontKey, capSizePt);
        const capX = Math.max(8, Math.min(targetPage.ptW - capW - 8, qx + (qrSizePt - capW) / 2));
        pdfDoc.drawTextSpan(targetPage, cap, capX, qy + qrSizePt + 8.5, {
          fontKey: capFontKey,
          sizePt: capSizePt,
          rgb: [0.086, 0.396, 0.204]
        }, layer);
      }
    }
  }

  // 7. Page Numbers, Custom Header/Footer & Watermark
  const hf = opts.headerFooter || docModel.headerFooter || docModel.pageSetup?.headerFooter || letterData.options?.headerFooter || null;
  const wm = opts.watermark || docModel.watermark || docModel.pageSetup?.watermark || letterData.options?.watermark || null;

  if (wm?.enabled && String(wm.text || '').trim()) {
    const wmRgb = parseColorToRgb01(wm.color || '#64748B', [0.39, 0.45, 0.55]) || [0.39, 0.45, 0.55];
    const wmFont = resolveFontKey('Arial', true, false);
    docPages.forEach((pg) => {
      pdfDoc.drawWatermarkText(pg, String(wm.text).trim(), {
        fontKey: wmFont,
        sizePt: 58,
        rgb: wmRgb,
        opacity: wm.opacity ?? 0.16
      });
    });
  }

  const hfFontKey = resolveFontKey(baseFontFamily, false, false);
  const hfSizePt = 9;
  const hfRgb = [0.28, 0.34, 0.42];
  const headerStr = String(hf?.headerText || '').trim();
  const footerStr = String(hf?.footerText || '').trim();
  const showHfFirst = hf?.showOnFirstPage !== false;

  if (headerStr || footerStr) {
    docPages.forEach((pg, idx) => {
      if (idx === 0 && !showHfFirst) return;
      if (headerStr) {
        const hw = measureTextWidthPt(headerStr, hfFontKey, hfSizePt);
        const hAl = String(hf?.headerAlign || 'right').toLowerCase();
        let hx = pg.marginLeft;
        if (hAl === 'center') hx = pg.marginLeft + (pg.contentWidth - hw) / 2;
        else if (hAl === 'right') hx = pg.ptW - pg.marginRight - hw - (pageNumberPos === 'top-right' ? 28 : 0);
        const hy = Math.max(18, pg.marginTop * 0.55);
        pdfDoc.drawTextSpan(pg, headerStr, hx, hy, { fontKey: hfFontKey, sizePt: hfSizePt, rgb: hfRgb });
      }
      if (footerStr) {
        const fw = measureTextWidthPt(footerStr, hfFontKey, hfSizePt);
        const fAl = String(hf?.footerAlign || 'left').toLowerCase();
        let fx = pg.marginLeft;
        if (fAl === 'center') fx = pg.marginLeft + (pg.contentWidth - fw) / 2;
        else if (fAl === 'right') fx = pg.ptW - pg.marginRight - fw - (pageNumberPos === 'bottom-right' ? 28 : 0);
        const fy = pg.ptH - Math.max(16, pg.marginBottom * 0.48);
        pdfDoc.drawTextSpan(pg, footerStr, fx, fy, { fontKey: hfFontKey, sizePt: hfSizePt, rgb: hfRgb });
      }
    });
  }

  if (pageNumberPos && pageNumberPos !== 'none') {
    const startAt = Math.max(1, parseInt(pnObj?.startAt || 1, 10) || 1);
    const numFmt = String(pnObj?.format || 'decimal').toLowerCase();
    docPages.forEach((pg, idx) => {
      const pageNumVal = startAt + idx;
      const numLabel = numFmt === 'lowerroman' || numFmt === 'lower-roman'
        ? toRoman(pageNumVal).toLowerCase()
        : (numFmt === 'upperroman' || numFmt === 'upper-roman'
            ? toRoman(pageNumVal)
            : String(pageNumVal));
      const fontKey = resolveFontKey(baseFontFamily, false, false);
      const numW = measureTextWidthPt(numLabel, fontKey, 10);
      let nx = pg.marginLeft + (pg.contentWidth - numW) / 2;
      let ny = pg.ptH - pg.marginBottom * 0.48;
      if (pageNumberPos === 'top-right') {
        nx = pg.ptW - pg.marginRight - numW;
        ny = pg.marginTop * 0.55;
      } else if (pageNumberPos === 'bottom-right') {
        nx = pg.ptW - pg.marginRight - numW;
      }
      pdfDoc.drawTextSpan(pg, numLabel, nx, ny, { fontKey, sizePt: 10, rgb: [0.2, 0.25, 0.33] });
    });
  }

  return docPages.length;
}

/**
 * Menghasilkan berkas PDF Vektor Murni dari satu `DocumentModel`.
 * @param {object} docModel
 * @param {object} options - { outputType: 'blob'|'uint8array', paperSize, orientation, margins, fontFamily, fontSize, lineHeight, qrDataUrl, qrPlacement, signatureMode, schoolProfile }
 */
export async function renderDocModelToVectorPdf(docModel, options = {}) {
  const pdfDoc = new VectorPdfDocument();
  await renderSingleDocModelIntoPdf(pdfDoc, docModel, options);
  const bytes = await pdfDoc.toBytes();
  const outputType = options.outputType || 'blob';
  return {
    data: outputType === 'uint8array' ? bytes : new Blob([bytes], { type: 'application/pdf' }),
    bytes,
    pageCount: pdfDoc.pages.length,
    sizeBytes: bytes.length,
    vector: true
  };
}

/**
 * Menghasilkan berkas PDF Vektor Murni gabungan dari banyak `DocumentModel` (Mail Merge massal).
 * Gambar Kop Surat & TTD Admin otomatis dideduplikasi di tabel XObject PDF sehingga 150 halaman tetap ringan!
 */
export async function renderBatchDocModelsToVectorPdf(entries = [], {
  outputType = 'blob',
  onProgress = null
} = {}) {
  const list = Array.isArray(entries) ? entries.filter(Boolean) : [];
  if (list.length === 0) {
    throw new Error('Tidak ada dokumen valid untuk disusun menjadi PDF vektor.');
  }
  const pdfDoc = new VectorPdfDocument();
  for (let i = 0; i < list.length; i++) {
    const item = list[i];
    const model = item.docModel || item;
    const itemOpts = item.options || {};
    await renderSingleDocModelIntoPdf(pdfDoc, model, itemOpts);
    if (typeof onProgress === 'function') {
      onProgress({ done: i + 1, total: list.length, pagesSoFar: pdfDoc.pages.length });
    }
    if (i % 8 === 7 && typeof setTimeout === 'function') {
      await new Promise(r => setTimeout(r, 0));
    }
  }
  const bytes = await pdfDoc.toBytes();
  return {
    data: outputType === 'uint8array' ? bytes : new Blob([bytes], { type: 'application/pdf' }),
    bytes,
    pageCount: pdfDoc.pages.length,
    sizeBytes: bytes.length,
    vector: true
  };
}
