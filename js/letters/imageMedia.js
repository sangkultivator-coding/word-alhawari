/**
 * Shared client-side image compression, clipboard extraction, and dimension helpers
 * used across AI Chat attachments, Word Pro, and Lembar Kerja.
 */

import { sanitizeSvgKopDataUrl } from './defaultKop.js';

export const DOC_PRINTABLE_WIDTH_CM = 16.2;
export const IMAGE_MAX_DIMENSION_PX = 1400;

export function roundNum(val, decimals = 2) {
  const factor = 10 ** decimals;
  return Math.round(Number(val || 0) * factor) / factor;
}

export function isSupportedImageDataUrl(src = '') {
  return /^data:image\/(?:png|jpe?g|gif|webp|bmp|svg\+xml);(?:base64|charset=[^;,]+),/i.test(String(src || '').trim());
}

const rasterSvgCache = new Map();
const pdfRasterCache = new Map();

function decodeSvgDataUrlToXml(src = '') {
  const commaIdx = src.indexOf(',');
  if (commaIdx === -1) return '';
  const meta = src.slice(0, commaIdx).toLowerCase();
  const payload = src.slice(commaIdx + 1);
  if (meta.includes(';base64')) {
    try {
      if (typeof atob === 'function') return atob(payload.replace(/\s+/g, ''));
      if (typeof Buffer !== 'undefined') return Buffer.from(payload.replace(/\s+/g, ''), 'base64').toString('utf8');
    } catch {
      return '';
    }
  }
  try {
    return decodeURIComponent(payload);
  } catch {
    return payload;
  }
}

async function loadImageElementWithSvgFallback(rawSrc = '') {
  const cleanSrc = /^data:image\/svg\+xml/i.test(rawSrc) ? sanitizeSvgKopDataUrl(rawSrc) : rawSrc;
  const loadOnce = (url, { crossOriginAnon = false } = {}) => new Promise((resolve, reject) => {
    if (typeof Image === 'undefined') {
      reject(new Error('Image API tidak tersedia.'));
      return;
    }
    const img = new Image();
    if (crossOriginAnon || /^https?:/i.test(url)) img.crossOrigin = 'anonymous';
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('Gambar tidak valid atau gagal dimuat.'));
    img.src = url;
  });

  try {
    return await loadOnce(cleanSrc);
  } catch (err) {
    if (/^data:image\/svg\+xml/i.test(cleanSrc) && typeof Blob !== 'undefined' && typeof URL !== 'undefined') {
      const svgXml = decodeSvgDataUrlToXml(cleanSrc);
      if (svgXml) {
        const blob = new Blob([svgXml], { type: 'image/svg+xml;charset=utf-8' });
        const blobUrl = URL.createObjectURL(blob);
        try {
          return await loadOnce(blobUrl);
        } finally {
          try { URL.revokeObjectURL(blobUrl); } catch {}
        }
      }
    }
    throw err;
  }
}

/**
 * Mengonversi Data URL SVG (Kop Surat bawaan/galeri) menjadi PNG/JPEG Data URL resolusi tinggi (1800px)
 * agar terbawa utuh ke file Microsoft Word (.docx) maupun ekspor PDF tanpa kehilangan logo atau garis ganda.
 */
export async function ensureRasterImageDataUrl(src = '', { widthPx = 1800, heightPx = 360, format = 'png', quality = 0.92 } = {}) {
  const raw = String(src || '').trim();
  if (!raw) return '';
  if (/^data:image\/(?:png|jpe?g|webp|gif|bmp);/i.test(raw)) {
    return raw;
  }
  if (!/^data:image\/svg\+xml/i.test(raw)) {
    return raw;
  }
  const cacheKey = `${raw}|${widthPx}x${heightPx}|${format}|${quality}`;
  if (rasterSvgCache.has(cacheKey)) {
    return rasterSvgCache.get(cacheKey);
  }
  if (typeof document === 'undefined' || typeof Image === 'undefined') {
    return raw;
  }
  try {
    const img = await loadImageElementWithSvgFallback(raw);
    const natW = Math.max(1, img.naturalWidth || widthPx);
    const natH = Math.max(1, img.naturalHeight || heightPx);
    const targetW = Math.max(600, Math.min(2400, Number(widthPx) || 1800));
    const targetH = Math.max(80, Math.round(targetW * (natH / natW)));
    const canvas = document.createElement('canvas');
    canvas.width = targetW;
    canvas.height = targetH;
    const ctx = canvas.getContext('2d');
    if (!ctx) return raw;
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, targetW, targetH);
    ctx.drawImage(img, 0, 0, targetW, targetH);
    const isJpeg = String(format || 'png').toLowerCase() === 'jpeg';
    const outUrl = isJpeg ? canvas.toDataURL('image/jpeg', quality) : canvas.toDataURL('image/png');
    if (outUrl && (outUrl.startsWith('data:image/png') || outUrl.startsWith('data:image/jpeg'))) {
      rasterSvgCache.set(cacheKey, outUrl);
      return outUrl;
    }
  } catch {}
  return raw;
}

/**
 * Mengonversi sumber gambar apa pun (SVG, WebP, GIF, BMP, PNG, CMYK JPEG, URL relatif/HTTPS)
 * di main thread menjadi format raster paling aman untuk Vector PDF Web Worker:
 * - preserveAlpha=false (Kop & foto): JPEG RGB baseline berlatar putih
 * - preserveAlpha=true (TTD digital): PNG RGBA 8-bit non-interlaced
 */
export async function rasterizeImageForVectorPdf(src = '', {
  preserveAlpha = false,
  widthPx = 1800,
  heightPx = 360,
  quality = 0.92
} = {}) {
  const raw = String(src || '').trim();
  if (!raw) return '';
  const cacheKey = `${preserveAlpha ? 'rgba' : 'rgb'}|${widthPx}x${heightPx}|${quality}|${raw}`;
  if (pdfRasterCache.has(cacheKey)) {
    return pdfRasterCache.get(cacheKey);
  }
  if (typeof document === 'undefined' || typeof Image === 'undefined') {
    return raw;
  }
  try {
    const img = await loadImageElementWithSvgFallback(raw);
    const natW = Math.max(1, img.naturalWidth || img.width || widthPx || 600);
    const natH = Math.max(1, img.naturalHeight || img.height || heightPx || 200);
    const isSvg = /^data:image\/svg\+xml|\.svg(\?|$)/i.test(raw);
    const maxW = Math.max(200, Math.min(2400, Number(widthPx) || 1800));
    const scale = isSvg
      ? (maxW / natW)
      : (natW > maxW ? (maxW / natW) : 1);
    const targetW = Math.max(1, Math.round(natW * scale));
    const targetH = Math.max(1, Math.round(natH * scale));
    const canvas = document.createElement('canvas');
    canvas.width = targetW;
    canvas.height = targetH;
    const ctx = canvas.getContext('2d');
    if (!ctx) return raw;

    let outUrl = '';
    if (!preserveAlpha) {
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, targetW, targetH);
      ctx.drawImage(img, 0, 0, targetW, targetH);
      outUrl = canvas.toDataURL('image/jpeg', quality);
    } else {
      ctx.clearRect(0, 0, targetW, targetH);
      ctx.drawImage(img, 0, 0, targetW, targetH);
      outUrl = canvas.toDataURL('image/png');
    }

    if (outUrl && /^data:image\/(?:png|jpeg);base64,/i.test(outUrl)) {
      pdfRasterCache.set(cacheKey, outUrl);
      return outUrl;
    }
  } catch {}
  return raw;
}

/**
 * Mempersiapkan seluruh aset gambar pada DocumentModel (Kop Surat, gambar inline, TTD)
 * menjadi raster baseline RGB JPEG / RGBA PNG sebelum dikirim ke Web Worker PDF.
 */
export async function prepareDocModelForVectorPdfWorker(docModel = null) {
  if (!docModel || typeof docModel !== 'object') return docModel;
  const toOpaqueKop = (src) => rasterizeImageForVectorPdf(src, { preserveAlpha: false, widthPx: 1800, heightPx: 360 });
  const toOpaquePhoto = (src) => rasterizeImageForVectorPdf(src, { preserveAlpha: false, widthPx: 1400, heightPx: 1400 });
  const toAlphaSig = (src) => rasterizeImageForVectorPdf(src, { preserveAlpha: true, widthPx: 900, heightPx: 450 });

  const rootKopCandidate = docModel.letterData?.kopImage || docModel.letterData?.schoolProfile?.kopImage || '';
  const rootRasterKop = rootKopCandidate ? await toOpaqueKop(rootKopCandidate) : '';
  const rootPrincipalSig = docModel.letterData?.schoolProfile?.principalSignatureImage
    ? await toAlphaSig(docModel.letterData.schoolProfile.principalSignatureImage)
    : '';
  const rootAdminSig = docModel.letterData?.schoolProfile?.adminFinanceSignatureImage
    ? await toAlphaSig(docModel.letterData.schoolProfile.adminFinanceSignatureImage)
    : '';

  const blocks = Array.isArray(docModel.blocks) ? docModel.blocks : [];
  const nextBlocks = await Promise.all(blocks.map(async (b) => {
    if (!b || typeof b !== 'object') return b;
    if (b.type === 'letterKop') {
      const candidateKop = b.image || b.school?.kopImage || rootRasterKop || rootKopCandidate || '';
      const rasterKop = candidateKop ? await toOpaqueKop(candidateKop) : '';
      const nextSchool = b.school ? { ...b.school, ...(rasterKop ? { kopImage: rasterKop } : {}) } : b.school;
      return {
        ...b,
        ...(rasterKop ? { image: rasterKop } : {}),
        ...(nextSchool ? { school: nextSchool } : {})
      };
    }
    if (b.type === 'image' && b.src) {
      const rasterSrc = await toOpaquePhoto(b.src);
      return rasterSrc && rasterSrc !== b.src ? { ...b, src: rasterSrc } : b;
    }
    if (b.type === 'letterSignature' || b.type === 'signature') {
      const nextLeft = b.leftSignatureImage ? await toAlphaSig(b.leftSignatureImage) : b.leftSignatureImage;
      const nextRight = b.rightSignatureImage ? await toAlphaSig(b.rightSignatureImage) : b.rightSignatureImage;
      const nextQr = b.qrImage ? await toOpaquePhoto(b.qrImage) : b.qrImage;
      return {
        ...b,
        ...(nextLeft !== undefined ? { leftSignatureImage: nextLeft } : {}),
        ...(nextRight !== undefined ? { rightSignatureImage: nextRight } : {}),
        ...(nextQr !== undefined ? { qrImage: nextQr } : {})
      };
    }
    return b;
  }));

  return {
    ...docModel,
    letterData: {
      ...(docModel.letterData || {}),
      ...(rootRasterKop ? { kopImage: rootRasterKop } : {}),
      schoolProfile: docModel.letterData?.schoolProfile
        ? {
            ...docModel.letterData.schoolProfile,
            ...(rootRasterKop ? { kopImage: rootRasterKop } : {}),
            ...(rootPrincipalSig ? { principalSignatureImage: rootPrincipalSig } : {}),
            ...(rootAdminSig ? { adminFinanceSignatureImage: rootAdminSig } : {})
          }
        : docModel.letterData?.schoolProfile
    },
    blocks: nextBlocks
  };
}

/**
 * Memastikan seluruh Kop Surat & gambar pada DocumentModel berformat raster (PNG/JPG) sebelum renderDocx
 * sehingga logo maupun banner Kop 100% terbawa dalam file Word & ZIP.
 */
export async function prepareDocModelForDocxExport(docModel = null) {
  if (!docModel || typeof docModel !== 'object') return docModel;
  const resolveKop = async (src) => {
    if (!src || typeof src !== 'string') return src;
    return src.startsWith('data:image/svg+xml') ? ensureRasterImageDataUrl(src, { widthPx: 1800, heightPx: 360 }) : src;
  };

  const blocks = Array.isArray(docModel.blocks) ? docModel.blocks : [];
  const nextBlocks = await Promise.all(blocks.map(async (b) => {
    if (!b || typeof b !== 'object') return b;
    if (b.type === 'letterKop') {
      const candidateKop = b.image || b.school?.kopImage || docModel.letterData?.kopImage || docModel.letterData?.schoolProfile?.kopImage || '';
      const rasterKop = await resolveKop(candidateKop);
      const nextSchool = b.school ? { ...b.school, ...(rasterKop ? { kopImage: rasterKop } : {}) } : b.school;
      return {
        ...b,
        ...(rasterKop ? { image: rasterKop } : {}),
        ...(nextSchool ? { school: nextSchool } : {})
      };
    }
    return b;
  }));

  const rootKopCandidate = docModel.letterData?.kopImage || docModel.letterData?.schoolProfile?.kopImage || '';
  const rootRasterKop = await resolveKop(rootKopCandidate);

  return {
    ...docModel,
    letterData: {
      ...(docModel.letterData || {}),
      ...(rootRasterKop ? { kopImage: rootRasterKop } : {}),
      schoolProfile: docModel.letterData?.schoolProfile
        ? {
            ...docModel.letterData.schoolProfile,
            ...(rootRasterKop ? { kopImage: rootRasterKop } : {})
          }
        : docModel.letterData?.schoolProfile
    },
    blocks: nextBlocks
  };
}

export function clampImageWidthCm(widthCm, minCm = 1.8, maxCm = DOC_PRINTABLE_WIDTH_CM) {
  const n = Number(widthCm);
  if (!Number.isFinite(n) || n <= 0) return 9.0;
  return roundNum(Math.min(maxCm, Math.max(minCm, n)), 2);
}

/**
 * Extracts deduplicated image File/Blob objects from a ClipboardEvent's clipboardData.
 * Browsers often expose the same pasted screenshot in both `.items` and `.files`.
 */
export function extractClipboardImageFiles(clipboardData) {
  if (!clipboardData) return [];
  const results = [];
  const seenKeys = new Set();

  const pushFile = (file) => {
    if (!file) return;
    const type = String(file.type || '').toLowerCase();
    if (!type.startsWith('image/')) return;
    const key = `${type}|${file.size || 0}|${file.name || ''}`;
    if (seenKeys.has(key)) return;
    seenKeys.add(key);
    results.push(file);
  };

  if (clipboardData.items && clipboardData.items.length) {
    for (const item of Array.from(clipboardData.items)) {
      if (item.kind === 'file' && String(item.type || '').toLowerCase().startsWith('image/')) {
        const blob = item.getAsFile();
        if (blob) pushFile(blob);
      }
    }
  }

  if (clipboardData.files && clipboardData.files.length) {
    for (const file of Array.from(clipboardData.files)) {
      pushFile(file);
    }
  }

  return results;
}

/**
 * Extracts image <img src="data:image/..."> from clipboard HTML when OS/Word copies rich content.
 */
export function extractInlineDataUrlImagesFromHtml(html = '') {
  const out = [];
  const raw = String(html || '');
  const regex = /<img[^>]+src=["'](data:image\/[^"']+)["'][^>]*>/gi;
  let match;
  while ((match = regex.exec(raw)) !== null) {
    if (match[1] && isSupportedImageDataUrl(match[1])) {
      out.push(match[1]);
    }
  }
  return out;
}

function readBlobAsDataUrl(blob) {
  return new Promise((resolve, reject) => {
    if (typeof FileReader === 'undefined') {
      reject(new Error('FileReader tidak tersedia di lingkungan ini.'));
      return;
    }
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result || ''));
    reader.onerror = () => reject(new Error('Gagal membaca berkas gambar.'));
    reader.readAsDataURL(blob);
  });
}

function loadImageElement(src) {
  return new Promise((resolve, reject) => {
    if (typeof Image === 'undefined') {
      reject(new Error('Image API tidak tersedia.'));
      return;
    }
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error('Gambar tidak valid atau rusak.'));
    img.src = src;
  });
}

/**
 * Compresses and normalizes an uploaded/pasted image File or Data URL into a lightweight PNG/JPEG
 * Data URL paired with natural pixel dimensions and sensible initial A4/F4 widthCm & heightCm.
 */
export async function processEmbeddedImageSource(fileOrDataUrl, options = {}) {
  const maxDimensionPx = Number(options.maxDimensionPx) || IMAGE_MAX_DIMENSION_PX;
  const maxDefaultCm = Number(options.maxDefaultCm) || 12.5;
  const jpegQuality = Number(options.jpegQuality) || 0.88;

  let rawDataUrl = '';
  let origMime = 'image/png';
  let fileName = 'gambar.png';
  let origBytes = 0;

  if (typeof fileOrDataUrl === 'string') {
    rawDataUrl = fileOrDataUrl.trim();
    const m = /^data:(image\/[a-zA-Z0-9.+-]+);base64,/i.exec(rawDataUrl);
    if (m) origMime = m[1].toLowerCase();
  } else if (fileOrDataUrl) {
    origMime = String(fileOrDataUrl.type || 'image/png').toLowerCase();
    fileName = String(fileOrDataUrl.name || `gambar_${Date.now()}.png`);
    origBytes = Number(fileOrDataUrl.size || 0);
    rawDataUrl = await readBlobAsDataUrl(fileOrDataUrl);
  }

  if (!rawDataUrl || typeof document === 'undefined') {
    return {
      src: rawDataUrl,
      name: fileName,
      mimeType: origMime,
      widthPx: 640,
      heightPx: 400,
      widthCm: 10.0,
      heightCm: 6.25,
    };
  }

  const img = await loadImageElement(rawDataUrl);
  const natW = Math.max(1, img.naturalWidth || img.width || 640);
  const natH = Math.max(1, img.naturalHeight || img.height || 400);

  let targetW = natW;
  let targetH = natH;
  if (Math.max(natW, natH) > maxDimensionPx) {
    const scale = maxDimensionPx / Math.max(natW, natH);
    targetW = Math.max(1, Math.round(natW * scale));
    targetH = Math.max(1, Math.round(natH * scale));
  }

  const wantsPng =
    origMime === 'image/png' ||
    origMime === 'image/svg+xml' ||
    origMime === 'image/gif' ||
    origMime === 'image/webp';

  let finalDataUrl = rawDataUrl;
  let finalMime = origMime;

  try {
    const canvas = document.createElement('canvas');
    canvas.width = targetW;
    canvas.height = targetH;
    const ctx = canvas.getContext('2d');
    if (ctx) {
      const shouldConvertToJpeg =
        origMime === 'image/jpeg' ||
        origMime === 'image/jpg' ||
        origMime === 'image/bmp' ||
        (!wantsPng) ||
        (origBytes > 550 * 1024 && targetW * targetH > 600000);

      if (shouldConvertToJpeg) {
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, targetW, targetH);
        ctx.drawImage(img, 0, 0, targetW, targetH);
        const jpegUrl = canvas.toDataURL('image/jpeg', jpegQuality);
        if (jpegUrl && jpegUrl.startsWith('data:image/jpeg')) {
          finalDataUrl = jpegUrl;
          finalMime = 'image/jpeg';
        }
      } else {
        ctx.drawImage(img, 0, 0, targetW, targetH);
        const pngUrl = canvas.toDataURL('image/png');
        if (pngUrl && pngUrl.startsWith('data:image/png')) {
          // Keep original smaller PNG if dimensions didn't change and original is already lighter
          if (targetW === natW && origMime === 'image/png' && rawDataUrl.length < pngUrl.length) {
            finalDataUrl = rawDataUrl;
          } else {
            finalDataUrl = pngUrl;
          }
          finalMime = 'image/png';
        }
      }
    }
  } catch {
    // Fallback to rawDataUrl if canvas export fails for any reason
  }

  // Convert pixels (approx 96 DPI) to pleasant Word cm width
  const naturalCm = roundNum((natW / 96) * 2.54, 2);
  const widthCm = clampImageWidthCm(
    options.preferredWidthCm || Math.min(maxDefaultCm, Math.max(4.5, naturalCm)),
    2.0,
    DOC_PRINTABLE_WIDTH_CM
  );
  const heightCm = roundNum(widthCm * (targetH / targetW), 2);

  return {
    src: finalDataUrl,
    name: fileName,
    mimeType: finalMime,
    widthPx: targetW,
    heightPx: targetH,
    widthCm,
    heightCm,
  };
}
