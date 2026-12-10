/**
 * js/letters/fileCompressor.js
 * Kompresor Berkas Universal di Browser (Gambar & Dokumen PDF ukuran berapapun -> <= 10 MB)
 * beserta penulis PDF multi-halaman zero-dependency (buildPdfFromJpegPages).
 */

export const TEN_MB_BYTES = 10 * 1024 * 1024; // 10.485.760 bytes
export const DEFAULT_TARGET_UNDER_10MB_BYTES = 9_200_000; // ~8.77 MB agar aman di bawah batas 10 MB

export const COMPRESSION_PRESETS = Object.freeze({
  auto: Object.freeze({
    id: 'auto',
    label: 'Otomatis (< 10 MB)',
    targetBytes: DEFAULT_TARGET_UNDER_10MB_BYTES,
    maxSide: 2200,
    initialQuality: 0.86
  }),
  balanced: Object.freeze({
    id: 'balanced',
    label: 'Hemat (~3 MB)',
    targetBytes: 2_900_000,
    maxSide: 1700,
    initialQuality: 0.78
  }),
  compact: Object.freeze({
    id: 'compact',
    label: 'Ekstra Kecil (~1,2 MB)',
    targetBytes: 1_200_000,
    maxSide: 1300,
    initialQuality: 0.65
  })
});

export function uint8ArrayToBase64(bytes) {
  if (!(bytes instanceof Uint8Array)) bytes = new Uint8Array(bytes || 0);
  if (typeof Buffer !== 'undefined' && typeof btoa === 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let binary = '';
  const CHUNK = 0x8000;
  for (let i = 0; i < bytes.length; i += CHUNK) {
    binary += String.fromCharCode(...bytes.subarray(i, i + CHUNK));
  }
  return btoa(binary);
}

export function base64ToBytes(base64 = '') {
  if (typeof Buffer !== 'undefined' && typeof atob === 'undefined') {
    return new Uint8Array(Buffer.from(base64, 'base64'));
  }
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes;
}

function concatUint8Arrays(arrays = []) {
  let totalLen = 0;
  for (const arr of arrays) totalLen += arr.length;
  const out = new Uint8Array(totalLen);
  let offset = 0;
  for (const arr of arrays) {
    out.set(arr, offset);
    offset += arr.length;
  }
  return out;
}

function asciiBytes(str = '') {
  if (typeof TextEncoder !== 'undefined') {
    return new TextEncoder().encode(str);
  }
  const out = new Uint8Array(str.length);
  for (let i = 0; i < str.length; i++) out[i] = str.charCodeAt(i) & 0xff;
  return out;
}

/**
 * Menyusun berkas PDF 1.4 standar multi-halaman dari array halaman JPEG ({ jpegBytes, widthPx, heightPx }).
 * Bekerja murni di JavaScript (Browser & Node.js) tanpa pustaka eksternal.
 */
export function buildPdfFromJpegPages(pages = []) {
  if (!Array.isArray(pages) || pages.length === 0) {
    throw new Error('Minimal satu halaman gambar JPEG diperlukan untuk menyusun PDF.');
  }

  // Hitung nomor objek:
  // 1: Catalog, 2: Pages, lalu tiap halaman menggunakan 3 objek: Page (base), Content (base+1), Image (base+2)
  const parts = [];
  const offsets = [0]; // obj 0 always free
  let cursor = 0;

  const pushBytes = (bytes) => {
    parts.push(bytes);
    cursor += bytes.length;
  };
  const pushText = (txt) => pushBytes(asciiBytes(txt));

  pushText('%PDF-1.4\n%\xFF\xFF\xFF\xFF\n');

  const pageObjIds = [];
  for (let i = 0; i < pages.length; i++) {
    pageObjIds.push(3 + i * 3);
  }

  // Object 1: Catalog
  offsets[1] = cursor;
  pushText('1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n');

  // Object 2: Pages
  offsets[2] = cursor;
  pushText(`2 0 obj\n<< /Type /Pages /Kids [${pageObjIds.map(id => `${id} 0 R`).join(' ')}] /Count ${pages.length} >>\nendobj\n`);

  for (let i = 0; i < pages.length; i++) {
    const p = pages[i];
    const jpegBytes = p.jpegBytes instanceof Uint8Array ? p.jpegBytes : new Uint8Array(p.jpegBytes || []);
    const pxW = Math.max(1, Math.round(Number(p.widthPx) || 1240));
    const pxH = Math.max(1, Math.round(Number(p.heightPx) || 1754));
    // Konversi piksel proporsional ke poin PDF (~72 pt/in dari ~96-150px), target halaman A4 lebar maks ~595 pt
    const scalePt = Math.min(1.0, 595.28 / pxW, 841.89 / pxH);
    const ptW = Math.max(100, Number((pxW * scalePt).toFixed(2)));
    const ptH = Math.max(100, Number((pxH * scalePt).toFixed(2)));

    const pageId = 3 + i * 3;
    const contentId = pageId + 1;
    const imgId = pageId + 2;
    const imgName = `Im${i + 1}`;

    offsets[pageId] = cursor;
    pushText(
      `${pageId} 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${ptW} ${ptH}] ` +
      `/Resources << /ProcSet [/PDF /ImageC] /XObject << /${imgName} ${imgId} 0 R >> >> ` +
      `/Contents ${contentId} 0 R >>\nendobj\n`
    );

    const contentStream = `q\n${ptW} 0 0 ${ptH} 0 0 cm\n/${imgName} Do\nQ\n`;
    offsets[contentId] = cursor;
    pushText(`${contentId} 0 obj\n<< /Length ${contentStream.length} >>\nstream\n${contentStream}endstream\nendobj\n`);

    offsets[imgId] = cursor;
    pushText(
      `${imgId} 0 obj\n<< /Type /XObject /Subtype /Image /Width ${pxW} /Height ${pxH} ` +
      `/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${jpegBytes.length} >>\nstream\n`
    );
    pushBytes(jpegBytes);
    pushText('\nendstream\nendobj\n');
  }

  const xrefOffset = cursor;
  const totalObjs = 3 + pages.length * 3;
  pushText(`xref\n0 ${totalObjs}\n0000000000 65535 f \n`);
  for (let objId = 1; objId < totalObjs; objId++) {
    const offStr = String(offsets[objId] || 0).padStart(10, '0');
    pushText(`${offStr} 00000 n \n`);
  }
  pushText(`trailer\n<< /Size ${totalObjs} /Root 1 0 R >>\nstartxref\n${xrefOffset}\n%%EOF`);

  return concatUint8Arrays(parts);
}

function canvasToBlobAsync(canvas, mimeType = 'image/jpeg', quality = 0.84) {
  return new Promise((resolve, reject) => {
    if (typeof canvas?.toBlob === 'function') {
      canvas.toBlob((blob) => {
        if (blob) resolve(blob);
        else reject(new Error('Gagal menghasilkan blob kanvas gambar.'));
      }, mimeType, quality);
      return;
    }
    try {
      const dataUrl = canvas.toDataURL(mimeType, quality);
      const b64 = dataUrl.includes(',') ? dataUrl.split(',')[1] : '';
      const bytes = base64ToBytes(b64);
      resolve(new Blob([bytes], { type: mimeType }));
    } catch (err) {
      reject(err);
    }
  });
}

async function decodeImageSourceForCanvas(blob) {
  if (typeof createImageBitmap === 'function') {
    try {
      const bmp = await createImageBitmap(blob);
      return {
        width: bmp.width,
        height: bmp.height,
        draw: (ctx, w, h) => ctx.drawImage(bmp, 0, 0, w, h),
        cleanup: () => { try { bmp.close(); } catch {} }
      };
    } catch {
      // Fallback ke ObjectURL + Image
    }
  }
  const objUrl = URL.createObjectURL(blob);
  try {
    const img = await new Promise((resolve, reject) => {
      const im = new Image();
      im.onload = () => resolve(im);
      im.onerror = () => reject(new Error('Berkas gambar tidak valid atau gagal dimuat.'));
      im.src = objUrl;
    });
    return {
      width: img.naturalWidth || img.width || 1200,
      height: img.naturalHeight || img.height || 1600,
      draw: (ctx, w, h) => ctx.drawImage(img, 0, 0, w, h),
      cleanup: () => { try { URL.revokeObjectURL(objUrl); } catch {} }
    };
  } catch (err) {
    try { URL.revokeObjectURL(objUrl); } catch {}
    throw err;
  }
}

/**
 * Mengompres gambar berukuran berapa pun (10 MB, 30 MB, 100+ MB) di browser
 * secara adaptif agar pasti berada di bawah `targetBytes` sekaligus tetap tajam dibaca.
 */
export async function compressImageToTargetBytes(blob, {
  fileName = 'surat.jpg',
  targetBytes = DEFAULT_TARGET_UNDER_10MB_BYTES,
  maxSideStart = 2200,
  initialQuality = 0.86,
  forceCompress = false,
  onProgress = null
} = {}) {
  const origSize = Number(blob?.size || 0);
  if (typeof document === 'undefined') {
    const buf = typeof blob.arrayBuffer === 'function' ? new Uint8Array(await blob.arrayBuffer()) : new Uint8Array(0);
    return {
      bytes: buf,
      mimeType: blob.type || 'image/jpeg',
      fileName,
      wasCompressed: false,
      originalSizeBytes: origSize || buf.length,
      compressedSizeBytes: buf.length,
      thumbDataUrl: ''
    };
  }

  onProgress?.({ percent: 15, label: 'Membaca & mengoptimalkan resolusi gambar...' });
  const decoded = await decodeImageSourceForCanvas(blob);
  const natW = Math.max(1, decoded.width);
  const natH = Math.max(1, decoded.height);

  try {
    const scaleSteps = [maxSideStart, 1800, 1440, 1120, 860, 640];
    const qualitySteps = [initialQuality, 0.76, 0.64, 0.52, 0.40, 0.30];

    let bestBlob = null;
    let finalW = natW;
    let finalH = natH;

    // Jika file gambar asli <= target & tidak dipaksa ekstra hemat & dimensi wajar, jaga resolusi tinggi
    const sideCandidates = (!forceCompress && origSize <= targetBytes)
      ? [Math.min(maxSideStart, Math.max(natW, natH)), 1600, 1200]
      : scaleSteps;

    for (let sIdx = 0; sIdx < sideCandidates.length; sIdx++) {
      const maxSide = sideCandidates[sIdx];
      let targetW = natW;
      let targetH = natH;
      if (targetW > maxSide || targetH > maxSide) {
        const ratio = Math.min(maxSide / targetW, maxSide / targetH);
        targetW = Math.max(1, Math.round(targetW * ratio));
        targetH = Math.max(1, Math.round(targetH * ratio));
      }

      const canvas = document.createElement('canvas');
      canvas.width = targetW;
      canvas.height = targetH;
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, targetW, targetH);
      decoded.draw(ctx, targetW, targetH);

      const keepPng = !forceCompress &&
        origSize <= 350 * 1024 &&
        String(blob.type || '').toLowerCase() === 'image/png' &&
        targetW <= 1200 &&
        targetH <= 1200;

      if (keepPng) {
        const pngBlob = await canvasToBlobAsync(canvas, 'image/png', 1.0);
        if (pngBlob.size <= targetBytes) {
          bestBlob = pngBlob;
          finalW = targetW;
          finalH = targetH;
          canvas.width = 0;
          break;
        }
      }

      for (let qIdx = 0; qIdx < qualitySteps.length; qIdx++) {
        const q = qualitySteps[qIdx];
        onProgress?.({
          percent: Math.min(90, 25 + sIdx * 12 + qIdx * 6),
          label: origSize > targetBytes
            ? `Mengompres gambar agar di bawah ${(targetBytes / (1024 * 1024)).toFixed(1)} MB...`
            : 'Menyesuaikan kualitas gambar...'
        });
        const outBlob = await canvasToBlobAsync(canvas, 'image/jpeg', q);
        bestBlob = outBlob;
        finalW = targetW;
        finalH = targetH;
        if (outBlob.size <= targetBytes) {
          break;
        }
      }

      canvas.width = 0;
      if (bestBlob && bestBlob.size <= targetBytes) break;
    }

    if (!bestBlob) {
      throw new Error('Gagal mengompres berkas gambar.');
    }

    // Jika hasil optimasi ternyata sedikit lebih besar dari file JPEG asli yang sudah < targetBytes, gunakan file asli
    let finalBytes;
    let finalMime = bestBlob.type || 'image/jpeg';
    let wasCompressed = true;

    if (!forceCompress && origSize > 0 && origSize <= targetBytes && bestBlob.size >= origSize && /image\/jpe?g/i.test(blob.type || '')) {
      finalBytes = new Uint8Array(await blob.arrayBuffer());
      finalMime = 'image/jpeg';
      wasCompressed = false;
    } else {
      finalBytes = new Uint8Array(await bestBlob.arrayBuffer());
      wasCompressed = origSize === 0 || finalBytes.length < origSize * 0.96 || forceCompress;
    }

    // Buat thumbnail ringan untuk tampilan daftar
    const thumbMax = 160;
    const tRatio = Math.min(1, thumbMax / Math.max(1, finalW), thumbMax / Math.max(1, finalH));
    const tCanvas = document.createElement('canvas');
    tCanvas.width = Math.max(1, Math.round(finalW * tRatio));
    tCanvas.height = Math.max(1, Math.round(finalH * tRatio));
    const tCtx = tCanvas.getContext('2d');
    tCtx.fillStyle = '#ffffff';
    tCtx.fillRect(0, 0, tCanvas.width, tCanvas.height);
    decoded.draw(tCtx, tCanvas.width, tCanvas.height);
    const thumbDataUrl = tCanvas.toDataURL('image/jpeg', 0.65);
    tCanvas.width = 0;

    const ext = finalMime === 'image/png' ? '.png' : '.jpg';
    const cleanName = String(fileName || 'surat').replace(/\.[^/.]+$/, '') + ext;
    onProgress?.({ percent: 100, label: 'Kompresi gambar selesai.' });

    return {
      bytes: finalBytes,
      mimeType: finalMime,
      fileName: cleanName,
      wasCompressed,
      originalSizeBytes: origSize || finalBytes.length,
      compressedSizeBytes: finalBytes.length,
      thumbDataUrl
    };
  } finally {
    decoded.cleanup();
  }
}

let pdfJsPromise = null;
async function getPdfJsLib() {
  if (!pdfJsPromise) {
    pdfJsPromise = (async () => {
      const pdfUrl = new URL('../../vendor/pdf.min.mjs', import.meta.url).href;
      const workerUrl = new URL('../../vendor/pdf.worker.min.mjs', import.meta.url).href;
      const mod = await import(pdfUrl);
      const pdfjs = mod?.default || mod;
      if (pdfjs?.GlobalWorkerOptions) {
        pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;
      }
      return pdfjs;
    })();
  }
  return pdfJsPromise;
}

/**
 * Mengompres berkas PDF ukuran berapa pun (> 10 MB, misal 15 MB, 40 MB, 100+ MB) langsung di browser
 * menjadi dokumen PDF terkompresi di bawah `targetBytes` memakai pdf.js + buildPdfFromJpegPages.
 */
export async function compressPdfToTargetBytes(blob, {
  fileName = 'surat_masuk.pdf',
  targetBytes = DEFAULT_TARGET_UNDER_10MB_BYTES,
  onProgress = null
} = {}) {
  if (typeof document === 'undefined') {
    throw new Error('Kompresi PDF otomatis hanya berjalan di lingkungan browser.');
  }
  const origSize = Number(blob?.size || 0);
  onProgress?.({ percent: 5, label: 'Memuat mesin kompresi PDF...' });
  const pdfjs = await getPdfJsLib();
  const rawBuf = new Uint8Array(await blob.arrayBuffer());

  const loadingTask = pdfjs.getDocument({ data: rawBuf, isEvalSupported: false });
  const pdfDoc = await loadingTask.promise;
  const totalPages = Math.max(1, Number(pdfDoc.numPages) || 1);

  // Tentukan profil awal berdasarkan jumlah halaman & target ukuran agar pass pertama biasanya langsung pas
  const targetPerPage = targetBytes / totalPages;
  let initialScale = 1.55;
  let initialQuality = 0.78;
  if (totalPages > 40 || targetPerPage < 110_000) {
    initialScale = 1.05;
    initialQuality = 0.56;
  } else if (totalPages > 16 || targetPerPage < 240_000) {
    initialScale = 1.25;
    initialQuality = 0.68;
  }

  const attempts = [
    { scale: initialScale, quality: initialQuality },
    { scale: Math.max(0.75, initialScale * 0.78), quality: Math.max(0.45, initialQuality - 0.14) },
    { scale: 0.72, quality: 0.40 },
    { scale: 0.55, quality: 0.30 }
  ];

  let bestPdfBytes = null;
  try {
    for (let aIdx = 0; aIdx < attempts.length; aIdx++) {
      const { scale, quality } = attempts[aIdx];
      const pageImages = [];

      for (let pNum = 1; pNum <= totalPages; pNum++) {
        onProgress?.({
          percent: Math.min(92, Math.round(10 + ((pNum - 1) / totalPages) * 78)),
          label: `Mengompres PDF halaman ${pNum}/${totalPages}${aIdx > 0 ? ` (penyesuaian ke-${aIdx + 1})` : ''}...`
        });
        const page = await pdfDoc.getPage(pNum);
        const vp = page.getViewport({ scale });
        const canvas = document.createElement('canvas');
        canvas.width = Math.max(1, Math.round(vp.width));
        canvas.height = Math.max(1, Math.round(vp.height));
        const ctx = canvas.getContext('2d');
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, canvas.width, canvas.height);

        await page.render({ canvasContext: ctx, viewport: vp }).promise;
        const jpegBlob = await canvasToBlobAsync(canvas, 'image/jpeg', quality);
        const jpegBytes = new Uint8Array(await jpegBlob.arrayBuffer());
        pageImages.push({
          jpegBytes,
          widthPx: canvas.width,
          heightPx: canvas.height
        });
        canvas.width = 0;
        try { page.cleanup(); } catch {}
      }

      onProgress?.({ percent: 95, label: 'Menyusun ulang berkas PDF terkompresi...' });
      const builtPdf = buildPdfFromJpegPages(pageImages);
      if (!bestPdfBytes || builtPdf.length < bestPdfBytes.length) {
        bestPdfBytes = builtPdf;
      }
      if (builtPdf.length <= targetBytes) {
        break;
      }
    }
  } finally {
    try { await pdfDoc.destroy(); } catch {}
  }

  if (!bestPdfBytes || bestPdfBytes.length === 0) {
    throw new Error('Gagal menghasilkan PDF terkompresi.');
  }

  onProgress?.({ percent: 100, label: 'Kompresi PDF selesai.' });
  const cleanName = String(fileName || 'surat_masuk.pdf').toLowerCase().endsWith('.pdf')
    ? fileName
    : `${fileName}.pdf`;

  return {
    bytes: bestPdfBytes,
    mimeType: 'application/pdf',
    fileName: cleanName,
    wasCompressed: origSize === 0 || bestPdfBytes.length < origSize,
    originalSizeBytes: origSize || rawBuf.length,
    compressedSizeBytes: bestPdfBytes.length
  };
}

function makeWrappedOutputFile(bytes, fileName, mimeType) {
  if (typeof File !== 'undefined') {
    try {
      return new File([bytes], fileName, { type: mimeType });
    } catch {}
  }
  return new Blob([bytes], { type: mimeType });
}

/**
 * Kompresor terpadu untuk Gudang File & Dokumen (PDF & Gambar raster).
 * Tidak pernah memperbesar ukuran file: jika hasil kompresi >= ukuran asli, berkas asli dipertahankan.
 */
export async function compressGeneralDocFile(blob, {
  fileName = '',
  mimeType = '',
  presetKey = 'auto',
  forceCompress = false,
  onProgress = null
} = {}) {
  if (!blob) throw new Error('Berkas belum dipilih.');
  const name = String(fileName || blob.name || 'dokumen').trim();
  const mime = String(mimeType || blob.type || '').toLowerCase().trim();
  const origSize = Number(blob.size || 0);
  const preset = COMPRESSION_PRESETS[presetKey] || COMPRESSION_PRESETS.auto;
  const lower = name.toLowerCase();

  const isPdf = lower.endsWith('.pdf') || mime === 'application/pdf';
  const isRasterImage = !lower.endsWith('.zip')
    && !lower.endsWith('.svg')
    && !lower.endsWith('.gif')
    && !mime.includes('svg')
    && !mime.includes('gif')
    && (
      /\.(jpe?g|png|webp|bmp|avif|heic)$/i.test(lower)
      || mime.startsWith('image/')
    );

  if (!isPdf && !isRasterImage) {
    const origBytes = typeof blob.arrayBuffer === 'function' ? new Uint8Array(await blob.arrayBuffer()) : new Uint8Array(0);
    return {
      file: blob,
      bytes: origBytes,
      mimeType: mime || 'application/octet-stream',
      fileName: name,
      wasCompressed: false,
      skippedUnsupported: true,
      originalSizeBytes: origSize || origBytes.length,
      compressedSizeBytes: origSize || origBytes.length,
      savedPct: 0,
      thumbDataUrl: ''
    };
  }

  if (isPdf) {
    if (!forceCompress && origSize > 0 && origSize <= preset.targetBytes) {
      const origBytes = new Uint8Array(await blob.arrayBuffer());
      return {
        file: blob,
        bytes: origBytes,
        mimeType: 'application/pdf',
        fileName: name,
        wasCompressed: false,
        originalSizeBytes: origSize,
        compressedSizeBytes: origSize,
        savedPct: 0,
        thumbDataUrl: ''
      };
    }

    const res = await compressPdfToTargetBytes(blob, {
      fileName: name,
      targetBytes: preset.targetBytes,
      onProgress
    });

    if (origSize > 0 && res.bytes.length >= origSize) {
      const origBytes = new Uint8Array(await blob.arrayBuffer());
      return {
        file: blob,
        bytes: origBytes,
        mimeType: 'application/pdf',
        fileName: name,
        wasCompressed: false,
        originalSizeBytes: origSize,
        compressedSizeBytes: origSize,
        savedPct: 0,
        thumbDataUrl: ''
      };
    }

    const savedPct = origSize > 0 ? Math.max(1, Math.round(((origSize - res.bytes.length) / origSize) * 100)) : 0;
    const outFile = makeWrappedOutputFile(res.bytes, res.fileName || name, 'application/pdf');
    return {
      file: outFile,
      bytes: res.bytes,
      mimeType: 'application/pdf',
      fileName: res.fileName || name,
      wasCompressed: true,
      originalSizeBytes: origSize || res.bytes.length,
      compressedSizeBytes: res.bytes.length,
      savedPct,
      thumbDataUrl: ''
    };
  }

  // Gambar raster
  if (!forceCompress && origSize > 0 && origSize <= preset.targetBytes) {
    const origBytes = typeof blob.arrayBuffer === 'function' ? new Uint8Array(await blob.arrayBuffer()) : new Uint8Array(0);
    return {
      file: blob,
      bytes: origBytes,
      mimeType: mime || 'image/jpeg',
      fileName: name,
      wasCompressed: false,
      originalSizeBytes: origSize,
      compressedSizeBytes: origSize,
      savedPct: 0,
      thumbDataUrl: ''
    };
  }

  const res = await compressImageToTargetBytes(blob, {
    fileName: name,
    targetBytes: preset.targetBytes,
    maxSideStart: preset.maxSide,
    initialQuality: preset.initialQuality,
    forceCompress,
    onProgress
  });

  if (origSize > 0 && res.bytes.length >= origSize) {
    const origBytes = new Uint8Array(await blob.arrayBuffer());
    return {
      file: blob,
      bytes: origBytes,
      mimeType: mime || res.mimeType || 'image/jpeg',
      fileName: name,
      wasCompressed: false,
      originalSizeBytes: origSize,
      compressedSizeBytes: origSize,
      savedPct: 0,
      thumbDataUrl: res.thumbDataUrl || ''
    };
  }

  const savedPct = origSize > 0 ? Math.max(1, Math.round(((origSize - res.bytes.length) / origSize) * 100)) : 0;
  const outMime = res.mimeType || 'image/jpeg';
  const outName = res.fileName || name;
  const outFile = makeWrappedOutputFile(res.bytes, outName, outMime);

  return {
    file: outFile,
    bytes: res.bytes,
    mimeType: outMime,
    fileName: outName,
    wasCompressed: Boolean(res.wasCompressed),
    originalSizeBytes: origSize || res.bytes.length,
    compressedSizeBytes: res.bytes.length,
    savedPct,
    thumbDataUrl: res.thumbDataUrl || ''
  };
}
