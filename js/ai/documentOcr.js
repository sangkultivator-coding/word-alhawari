/**
 * documentOcr.js - Ekstraktor Dokumen Multi-Format & Pipa OCR Sisi Klien
 * Mendukung:
 * 1. PDF (ekstraksi teks per halaman via pdf.js + rendering halaman scan menjadi gambar JPEG untuk Vision OCR)
 * 2. Gambar (JPG/PNG/WEBP -> resize & optimasi untuk Vision OCR)
 * 3. Word (.docx -> ekstraksi teks paragraf & tabel terstruktur dari word/document.xml)
 * 4. Spreadsheet (.xlsx, .csv, .tsv -> ekstraksi sheet & baris tabel via parseSpreadsheetInput)
 * 5. PowerPoint (.pptx -> ekstraksi teks per slide & catatan pembicara)
 * 6. Berkas teks / Markdown / HTML / JSON
 */

import { readZipPackage } from '../utils/zip.js';
import { parseSpreadsheetInput } from '../letters/mailMerge.js';
import { processEmbeddedImageSource } from '../letters/imageMedia.js';

const MAX_DEFAULT_OCR_PAGES = 5;
const SCANNED_PAGE_CHAR_THRESHOLD = 35;
const MAX_STORED_PDF_BASE64_BYTES = 4 * 1024 * 1024;
const MAX_DOCX_RAW_XML_FALLBACK = 65000;

let pdfJsLibPromise = null;

async function getPdfJsLib() {
  if (!pdfJsLibPromise) {
    pdfJsLibPromise = (async () => {
      const pdfUrl = new URL('../../vendor/pdf.min.mjs', import.meta.url).href;
      const workerUrl = new URL('../../vendor/pdf.worker.min.mjs', import.meta.url).href;
      const mod = await import(pdfUrl);
      const pdfjs = mod?.default || mod;
      if (pdfjs?.GlobalWorkerOptions && workerUrl) {
        pdfjs.GlobalWorkerOptions.workerSrc = workerUrl;
      }
      return pdfjs;
    })();
  }
  return pdfJsLibPromise;
}

export function decodeXmlEntities(text = '') {
  return String(text || '')
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, num) => {
      const code = Number(num);
      return Number.isFinite(code) ? String.fromCodePoint(code) : _;
    })
    .replace(/&#x([0-9a-f]+);/gi, (_, hex) => {
      const code = parseInt(hex, 16);
      return Number.isFinite(code) ? String.fromCodePoint(code) : _;
    });
}

function stripTagsClean(xml = '') {
  return decodeXmlEntities(String(xml || '').replace(/<[^>]+>/g, ' '))
    .replace(/[ \t\r\n]+/g, ' ')
    .trim();
}

/**
 * Mengekstrak paragraf dan tabel dari XML WordprocessingML (.docx) tanpa bergantung pada DOMParser.
 */
export function extractDocxXmlText(xmlString = '') {
  const xml = String(xmlString || '');
  if (!xml.trim()) return '';

  const lines = [];
  const bodyMatch = xml.match(/<w:body[^>]*>([\s\S]*?)<\/w:body>/i);
  const scope = bodyMatch ? bodyMatch[1] : xml;

  // Tokenisasi blok tingkat-atas di dalam body: <w:tbl> dan <w:p> di luar tabel
  const tokenRegex = /<w:tbl\b[\s\S]*?<\/w:tbl>|<w:p\b[\s\S]*?<\/w:p>/gi;
  let match;
  while ((match = tokenRegex.exec(scope)) !== null) {
    const chunk = match[0];
    if (/^<w:tbl\b/i.test(chunk)) {
      const rowMatches = chunk.match(/<w:tr\b[\s\S]*?<\/w:tr>/gi) || [];
      if (rowMatches.length > 0) {
        lines.push('[Tabel]');
        for (const rowXml of rowMatches) {
          const cellMatches = rowXml.match(/<w:tc\b[\s\S]*?<\/w:tc>/gi) || [];
          const cells = cellMatches.map((cellXml) => {
            const pMatches = cellXml.match(/<w:p\b[\s\S]*?<\/w:p>/gi) || [cellXml];
            return pMatches
              .map((pXml) => {
                const texts = [...pXml.matchAll(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/gi)].map((m) => decodeXmlEntities(m[1]));
                return texts.join('').replace(/\s+/g, ' ').trim();
              })
              .filter(Boolean)
              .join(' / ');
          });
          if (cells.some(Boolean)) {
            lines.push(`| ${cells.map((c) => c || '-').join(' | ')} |`);
          }
        }
      }
      continue;
    }

    const pTexts = [...chunk
      .replace(/<w:tab\b[^>]*\/?>/gi, '\t')
      .replace(/<w:br\b[^>]*\/?>/gi, '\n')
      .matchAll(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>|<w:delText\b[^>]*>([\s\S]*?)<\/w:delText>/gi)]
      .map((m) => decodeXmlEntities(m[1] ?? m[2] ?? ''));
    const joined = pTexts.join('').replace(/[ \t]+/g, ' ').trim();
    if (joined) {
      lines.push(joined);
    }
  }

  return lines.join('\n').trim();
}

/**
 * Mengekstrak teks dari satu slide XML PowerPoint (.pptx).
 */
export function extractPptxSlideText(xmlString = '') {
  const xml = String(xmlString || '');
  if (!xml.trim()) return '';
  const paragraphs = xml.match(/<a:p\b[\s\S]*?<\/a:p>/gi) || [xml];
  const lines = [];
  for (const p of paragraphs) {
    const parts = [...p.matchAll(/<a:t\b[^>]*>([\s\S]*?)<\/a:t>/gi)].map((m) => decodeXmlEntities(m[1]));
    const text = parts.join('').replace(/\s+/g, ' ').trim();
    if (text) lines.push(text);
  }
  return lines.join('\n').trim();
}

function uint8ArrayToBase64(bytes) {
  if (!bytes || bytes.length === 0) return '';
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes).toString('base64');
  }
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const sub = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...sub);
  }
  return btoa(binary);
}

async function readBinaryFileBytes(file) {
  if (file instanceof Uint8Array) return file;
  if (file instanceof ArrayBuffer) return new Uint8Array(file);
  if (typeof file?.arrayBuffer === 'function') {
    return new Uint8Array(await file.arrayBuffer());
  }
  if (typeof FileReader !== 'undefined' && typeof Blob !== 'undefined' && file instanceof Blob) {
    return await new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(new Uint8Array(reader.result));
      reader.onerror = () => reject(reader.error || new Error('Gagal membaca berkas biner.'));
      reader.readAsArrayBuffer(file);
    });
  }
  throw new Error('Format sumber berkas tidak didukung untuk dibaca.');
}

async function readPlainTextFile(file) {
  if (typeof file === 'string') return file;
  if (typeof file?.text === 'function') {
    return await file.text();
  }
  const bytes = await readBinaryFileBytes(file);
  return new TextDecoder('utf-8', { fatal: false }).decode(bytes);
}

function detectFileKind(fileName = '', mimeType = '') {
  const name = String(fileName || '').toLowerCase();
  const mime = String(mimeType || '').toLowerCase();

  if (mime.startsWith('image/') || /\.(png|jpe?g|webp|gif|bmp)$/i.test(name)) return 'image';
  if (mime.includes('pdf') || /\.pdf$/i.test(name)) return 'pdf';
  if (mime.includes('wordprocessingml') || /\.docx$/i.test(name)) return 'docx';
  if (
    mime.includes('spreadsheetml')
    || mime.includes('ms-excel')
    || mime.includes('csv')
    || /\.(xlsx|xls|csv|tsv)$/i.test(name)
  ) return 'spreadsheet';
  if (mime.includes('presentationml') || /\.pptx$/i.test(name)) return 'pptx';
  if (
    mime.startsWith('text/')
    || mime.includes('json')
    || mime.includes('xml')
    || /\.(txt|md|markdown|json|html?|xml|log|yaml|yml)$/i.test(name)
  ) return 'text';
  return 'unknown';
}

function formatSpreadsheetForContext(parsed = {}, maxRowsPerSheet = 120) {
  const sheets = Array.isArray(parsed?.sheets) ? parsed.sheets : [];
  if (sheets.length === 0) return '';
  const blocks = [];
  for (const sheet of sheets.slice(0, 6)) {
    const grid = Array.isArray(sheet.grid) ? sheet.grid : [];
    const headers = Array.isArray(sheet.headers) ? sheet.headers : [];
    const records = Array.isArray(sheet.records) ? sheet.records : [];
    const totalRows = grid.length || records.length;
    blocks.push(
      `--- Sheet: ${sheet.name || 'Sheet1'} (${totalRows} baris${headers.length ? `, kolom: ${headers.join(', ')}` : ''}) ---`
    );
    if (grid.length > 0) {
      const sliced = grid.slice(0, maxRowsPerSheet);
      for (const row of sliced) {
        const vals = Array.isArray(row) ? row : [];
        if (vals.some((v) => String(v ?? '').trim() !== '')) {
          blocks.push(`| ${vals.map((v) => String(v ?? '').replace(/\s+/g, ' ').trim()).join(' | ')} |`);
        }
      }
      if (grid.length > maxRowsPerSheet) {
        blocks.push(`... (${grid.length - maxRowsPerSheet} baris lainnya dipersingkat)`);
      }
    } else if (records.length > 0) {
      for (const rec of records.slice(0, maxRowsPerSheet)) {
        blocks.push(JSON.stringify(rec));
      }
    }
  }
  return blocks.join('\n').trim();
}

async function extractPdfDocument(bytes, {
  maxPdfPagesText = 30,
  maxOcrPages = MAX_DEFAULT_OCR_PAGES,
  scannedThresholdChars = SCANNED_PAGE_CHAR_THRESHOLD
} = {}) {
  const result = {
    pageCount: 1,
    extractedText: '',
    ocrImages: [],
    needsOcr: false,
    extractionMethod: 'pdf_raw_fallback'
  };

  let pdfjs = null;
  try {
    pdfjs = await getPdfJsLib();
  } catch (_) {
    result.needsOcr = true;
    return result;
  }

  let pdfDoc = null;
  try {
    const loadingTask = pdfjs.getDocument({
      data: new Uint8Array(bytes),
      isEvalSupported: false,
      verbosity: 0
    });
    pdfDoc = await loadingTask.promise;
    const totalPages = Math.max(1, Number(pdfDoc.numPages) || 1);
    result.pageCount = totalPages;

    const textSections = [];
    const lowTextPages = [];
    const pageLimit = Math.min(totalPages, maxPdfPagesText);

    for (let pageNo = 1; pageNo <= pageLimit; pageNo++) {
      const page = await pdfDoc.getPage(pageNo);
      const textContent = await page.getTextContent();
      const items = Array.isArray(textContent?.items) ? textContent.items : [];

      let pageText = '';
      let lastY = null;
      for (const item of items) {
        const str = String(item?.str || '');
        if (!str) continue;
        const curY = Array.isArray(item?.transform) ? item.transform[5] : null;
        if (lastY !== null && curY !== null && Math.abs(curY - lastY) > 4) {
          pageText += '\n';
        } else if (pageText && !pageText.endsWith(' ') && !pageText.endsWith('\n')) {
          pageText += ' ';
        }
        pageText += str;
        if (curY !== null) lastY = curY;
      }

      const cleaned = pageText.replace(/[ \t]+/g, ' ').replace(/\n{3,}/g, '\n\n').trim();
      if (cleaned.length < scannedThresholdChars) {
        lowTextPages.push(pageNo);
      }
      if (cleaned) {
        textSections.push(`[Halaman ${pageNo}]\n${cleaned}`);
      }
    }

    if (totalPages > pageLimit) {
      textSections.push(`... (${totalPages - pageLimit} halaman PDF berikutnya tidak dimuat penuh)`);
    }

    result.extractedText = textSections.join('\n\n').trim();

    // Render halaman scan (minim teks) ke gambar JPEG agar bisa dibaca oleh Vision OCR
    if (lowTextPages.length > 0 && typeof document !== 'undefined') {
      const renderPages = lowTextPages.slice(0, maxOcrPages);
      for (const pageNo of renderPages) {
        try {
          const page = await pdfDoc.getPage(pageNo);
          const viewport = page.getViewport({ scale: 1.75 });
          const canvas = document.createElement('canvas');
          canvas.width = Math.max(1, Math.round(viewport.width));
          canvas.height = Math.max(1, Math.round(viewport.height));
          const ctx = canvas.getContext('2d');
          if (!ctx) continue;
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, canvas.width, canvas.height);
          await page.render({ canvasContext: ctx, viewport }).promise;
          const dataUrl = canvas.toDataURL('image/jpeg', 0.84);
          const idx = dataUrl.indexOf(';base64,');
          if (idx >= 0) {
            result.ocrImages.push({
              page: pageNo,
              mimeType: 'image/jpeg',
              base64Data: dataUrl.slice(idx + 8),
              label: `Halaman ${pageNo}`
            });
          }
          canvas.width = 0;
          canvas.height = 0;
        } catch (_) {
          // Lanjut ke halaman scan berikutnya jika 1 halaman gagal dirender
        }
      }
    }

    if (lowTextPages.length > 0 || result.extractedText.length < scannedThresholdChars) {
      result.needsOcr = true;
      result.extractionMethod = result.extractedText ? 'pdf_hybrid_ocr' : 'pdf_scan_ocr';
    } else {
      result.needsOcr = false;
      result.extractionMethod = 'pdf_text';
    }
  } finally {
    try {
      await pdfDoc?.destroy?.();
    } catch (_) {
      // Abaikan cleanup error
    }
  }

  return result;
}

/**
 * Mengekstrak konten & metadata berkas untuk analisa AI dan OCR.
 */
export async function extractDocumentForAiAnalysis(file, options = {}) {
  const id = options.id || `att-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
  const fileName = String(options.fileName || file?.name || 'berkas');
  const mimeType = String(options.mimeType || file?.type || 'application/octet-stream');
  const kind = detectFileKind(fileName, mimeType);

  if (kind === 'image') {
    if (typeof document !== 'undefined' && typeof processEmbeddedImageSource === 'function') {
      try {
        const processed = await processEmbeddedImageSource(file, {
          maxDimensionPx: options.maxImageDimension || 1600
        });
        const dataUrl = processed.src || '';
        const idx = dataUrl.indexOf(';base64,');
        const base64Data = idx >= 0 ? dataUrl.slice(idx + 8) : '';
        return {
          id,
          name: fileName || `gambar_${Date.now()}.png`,
          mimeType: processed.mimeType || mimeType || 'image/png',
          sizeKb: Math.max(1, Math.round((base64Data.length * 0.75) / 1024)),
          kind: 'image',
          pageCount: 1,
          extractionMethod: 'image_vision',
          needsOcr: true,
          extractedText: '',
          ocrText: '',
          ocrImages: base64Data ? [{ page: 1, mimeType: processed.mimeType || mimeType, base64Data, label: 'Gambar Utama' }] : [],
          base64Data,
          previewDataUrl: dataUrl,
          summaryLabel: 'Gambar siap OCR Vision'
        };
      } catch (_) {
        // Jatuh ke pembacaan biner standar bila kanvas resize gagal
      }
    }
    const bytes = await readBinaryFileBytes(file);
    const base64Data = uint8ArrayToBase64(bytes);
    const dataUrl = base64Data ? `data:${mimeType || 'image/png'};base64,${base64Data}` : '';
    return {
      id,
      name: fileName,
      mimeType,
      sizeKb: Math.max(1, Math.round(bytes.byteLength / 1024)),
      kind: 'image',
      pageCount: 1,
      extractionMethod: 'image_vision',
      needsOcr: true,
      extractedText: '',
      ocrText: '',
      ocrImages: base64Data ? [{ page: 1, mimeType, base64Data, label: 'Gambar Utama' }] : [],
      base64Data,
      previewDataUrl: dataUrl,
      summaryLabel: 'Gambar siap OCR Vision'
    };
  }

  if (kind === 'pdf') {
    const bytes = await readBinaryFileBytes(file);
    const sizeKb = Math.max(1, Math.round(bytes.byteLength / 1024));
    const pdfRes = await extractPdfDocument(bytes, options);
    const shouldKeepBase64 = (bytes.byteLength <= MAX_STORED_PDF_BASE64_BYTES)
      && (pdfRes.ocrImages.length === 0 || pdfRes.needsOcr);
    const base64Data = shouldKeepBase64 ? uint8ArrayToBase64(bytes) : '';
    const charCount = pdfRes.extractedText.length;
    const summaryLabel = pdfRes.needsOcr
      ? (pdfRes.ocrImages.length > 0
          ? `PDF ${pdfRes.pageCount} hal. (${pdfRes.ocrImages.length} hal. scan siap OCR)`
          : `PDF ${pdfRes.pageCount} hal. (siap analisa OCR)`)
      : `PDF ${pdfRes.pageCount} hal. (${charCount} karakter teks terekstrak)`;

    return {
      id,
      name: fileName,
      mimeType: mimeType || 'application/pdf',
      sizeKb,
      kind: 'pdf',
      pageCount: pdfRes.pageCount,
      extractionMethod: pdfRes.extractionMethod,
      needsOcr: pdfRes.needsOcr,
      extractedText: pdfRes.extractedText,
      ocrText: '',
      ocrImages: pdfRes.ocrImages,
      base64Data,
      previewDataUrl: '',
      summaryLabel
    };
  }

  if (kind === 'docx') {
    const bytes = await readBinaryFileBytes(file);
    const sizeKb = Math.max(1, Math.round(bytes.byteLength / 1024));
    const zip = await readZipPackage(bytes);
    const sections = [];

    const headerPaths = Object.keys(zip.files)
      .filter((p) => /^word\/header\d*\.xml$/i.test(p))
      .sort();
    for (const hp of headerPaths) {
      const hXml = await zip.file(hp).async('string');
      const hTxt = extractDocxXmlText(hXml);
      if (hTxt) sections.push(`[Header]\n${hTxt}`);
    }

    const mainDocFile = zip.file('word/document.xml');
    if (mainDocFile) {
      const docXml = await mainDocFile.async('string');
      const bodyTxt = extractDocxXmlText(docXml);
      if (bodyTxt) {
        sections.push(bodyTxt);
      } else if (docXml) {
        sections.push(stripTagsClean(docXml).slice(0, MAX_DOCX_RAW_XML_FALLBACK));
      }
    }

    const footerPaths = Object.keys(zip.files)
      .filter((p) => /^word\/footer\d*\.xml$/i.test(p))
      .sort();
    for (const fp of footerPaths) {
      const fXml = await zip.file(fp).async('string');
      const fTxt = extractDocxXmlText(fXml);
      if (fTxt) sections.push(`[Footer]\n${fTxt}`);
    }

    const extractedText = sections.join('\n\n').trim();
    return {
      id,
      name: fileName,
      mimeType: mimeType || 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      sizeKb,
      kind: 'docx',
      pageCount: Math.max(1, Math.ceil(extractedText.length / 2600)),
      extractionMethod: 'docx_xml',
      needsOcr: false,
      extractedText,
      ocrText: '',
      ocrImages: [],
      base64Data: '',
      previewDataUrl: '',
      summaryLabel: `Word DOCX (${extractedText.length} karakter terekstrak)`
    };
  }

  if (kind === 'spreadsheet') {
    const sizeKb = file?.size ? Math.max(1, Math.round(file.size / 1024)) : 1;
    const parsed = await parseSpreadsheetInput(file, fileName);
    const extractedText = formatSpreadsheetForContext(parsed);
    const sheetCount = Array.isArray(parsed?.sheets) ? parsed.sheets.length : 1;
    return {
      id,
      name: fileName,
      mimeType: mimeType || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      sizeKb,
      kind: 'spreadsheet',
      pageCount: sheetCount,
      extractionMethod: 'spreadsheet_table',
      needsOcr: false,
      extractedText,
      ocrText: '',
      ocrImages: [],
      base64Data: '',
      previewDataUrl: '',
      summaryLabel: `Spreadsheet ${sheetCount} sheet (${extractedText.length} karakter)`
    };
  }

  if (kind === 'pptx') {
    const bytes = await readBinaryFileBytes(file);
    const sizeKb = Math.max(1, Math.round(bytes.byteLength / 1024));
    const zip = await readZipPackage(bytes);
    const slidePaths = Object.keys(zip.files)
      .filter((p) => /^ppt\/slides\/slide\d+\.xml$/i.test(p))
      .sort((a, b) => {
        const na = Number(a.match(/slide(\d+)/i)?.[1] || 0);
        const nb = Number(b.match(/slide(\d+)/i)?.[1] || 0);
        return na - nb;
      });
    const slideSections = [];
    for (const sp of slidePaths) {
      const slideNo = sp.match(/slide(\d+)/i)?.[1] || '?';
      const xml = await zip.file(sp).async('string');
      const txt = extractPptxSlideText(xml);
      if (txt) slideSections.push(`[Slide ${slideNo}]\n${txt}`);
    }
    const notesPaths = Object.keys(zip.files)
      .filter((p) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(p))
      .sort();
    for (const np of notesPaths) {
      const noteNo = np.match(/notesSlide(\d+)/i)?.[1] || '?';
      const nXml = await zip.file(np).async('string');
      const nTxt = extractPptxSlideText(nXml);
      if (nTxt) slideSections.push(`[Catatan Slide ${noteNo}]\n${nTxt}`);
    }

    const extractedText = slideSections.join('\n\n').trim();
    return {
      id,
      name: fileName,
      mimeType: mimeType || 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      sizeKb,
      kind: 'pptx',
      pageCount: Math.max(1, slidePaths.length),
      extractionMethod: 'pptx_xml',
      needsOcr: false,
      extractedText,
      ocrText: '',
      ocrImages: [],
      base64Data: '',
      previewDataUrl: '',
      summaryLabel: `Presentasi ${slidePaths.length} slide (${extractedText.length} karakter)`
    };
  }

  if (kind === 'text') {
    const raw = await readPlainTextFile(file);
    const cleaned = /\.html?$/i.test(fileName)
      ? stripTagsClean(raw.replace(/<script[\s\S]*?<\/script>|<style[\s\S]*?<\/style>/gi, ' '))
      : String(raw || '').trim();
    const sizeKb = Math.max(1, Math.round(cleaned.length / 1024));
    return {
      id,
      name: fileName,
      mimeType: mimeType || 'text/plain',
      sizeKb,
      kind: 'text',
      pageCount: 1,
      extractionMethod: 'plain_text',
      needsOcr: false,
      extractedText: cleaned,
      ocrText: '',
      ocrImages: [],
      base64Data: '',
      previewDataUrl: '',
      summaryLabel: `Teks (${cleaned.length} karakter)`
    };
  }

  const bytes = await readBinaryFileBytes(file);
  const sizeKb = Math.max(1, Math.round(bytes.byteLength / 1024));
  return {
    id,
    name: fileName,
    mimeType,
    sizeKb,
    kind: 'unknown',
    pageCount: 1,
    extractionMethod: 'binary_meta_only',
    needsOcr: false,
    extractedText: '',
    ocrText: '',
    ocrImages: [],
    base64Data: bytes.byteLength <= 1024 * 1024 ? uint8ArrayToBase64(bytes) : '',
    previewDataUrl: '',
    summaryLabel: `Berkas (${sizeKb} KB)`
  };
}

/**
 * Menyusun ringkasan konten teks lampiran & hasil OCR untuk dimasukkan ke prompt AI.
 */
export function formatAttachmentsExtractionContext(attachments = [], {
  maxCharsPerFile = 18000,
  maxTotalChars = 42000
} = {}) {
  if (!Array.isArray(attachments) || attachments.length === 0) return '';

  const blocks = [];
  let remainingBudget = maxTotalChars;

  for (let idx = 0; idx < attachments.length; idx++) {
    const att = attachments[idx];
    if (!att || remainingBudget <= 200) break;
    const textContent = [
      att.ocrText ? `[HASIL PINDAI OCR]\n${String(att.ocrText).trim()}` : '',
      att.extractedText ? `[TEKS TEREKSTRAK (${att.extractionMethod || att.kind || 'dokumen'})]\n${String(att.extractedText).trim()}` : ''
    ].filter(Boolean).join('\n\n').trim();

    const perFileLimit = Math.min(maxCharsPerFile, remainingBudget);
    const snippet = textContent.length > perFileLimit
      ? `${textContent.slice(0, perFileLimit)}\n... [dipotong karena batas panjang konteks]`
      : textContent;

    const header = `=== LAMPIRAN ${idx + 1}: ${att.name || 'berkas'} (${att.mimeType || 'file'}, ${att.sizeKb || 1} KB, metode=${att.extractionMethod || 'raw'}${att.needsOcr ? ', mengandung citra/scan untuk OCR Vision' : ''}) ===`;
    const entry = snippet
      ? `${header}\n${snippet}`
      : `${header}\n[Belum ada teks datar terekstrak — gunakan analisis gambar/PDF Vision OCR untuk membaca isi dokumen ini secara teliti huruf demi huruf.]`;

    blocks.push(entry);
    remainingBudget -= entry.length;
  }

  return blocks.join('\n\n');
}
