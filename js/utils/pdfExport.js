/**
 * pdfExport.js - Generator Berkas PDF Multi-Halaman Murni di Browser & Node (Tanpa Server/CDN)
 * Mendukung A4, F4/Folio (21.5 x 33 cm), Letter, Legal (Portrait & Landscape), Kop, Tabel, TTD, & Barcode QR.
 */

import { ensureRasterImageDataUrl } from '../letters/imageMedia.js';
import { downloadFile } from './download.js';
import {
  renderDocModelToVectorPdf,
  renderBatchDocModelsToVectorPdf
} from './vectorPdfEngine.js';
import { runBatchVectorPdfInWorker } from '../workers/workerClient.js';

const PDF_PAPER_PT = {
  a4: { w: 595.28, h: 841.89, mmW: 210, mmH: 297 },
  f4: { w: 609.45, h: 935.43, mmW: 215, mmH: 330 },
  a5: { w: 419.53, h: 595.28, mmW: 148, mmH: 210 },
  letter: { w: 612.0, h: 792.0, mmW: 215.9, mmH: 279.4 },
  legal: { w: 612.0, h: 1008.0, mmW: 215.9, mmH: 355.6 }
};

function getPaperPtDimensions(paperSize = 'a4', orientation = 'portrait') {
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

/**
 * Menyusun dokumen PDF 1.4 valid (spec-compliant xref & /DCTDecode XObjects) dari daftar halaman JPEG.
 * @param {Array<{jpegBytes: Uint8Array, widthPx: number, heightPx: number, paperSize?: string, orientation?: string}>} pages
 * @param {'blob'|'uint8array'} outputType
 */
export function buildPdfFromJpegPages(pages = [], outputType = 'blob') {
  const list = Array.isArray(pages) ? pages.filter(p => p?.jpegBytes?.length > 0) : [];
  if (list.length === 0) {
    throw new Error('Tidak ada halaman gambar valid untuk disusun menjadi PDF.');
  }

  const encoder = new TextEncoder();
  const chunks = [];
  let offset = 0;

  const pushBytes = (bytes) => {
    chunks.push(bytes);
    offset += bytes.length;
  };
  const pushText = (str) => pushBytes(encoder.encode(str));

  // PDF 1.4 Header with binary marker
  pushBytes(new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x34, 0x0a, 0x25, 0xe2, 0xe3, 0xcf, 0xd3, 0x0a]));

  // Object IDs: 1 = Catalog, 2 = Pages, per-page = [3 + i*3 (Page), 4 + i*3 (Contents), 5 + i*3 (Image)]
  const pageIds = list.map((_, i) => 3 + i * 3);
  const totalObjs = 2 + list.length * 3;
  const offsets = new Array(totalObjs + 1).fill(0);

  const beginObj = (id) => {
    offsets[id] = offset;
    pushText(`${id} 0 obj\n`);
  };
  const endObj = () => pushText('\nendobj\n');

  // 1. Catalog
  beginObj(1);
  pushText('<< /Type /Catalog /Pages 2 0 R >>');
  endObj();

  // 2. Pages tree
  beginObj(2);
  pushText(`<< /Type /Pages /Kids [${pageIds.map(id => `${id} 0 R`).join(' ')}] /Count ${list.length} >>`);
  endObj();

  // 3+. Per-page objects
  list.forEach((p, idx) => {
    const pageObjId = 3 + idx * 3;
    const contentObjId = 4 + idx * 3;
    const imageObjId = 5 + idx * 3;
    const { ptW, ptH } = getPaperPtDimensions(p.paperSize || 'a4', p.orientation || 'portrait');
    const ptWStr = ptW.toFixed(2);
    const ptHStr = ptH.toFixed(2);
    const wPx = Math.max(1, Math.round(Number(p.widthPx) || 1240));
    const hPx = Math.max(1, Math.round(Number(p.heightPx) || 1754));

    const contentStream = `q\n${ptWStr} 0 0 ${ptHStr} 0 0 cm\n/Im0 Do\nQ\n`;
    const contentBytes = encoder.encode(contentStream);

    // Page dictionary
    beginObj(pageObjId);
    pushText(
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${ptWStr} ${ptHStr}] ` +
      `/Resources << /ProcSet [/PDF /ImageC] /XObject << /Im0 ${imageObjId} 0 R >> >> ` +
      `/Contents ${contentObjId} 0 R >>`
    );
    endObj();

    // Content stream
    beginObj(contentObjId);
    pushText(`<< /Length ${contentBytes.length} >>\nstream\n`);
    pushBytes(contentBytes);
    pushText('\nendstream');
    endObj();

    // Image XObject (raw JPEG DCTDecode)
    beginObj(imageObjId);
    pushText(
      `<< /Type /XObject /Subtype /Image /Width ${wPx} /Height ${hPx} ` +
      `/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${p.jpegBytes.length} >>\nstream\n`
    );
    pushBytes(p.jpegBytes);
    pushText('\nendstream');
    endObj();
  });

  // Cross-reference table
  const xrefStart = offset;
  pushText(`xref\n0 ${totalObjs + 1}\n0000000000 65535 f \n`);
  for (let id = 1; id <= totalObjs; id++) {
    pushText(`${String(offsets[id]).padStart(10, '0')} 00000 n \n`);
  }

  pushText(`trailer\n<< /Size ${totalObjs + 1} /Root 1 0 R >>\nstartxref\n${xrefStart}\n%%EOF\n`);

  const merged = new Uint8Array(offset);
  let cursor = 0;
  for (const ch of chunks) {
    merged.set(ch, cursor);
    cursor += ch.length;
  }

  if (outputType === 'uint8array') return merged;
  return new Blob([merged], { type: 'application/pdf' });
}

const PDF_EMBED_BASE_CSS = `
* { box-sizing: border-box; }
html, body { margin: 0; padding: 0; background: #ffffff; color: #000000; }
.smart-paper-sheet, .word-paper-sheet {
  position: relative;
  background: #ffffff;
  color: #000000;
  font-family: var(--doc-font, 'Times New Roman', serif);
  font-size: var(--doc-font-size, 12pt);
  line-height: var(--doc-line-height, 1.15);
  padding: var(--margin-top, 2cm) var(--margin-right, 2cm) var(--margin-bottom, 2cm) var(--margin-left, 2.5cm);
  overflow: hidden;
}
.sheet-kop-container { width: 100%; margin: 0 0 10px 0; text-align: center; }
.sheet-kop-image { width: 100%; height: auto; max-height: 155px; object-fit: contain; display: block; margin: 0 auto; }
.smart-editable-page { position: relative; font-family: inherit; font-size: inherit; line-height: inherit; color: #000000; }
.smart-editable-page p, .outgoing-readonly-page p { margin: 0 0 var(--doc-para-after, 6pt) 0; }
.smart-editable-page h1, .smart-editable-page h2, .smart-editable-page h3, .smart-doc-title {
  color: #000000; font-family: inherit; margin: 0 0 4pt 0; line-height: 1.2;
}
.smart-doc-title { font-size: 13pt; font-weight: 700; text-decoration: underline; text-align: center; }
.smart-doc-nomor { text-align: center; margin: 0 0 8pt 0; font-size: 11.5pt; }
table.smart-word-table, table.word-custom-grid-table, table.smart-identity-table, table.smart-meta-recipient-table {
  --tbl-bw: 1px; --tbl-bs: solid; --tbl-bc: #000000; --tbl-pad-v: 4px; --tbl-pad-h: 7px;
  width: 100%; border-collapse: collapse; margin: 4pt 0 8pt 0; font-family: inherit; font-size: inherit; color: #000000;
}
table.smart-word-table[data-table-align="center"], table.word-custom-grid-table[data-table-align="center"] { margin-left: auto; margin-right: auto; }
table.smart-word-table[data-table-align="right"], table.word-custom-grid-table[data-table-align="right"] { margin-left: auto; margin-right: 0; }
table.smart-word-table[data-table-align="left"], table.word-custom-grid-table[data-table-align="left"] { margin-left: 0; margin-right: auto; }
table.smart-word-table[data-cell-padding="compact"], table.word-custom-grid-table[data-cell-padding="compact"] { --tbl-pad-v: 3px; --tbl-pad-h: 5px; }
table.smart-word-table[data-cell-padding="relaxed"], table.word-custom-grid-table[data-cell-padding="relaxed"] { --tbl-pad-v: 8px; --tbl-pad-h: 11px; }
table.smart-word-table, table.word-custom-grid-table { border: var(--tbl-bw) var(--tbl-bs) var(--tbl-bc); }
table.smart-word-table th, table.smart-word-table td, table.word-custom-grid-table th, table.word-custom-grid-table td {
  border: var(--tbl-bw) var(--tbl-bs) var(--tbl-bc); padding: var(--tbl-pad-v) var(--tbl-pad-h); vertical-align: top;
}
table.smart-word-table thead th, table.smart-word-table tr.is-header td, table.word-custom-grid-table th { background: #f2f2f2; font-weight: 700; }
table.smart-word-table.no-header-bg thead th, table.smart-word-table.no-header-bg tr.is-header td, table.word-custom-grid-table.grid-no-header-bg th { background: transparent; }
table.smart-word-table.no-header-bold th, table.word-custom-grid-table.grid-no-header-bold th { font-weight: 400; }
table.smart-word-table.smart-table-none, table.word-custom-grid-table.grid-border-none,
table.smart-word-table.smart-table-none th, table.smart-word-table.smart-table-none td,
table.word-custom-grid-table.grid-border-none th, table.word-custom-grid-table.grid-border-none td,
table.smart-identity-table td, table.smart-meta-recipient-table td { border: none; padding: 2px 4px; }
table.smart-word-table.smart-table-sppd, table.word-custom-grid-table.grid-border-sppd { border-left: none; border-right: none; }
table.smart-word-table.smart-table-sppd tr > th:first-child, table.smart-word-table.smart-table-sppd tr > td:first-child,
table.word-custom-grid-table.grid-border-sppd tr > th:first-child, table.word-custom-grid-table.grid-border-sppd tr > td:first-child { border-left: none; }
table.smart-word-table.smart-table-sppd tr > th:last-child, table.smart-word-table.smart-table-sppd tr > td:last-child,
table.word-custom-grid-table.grid-border-sppd tr > th:last-child, table.word-custom-grid-table.grid-border-sppd tr > td:last-child { border-right: none; }
table.smart-word-table.smart-table-box th, table.smart-word-table.smart-table-box td,
table.word-custom-grid-table.grid-border-box th, table.word-custom-grid-table.grid-border-box td { border: none; }
table.smart-word-table.smart-table-horizontal, table.smart-word-table.smart-table-horizontal th, table.smart-word-table.smart-table-horizontal td,
table.word-custom-grid-table.grid-border-horizontal, table.word-custom-grid-table.grid-border-horizontal th, table.word-custom-grid-table.grid-border-horizontal td { border-left: none; border-right: none; }
table.smart-word-table.smart-table-header-only, table.word-custom-grid-table.grid-border-header-only { border-left: none; border-right: none; }
table.smart-word-table.smart-table-header-only th, table.smart-word-table.smart-table-header-only td,
table.word-custom-grid-table.grid-border-header-only th, table.word-custom-grid-table.grid-border-header-only td { border: none; }
table.smart-word-table.smart-table-header-only thead tr:last-child th, table.smart-word-table.smart-table-header-only tr[data-header="true"] th,
table.word-custom-grid-table.grid-border-header-only thead tr:last-child th, table.word-custom-grid-table.grid-border-header-only tr[data-header="true"] th { border-bottom: var(--tbl-bw) var(--tbl-bs) var(--tbl-bc); }
table.smart-sig-table { width: 100%; border-collapse: collapse; margin-top: 10px; font-family: inherit; font-size: inherit; color: #000000; }
table.smart-sig-table td { border: none; padding: 2px 4px; vertical-align: top; }
.smart-sig-left { text-align: center; }
.smart-sig-cell { text-align: left; }
.smart-sig-admin-wrap { display: flex; justify-content: center; align-items: center; min-height: 44px; margin: 4px 0; position: relative; }
.smart-sig-kepsek-wrap { display: flex; justify-content: flex-start; align-items: center; min-height: 44px; margin: 4px 0; position: relative; }
.smart-sig-admin-img, .smart-sig-kepsek-img { object-fit: contain; display: block; max-width: 100%; }
.smart-sig-qr-wrap { display: flex; flex-direction: column; align-items: flex-start; gap: 3px; margin: 4px 0; position: relative; }
.smart-sig-qr-img { object-fit: contain; display: block; image-rendering: pixelated; }
.smart-sig-qr-cap { font-size: 8.5pt; font-style: italic; color: #166534; line-height: 1.25; }
.smart-sig-manual-space { min-height: 48px; }
.floating-qr-stage { position: absolute; inset: 0; pointer-events: none; }
.floating-qr-box { position: absolute; display: flex; flex-direction: column; align-items: center; text-align: center; }
.floating-qr-box.layer-behind { z-index: 1; }
.floating-qr-box.layer-front { z-index: 25; }
.floating-qr-img { width: 100%; height: auto; display: block; image-rendering: pixelated; }
.floating-qr-caption { font-size: 8pt; font-style: italic; color: #166534; margin-top: 2px; line-height: 1.2; background: rgba(255,255,255,0.85); padding: 1px 3px; border-radius: 3px; }
.doc-img-block { position: relative; margin: 8px 0; }
.doc-img-block.align-center { text-align: center; display: flex; flex-direction: column; align-items: center; }
.doc-img-block.align-left { text-align: left; display: flex; flex-direction: column; align-items: flex-start; }
.doc-img-block.align-right { text-align: right; display: flex; flex-direction: column; align-items: flex-end; }
.doc-img-block.align-float-left { float: left; margin: 4px 14px 8px 0; }
.doc-img-block.align-float-right { float: right; margin: 4px 0 8px 14px; }
.doc-img-block[data-wrap-mode="front"] { z-index: 25; }
.doc-img-block[data-wrap-mode="behind"] { z-index: 1; opacity: 0.92; }
.doc-img-frame img { width: 100%; height: auto; display: block; }
.doc-img-block.has-border .doc-img-frame img { border: 1px solid #cbd5e1; padding: 2px; }
.doc-img-caption { font-size: 9pt; font-style: italic; color: #475569; margin-top: 3px; }
.doc-img-resize-handle, .doc-img-size-badge, .sig-drag-badge, .sig-resize-handle, .floating-qr-resize, .no-print { display: none !important; }
hr.doc-divider-line { border: none; border-top: 1px solid #334155; margin: 8px 0; }
hr.doc-divider-line.is-double { border-top: 3px double #000000; }
blockquote.doc-callout-box { border-left: 4px solid #16a34a; background: #f0fdf4; padding: 8px 12px; margin: 8px 0; }
ul, ol { margin: 4px 0 8px 0; padding-left: 22px; }
`;

async function rasterizeImageSrcToDataUrl(src = '', cache = null) {
  const raw = String(src || '').trim();
  if (!raw) return '';
  if (/^data:image\/(?:png|jpe?g|webp|gif);/i.test(raw)) return raw;
  if (cache && cache.has(raw)) return cache.get(raw);

  const resolveAndCache = async () => {
    if (/^data:image\/svg\+xml/i.test(raw)) {
      const decoded = raw.replace(/&amp;/g, '&').replace(/&quot;/g, '"');
      const pngUrl = await ensureRasterImageDataUrl(decoded, { widthPx: 1800, heightPx: 360 });
      return pngUrl || '';
    }
    if (typeof document === 'undefined' || typeof Image === 'undefined') return raw;
    return new Promise((resolve) => {
      const img = new Image();
      if (/^https?:/i.test(raw)) img.crossOrigin = 'anonymous';
      img.onload = () => {
        try {
          const c = document.createElement('canvas');
          c.width = Math.max(1, img.naturalWidth || img.width || 240);
          c.height = Math.max(1, img.naturalHeight || img.height || 120);
          const ctx = c.getContext('2d');
          if (ctx) {
            ctx.drawImage(img, 0, 0, c.width, c.height);
            resolve(c.toDataURL('image/png'));
            return;
          }
        } catch {}
        resolve('');
      };
      img.onerror = () => resolve('');
      img.src = raw;
    });
  };

  const result = await resolveAndCache();
  if (cache) cache.set(raw, result);
  return result;
}

function sanitizeXmlElementSubtree(rootEl) {
  if (!rootEl) return;
  const toProcess = [rootEl];
  while (toProcess.length > 0) {
    const el = toProcess.pop();
    if (!el || el.nodeType !== 1) continue;

    // Bersihkan atribut yang tidak valid untuk parser XML ketat SVG (mis. v:shapes, @click, [hidden])
    const attrNames = [];
    for (let i = 0; i < el.attributes.length; i++) {
      attrNames.push(el.attributes[i].name);
    }
    for (const name of attrNames) {
      const lower = name.toLowerCase();
      const allowedXmlAttr = lower === 'xmlns' || lower === 'xml:space';
      if (!allowedXmlAttr && !/^[a-zA-Z_][a-zA-Z0-9._-]*$/.test(name)) {
        el.removeAttribute(name);
        continue;
      }
      if (lower === 'style') {
        const st = el.getAttribute(name) || '';
        if (/url\(/i.test(st) && !/url\(\s*['"]?data:image\/(?:png|jpe?g|webp|gif);/i.test(st)) {
          el.setAttribute(name, st.replace(/url\([^)]*\)/gi, 'none'));
        }
      }
    }

    const children = [...el.children];
    for (const child of children) {
      const tag = String(child.tagName || '').toLowerCase();
      if (tag === 'style' || tag === 'script' || tag === 'iframe' || tag === 'meta' || tag === 'link') {
        child.remove();
        continue;
      }
      // Tag ber-prefix MS Word (o:p, w:sdt, v:shape) gagal XML Namespace di SVG -> ganti span aman
      if (tag.includes(':')) {
        const span = rootEl.ownerDocument.createElement('span');
        while (child.firstChild) span.appendChild(child.firstChild);
        child.replaceWith(span);
        toProcess.push(span);
        continue;
      }
      toProcess.push(child);
    }
  }
}

export async function prepareValidXhtmlSheetForSvg(rawHtml = '', imageCache = null) {
  if (typeof document === 'undefined' || typeof XMLSerializer === 'undefined') {
    let cleaned = String(rawHtml || '')
      .replace(/<style[\s\S]*?<\/style>/gi, '')
      .replace(/<script[\s\S]*?<\/script>/gi, '')
      .replace(/<\/?[a-z]+:[a-z0-9_-]+[^>]*>/gi, '')
      .replace(/\s+[a-z]+:[a-z0-9_-]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, '')
      .replace(/<br\s*>/gi, '<br />')
      .replace(/<hr([^>]*?)(?<!\/)>/gi, '<hr$1 />')
      .replace(/<img([^>]*?)(?<!\/)>/gi, '<img$1 />')
      .replace(/<col([^>]*?)(?<!\/)>/gi, '<col$1 />')
      .replace(/&nbsp;/gi, '&#160;')
      .replace(/&ndash;/gi, '&#8211;')
      .replace(/&mdash;/gi, '&#8212;')
      .replace(/&rsquo;/gi, '&#8217;')
      .replace(/&lsquo;/gi, '&#8216;')
      .replace(/&rdquo;/gi, '&#8221;')
      .replace(/&ldquo;/gi, '&#8220;')
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '');
    return cleaned;
  }

  const host = document.createElement('div');
  host.innerHTML = String(rawHtml || '');
  host.querySelectorAll('.doc-img-resize-handle, .doc-img-size-badge, .sig-drag-badge, .sig-resize-handle, .floating-qr-resize, .no-print, script, iframe, style, meta, link').forEach((el) => el.remove());
  host.querySelectorAll('.is-selected, .sig-el-selected, .sig-el-dragging').forEach((el) => {
    el.classList.remove('is-selected', 'sig-el-selected', 'sig-el-dragging');
  });
  host.querySelectorAll('[contenteditable]').forEach((el) => el.removeAttribute('contenteditable'));
  host.querySelectorAll('[spellcheck]').forEach((el) => el.removeAttribute('spellcheck'));

  const imgs = [...host.querySelectorAll('img')];
  for (const imgEl of imgs) {
    const origSrc = imgEl.getAttribute('src') || '';
    if (!origSrc) {
      imgEl.remove();
      continue;
    }
    const rasterSrc = await rasterizeImageSrcToDataUrl(origSrc, imageCache);
    if (rasterSrc) {
      imgEl.setAttribute('src', rasterSrc);
    } else {
      imgEl.remove();
    }
  }

  sanitizeXmlElementSubtree(host);
  const targetNode = host.firstElementChild || host;
  const serialized = new XMLSerializer().serializeToString(targetNode);
  // Bersihkan XML Control Characters yang dilarang parser XML SVG
  return serialized.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '');
}

export function buildPageSvgMarkup({ xhtmlSheet = '', pCssW = 794, pCssH = 1123 } = {}) {
  const styleCssText = `${PDF_EMBED_BASE_CSS}\n.smart-paper-sheet, .word-paper-sheet { width: ${pCssW}px !important; min-height: ${pCssH}px !important; height: ${pCssH}px !important; margin: 0 !important; box-shadow: none !important; }`.replace(/\]\]>/g, ']]&gt;');
  return `
    <svg xmlns="http://www.w3.org/2000/svg" width="${pCssW}" height="${pCssH}" viewBox="0 0 ${pCssW} ${pCssH}">
      <foreignObject x="0" y="0" width="${pCssW}" height="${pCssH}">
        <div xmlns="http://www.w3.org/1999/xhtml" style="width:${pCssW}px;height:${pCssH}px;background:#ffffff;margin:0;padding:0;overflow:hidden;">
          <style type="text/css"><![CDATA[${styleCssText}]]></style>
          ${xhtmlSheet}
        </div>
      </foreignObject>
    </svg>
  `.trim();
}

function loadSvgImageFromMarkup(svgMarkup) {
  const tryLoadSrc = (src, revokeAfter = null) => new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = async () => {
      try {
        if (typeof img.decode === 'function') await img.decode().catch(() => {});
      } catch {}
      if (revokeAfter) URL.revokeObjectURL(revokeAfter);
      resolve(img);
    };
    img.onerror = () => {
      if (revokeAfter) URL.revokeObjectURL(revokeAfter);
      reject(new Error('SVG halaman gagal dimuat ke kanvas gambar browser.'));
    };
    img.src = src;
  });

  const dataUrl = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svgMarkup)}`;
  return tryLoadSrc(dataUrl).catch(() => {
    const blob = new Blob([svgMarkup], { type: 'image/svg+xml;charset=utf-8' });
    const blobUrl = URL.createObjectURL(blob);
    return tryLoadSrc(blobUrl, blobUrl);
  });
}

/**
 * Mengonversi array HTML `.smart-paper-sheet` (atau elemen DOM) menjadi berkas PDF multi-halaman dan langsung mengunduhnya.
 */
export async function exportPaperSheetsToPdf({
  sheetHtmlList = [],
  paperSize = 'a4',
  orientation = 'portrait',
  fileName = 'dokumen.pdf',
  scale = 1.5,
  autoDownload = true,
  onProgress = null
} = {}) {
  if (typeof document === 'undefined') {
    throw new Error('Ekspor PDF hanya tersedia di browser.');
  }
  const items = Array.isArray(sheetHtmlList) ? sheetHtmlList.filter(Boolean) : [];
  if (items.length === 0) {
    throw new Error('Tidak ada halaman surat yang bisa dieskpor ke PDF.');
  }

  const dims = getPaperPtDimensions(paperSize, orientation);
  // Base 96 DPI CSS width/height matching .paper-a4 / .paper-f4
  const cssW = Math.round((dims.mmW * 96) / 25.4);
  const cssH = Math.round((dims.mmH * 96) / 25.4);
  const renderScale = Math.max(1.2, Math.min(2.0, Number(scale) || 1.5));
  const outW = Math.round(cssW * renderScale);
  const outH = Math.round(cssH * renderScale);

  const canvas = document.createElement('canvas');
  canvas.width = outW;
  canvas.height = outH;
  const ctx = canvas.getContext('2d');
  if (!ctx) {
    throw new Error('Canvas 2D context tidak tersedia.');
  }

  const jpegQuality = items.length > 40 ? 0.85 : 0.92;
  const imageRasterCache = new Map();
  const renderedJpegPages = [];
  for (let i = 0; i < items.length; i++) {
    const entry = items[i];
    const rawHtml = typeof entry === 'string' ? entry : String(entry.html || '');
    const pagePaper = (typeof entry === 'object' && entry.paperSize) || paperSize;
    const pageOrient = (typeof entry === 'object' && entry.orientation) || orientation;
    const pDims = getPaperPtDimensions(pagePaper, pageOrient);
    const pCssW = Math.round((pDims.mmW * 96) / 25.4);
    const pCssH = Math.round((pDims.mmH * 96) / 25.4);
    const pOutW = Math.round(pCssW * renderScale);
    const pOutH = Math.round(pCssH * renderScale);

    if (canvas.width !== pOutW || canvas.height !== pOutH) {
      canvas.width = pOutW;
      canvas.height = pOutH;
    }

    const xhtmlSheet = await prepareValidXhtmlSheetForSvg(rawHtml, imageRasterCache);
    const svgMarkup = buildPageSvgMarkup({ xhtmlSheet, pCssW, pCssH });

    const svgImg = await loadSvgImageFromMarkup(svgMarkup);
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, pOutW, pOutH);
    ctx.drawImage(svgImg, 0, 0, pOutW, pOutH);

    const jpegBlob = await new Promise((resolve, reject) => {
      try {
        canvas.toBlob(
          (b) => (b ? resolve(b) : reject(new Error(`Gagal mengompres halaman PDF ke-${i + 1}.`))),
          'image/jpeg',
          jpegQuality
        );
      } catch (err) {
        reject(new Error(`Kanvas PDF terblokir browser (${err?.message || 'SecurityError'}).`));
      }
    });
    const jpegBytes = new Uint8Array(await jpegBlob.arrayBuffer());
    renderedJpegPages.push({
      jpegBytes,
      widthPx: pOutW,
      heightPx: pOutH,
      paperSize: pagePaper,
      orientation: pageOrient
    });

    if (typeof onProgress === 'function') {
      onProgress({ done: i + 1, total: items.length });
    }
    if (i % 3 === 2) {
      await new Promise(resolve => setTimeout(resolve, 0));
    }
  }

  const pdfBlob = buildPdfFromJpegPages(renderedJpegPages, 'blob');
  if (autoDownload) {
    downloadFile(pdfBlob, fileName.endsWith('.pdf') ? fileName : `${fileName}.pdf`);
  }
  return { pageCount: renderedJpegPages.length, sizeBytes: pdfBlob.size, blob: pdfBlob, vector: false };
}

/**
 * Mengekspor satu `DocumentModel` menjadi berkas **PDF Vektor Murni** (teks dapat diseleksi,
 * garis tabel vektor sejati `m l S`, ukuran ringan, presisi setara MS Word) dan langsung mengunduhnya.
 */
export async function exportDocModelToVectorPdf({
  docModel,
  fileName = 'dokumen.pdf',
  paperSize,
  orientation,
  margins,
  fontFamily,
  fontSize,
  lineHeight,
  pageNumberPosition,
  headerFooter = null,
  watermark = null,
  qrDataUrl = '',
  qrPlacement = null,
  signatureMode = 'manual',
  signerRole,
  signerName,
  schoolProfile = null,
  autoDownload = true
} = {}) {
  if (!docModel || !Array.isArray(docModel.blocks) || docModel.blocks.length === 0) {
    throw new Error('Model dokumen kosong sehingga tidak dapat diekspor ke PDF vektor.');
  }
  const res = await renderDocModelToVectorPdf(docModel, {
    outputType: 'blob',
    paperSize,
    orientation,
    margins,
    fontFamily,
    fontSize,
    lineHeight,
    pageNumberPosition,
    headerFooter,
    watermark,
    qrDataUrl,
    qrPlacement,
    signatureMode,
    signerRole,
    signerName,
    schoolProfile
  });
  const cleanName = fileName.endsWith('.pdf') ? fileName : `${fileName}.pdf`;
  if (autoDownload && typeof document !== 'undefined') {
    downloadFile(res.data, cleanName);
  }
  return {
    pageCount: res.pageCount,
    sizeBytes: res.sizeBytes,
    blob: res.data,
    bytes: res.bytes,
    vector: true
  };
}

/**
 * Mengekspor banyak `DocumentModel` (Mail Merge massal) menjadi SATU berkas **PDF Vektor Murni**
 * dengan deduplikasi gambar Kop & TTD sehingga ratusan halaman tetap super ringan & cepat.
 */
export async function exportBatchDocModelsToVectorPdf({
  entries = [],
  fileName = 'mail_merge.pdf',
  onProgress = null,
  signal = null,
  useWorker = true,
  autoDownload = true
} = {}) {
  const res = useWorker
    ? await runBatchVectorPdfInWorker({ entries, onProgress, signal })
    : await renderBatchDocModelsToVectorPdf(entries, { outputType: 'blob', onProgress });
  const blobOut = res.blob || res.data || (typeof Blob !== 'undefined' ? new Blob([res.bytes], { type: 'application/pdf' }) : null);
  const cleanName = fileName.endsWith('.pdf') ? fileName : `${fileName}.pdf`;
  if (autoDownload && typeof document !== 'undefined' && blobOut) {
    downloadFile(blobOut, cleanName);
  }
  return {
    pageCount: res.pageCount,
    sizeBytes: res.sizeBytes,
    blob: blobOut,
    bytes: res.bytes,
    vector: true,
    usedWorker: Boolean(res.usedWorker)
  };
}
