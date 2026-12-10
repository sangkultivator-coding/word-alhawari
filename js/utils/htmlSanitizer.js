/**
 * htmlSanitizer.js - Sanitasi HTML anti-XSS ketat terpusat (zero-dependency).
 * Berjalan konsisten di Browser, Web Worker, dan Node.js tanpa DOMParser wajib.
 *
 * Melindungi kanvas editor (Word Pro, Lembar Kerja, Mail Merge) dari:
 * - Tag eksekusi & injeksi (<script>, <iframe>, <object>, <embed>, <svg>, <math>, <style>, <form>)
 * - Event handler inline (onclick, onerror, onload, onmouseover, dll.)
 * - Skema URL berbahaya (javascript:, vbscript:, data:text/html, SVG berisi script)
 * - CSS injection (expression(), behavior:, -moz-binding, @import, url())
 * - DOM clobbering via atribut id liar
 *
 * Tetap mempertahankan 100% struktur sah dokumen AI DocBuilder:
 * tabel multi-kolom (<colgroup>/<col>, colspan/rowspan), preset border (data-border-*),
 * data-cell-borders, slot QR (data-qr-slot), tabel tanda tangan (smart-sig-table),
 * placeholder Mail Merge ({{...}}), gambar Kop Surat & TTD sah (data:image/*).
 */

import { parseHtmlNodes, serializeHtmlNodes } from './htmlAst.js';

const ALLOWED_TAGS = new Set([
  'p', 'div', 'span', 'br', 'hr',
  'h1', 'h2', 'h3', 'h4', 'h5', 'h6',
  'blockquote', 'pre', 'code', 'figure', 'figcaption', 'img',
  'b', 'strong', 'i', 'em', 'u', 's', 'strike', 'del', 'ins', 'mark', 'small', 'sub', 'sup',
  'a', 'ul', 'ol', 'li',
  'table', 'colgroup', 'col', 'thead', 'tbody', 'tfoot', 'tr', 'th', 'td', 'caption'
]);

const DROP_WITH_CONTENT_TAGS = new Set([
  'script', 'style', 'iframe', 'object', 'embed', 'applet',
  'noscript', 'template', 'form', 'input', 'textarea', 'select', 'option', 'button',
  'meta', 'link', 'base', 'svg', 'math', 'xml', 'title', 'head',
  'audio', 'video', 'source', 'track', 'canvas', 'portal', 'frame', 'frameset',
  'marquee', 'keygen', 'menuitem'
]);

const BANNED_ATTRS = new Set([
  'srcdoc', 'formaction', 'action', 'xmlns', 'xlink:href',
  'dynsrc', 'lowsrc', 'background', 'ping', 'manifest', 'autofocus'
]);

const ALLOWED_GLOBAL_ATTRS = new Set([
  'class', 'style', 'title', 'dir', 'lang', 'align', 'valign', 'width', 'height', 'role'
]);

const ALLOWED_DOCUMENT_EXTRA_ATTRS = new Set([
  'contenteditable', 'spellcheck'
]);

const ALLOWED_TAG_ATTRS = {
  a: new Set(['href', 'target', 'rel']),
  img: new Set(['src', 'alt', 'width', 'height', 'loading']),
  td: new Set(['colspan', 'rowspan', 'scope', 'headers', 'nowrap']),
  th: new Set(['colspan', 'rowspan', 'scope', 'headers', 'nowrap']),
  col: new Set(['span']),
  colgroup: new Set(['span']),
  ol: new Set(['start', 'type']),
  table: new Set(['border', 'cellpadding', 'cellspacing'])
};

const PASTE_ALLOWED_DATA_ATTRS = new Set([
  'data-width-cm', 'data-align', 'data-wrap-mode',
  'data-border-style', 'data-border-color', 'data-border-width', 'data-border-line',
  'data-col-widths', 'data-cell-borders', 'data-cell-shade', 'data-v-align',
  'data-min-height', 'data-list-style', 'data-table-align', 'data-table-width-pct'
]);

const SAFE_DOC_ID_RE = /^(?:doc|smart|mm|sec|tbl|page|kop|sig|qr)-[a-z0-9_-]{1,64}$/i;
const SAFE_DATA_ATTR_NAME_RE = /^data-[a-z0-9_-]{1,50}$/i;
const DANGEROUS_ATTR_VALUE_RE = /(?:javascript|vbscript)\s*:|data\s*:\s*text\/html/i;

const DANGEROUS_CSS_VALUE_RE = /(?:expression\s*\(|javascript\s*:|vbscript\s*:|behavior\s*:|-moz-binding|@import|url\s*\(|<|>)/i;
const SAFE_CSS_PROP_RE = /^(?:--[a-z0-9_-]{1,48}|[a-z]{1,2}[a-z0-9-]{0,38})$/i;

const RAW_DANGEROUS_BLOCK_RE = /<(script|style|iframe|object|applet|noscript|template|svg|math|xml|head|title|frameset|frame|portal)\b[^>]*>[\s\S]*?(?:<\/\1\s*>|$)/gi;

function decodeBase64Safe(b64 = '') {
  try {
    if (typeof Buffer !== 'undefined') {
      return Buffer.from(b64, 'base64').toString('utf8');
    }
    if (typeof atob === 'function') {
      return atob(b64);
    }
  } catch {
    return '';
  }
  return '';
}

function isSafeSvgDataUrl(url = '') {
  const commaIdx = url.indexOf(',');
  if (commaIdx < 0) return false;
  const header = url.slice(0, commaIdx).toLowerCase();
  const payloadRaw = url.slice(commaIdx + 1);
  let decoded = '';
  if (header.includes(';base64')) {
    decoded = decodeBase64Safe(payloadRaw.replace(/\s+/g, ''));
  } else {
    try {
      decoded = decodeURIComponent(payloadRaw);
    } catch {
      decoded = payloadRaw;
    }
  }
  if (!decoded) return false;
  // Tolak SVG yang mengandung script, event handler, foreignObject, atau javascript: URI
  if (/<script\b/i.test(decoded)) return false;
  if (/\bon[a-z]{2,}\s*=/i.test(decoded)) return false;
  if (/(?:javascript|vbscript)\s*:/i.test(decoded)) return false;
  if (/<(?:iframe|object|embed|foreignobject|audio|video)\b/i.test(decoded)) return false;
  return true;
}

/**
 * Validasi dan bersihkan URL untuk atribut `href` atau `src`.
 * Mengembalikan string kosong jika skema berbahaya atau tidak valid.
 * @param {string} rawUrl
 * @param {'href'|'src'} kind
 * @returns {string}
 */
export function sanitizeSafeUrl(rawUrl = '', kind = 'href') {
  if (typeof rawUrl !== 'string') return '';
  const cleaned = rawUrl.replace(/[\u0000-\u001F\u007F]/g, '').trim();
  if (!cleaned) return '';

  // Cek versi tanpa spasi untuk mencegah bypass seperti "java script:"
  const compactLower = cleaned.replace(/\s+/g, '').toLowerCase();
  if (
    compactLower.startsWith('javascript:') ||
    compactLower.startsWith('vbscript:') ||
    compactLower.startsWith('data:text/html') ||
    compactLower.startsWith('data:application/')
  ) {
    return '';
  }

  if (kind === 'src') {
    if (cleaned.startsWith('/') && !cleaned.startsWith('//')) return cleaned;
    if (/^(?:https?:|blob:)/i.test(cleaned)) return cleaned;
    if (/^data:image\/(?:png|jpeg|jpg|gif|webp|bmp);base64,[a-z0-9+/=\s]+$/i.test(cleaned)) {
      return cleaned;
    }
    if (/^data:image\/svg\+xml(?:;[^,]*)?,/i.test(cleaned)) {
      return isSafeSvgDataUrl(cleaned) ? cleaned : '';
    }
    return '';
  }

  // kind === 'href'
  if (cleaned.startsWith('#')) return cleaned;
  if (cleaned.startsWith('/') && !cleaned.startsWith('//')) return cleaned;
  if (/^(?:https?:|mailto:|tel:)/i.test(cleaned)) return cleaned;
  return '';
}

/**
 * Sanitasi string CSS inline agar bebas dari expression(), url(), javascript:, dll.
 * @param {string} rawStyle
 * @param {{ allowCustomProps?: boolean, pasteMode?: boolean }} [options]
 * @returns {string}
 */
export function sanitizeInlineStyle(rawStyle = '', { allowCustomProps = true, pasteMode = false } = {}) {
  if (typeof rawStyle !== 'string' || !rawStyle.trim()) return '';
  const pasteAllowedProps = pasteMode
    ? new Set([
        'text-align', 'vertical-align', 'color', 'background-color', 'background',
        'font-weight', 'font-style', 'text-decoration', 'text-decoration-line',
        'width', 'min-width', 'max-width', 'height', 'min-height',
        'border', 'border-top', 'border-right', 'border-bottom', 'border-left',
        'border-collapse', 'padding', 'margin-left', 'margin-right', 'margin-top', 'margin-bottom',
        'text-indent', 'line-height'
      ])
    : null;

  const out = [];
  const declarations = rawStyle.split(';');
  for (const decl of declarations) {
    const colonIdx = decl.indexOf(':');
    if (colonIdx <= 0) continue;
    const prop = decl.slice(0, colonIdx).trim().toLowerCase();
    const val = decl.slice(colonIdx + 1).replace(/[\u0000-\u001F\u007F]/g, '').trim();
    if (!prop || !val) continue;
    if (!SAFE_CSS_PROP_RE.test(prop)) continue;
    if (prop.startsWith('--') && !allowCustomProps) continue;
    if (pasteAllowedProps && !pasteAllowedProps.has(prop)) continue;
    if (DANGEROUS_CSS_VALUE_RE.test(val)) continue;
    // Blokir komentar CSS bertingkat untuk mencegah obfuscation
    if (/\/\*|\*\//.test(val)) continue;
    out.push(`${prop}: ${val}`);
  }
  return out.join('; ');
}

function preStripDangerousBlocks(rawHtml = '') {
  let str = String(rawHtml || '').replace(/\u0000/g, '');
  str = str.replace(/<!--[\s\S]*?-->/g, ' ');
  str = str.replace(/<\?[\s\S]*?\?>/g, ' ');
  str = str.replace(/<!DOCTYPE[^>]*>/gi, ' ');
  for (let pass = 0; pass < 5; pass++) {
    const next = str.replace(RAW_DANGEROUS_BLOCK_RE, ' ');
    if (next === str) break;
    str = next;
  }
  return str;
}

function sanitizePositiveIntAttr(val, max = 200) {
  const n = parseInt(String(val || ''), 10);
  if (!Number.isFinite(n) || n < 1) return '';
  return String(Math.min(max, n));
}

function sanitizeAttrsForTag(tag, rawAttrs = {}, mode = 'document') {
  const clean = {};
  const tagAllowed = ALLOWED_TAG_ATTRS[tag] || null;
  const isPaste = mode === 'paste';

  for (const [rawKey, rawVal] of Object.entries(rawAttrs || {})) {
    const key = String(rawKey || '').toLowerCase().trim();
    if (!key) continue;
    if (key.startsWith('on') || BANNED_ATTRS.has(key)) continue;

    const val = String(rawVal ?? '');

    if (key === 'id') {
      if (!isPaste && SAFE_DOC_ID_RE.test(val.trim())) {
        clean.id = val.trim();
      }
      continue;
    }

    if (key.startsWith('data-')) {
      if (!SAFE_DATA_ATTR_NAME_RE.test(key)) continue;
      if (isPaste && !PASTE_ALLOWED_DATA_ATTRS.has(key)) continue;
      if (DANGEROUS_ATTR_VALUE_RE.test(val)) continue;
      clean[key] = val;
      continue;
    }

    const isAllowed =
      ALLOWED_GLOBAL_ATTRS.has(key) ||
      (!isPaste && ALLOWED_DOCUMENT_EXTRA_ATTRS.has(key)) ||
      Boolean(tagAllowed && tagAllowed.has(key));
    if (!isAllowed) continue;

    if (key === 'style') {
      const safeCss = sanitizeInlineStyle(val, { allowCustomProps: !isPaste, pasteMode: isPaste });
      if (safeCss) clean.style = safeCss;
      continue;
    }

    if (key === 'href') {
      const safeHref = sanitizeSafeUrl(val, 'href');
      if (safeHref) clean.href = safeHref;
      continue;
    }

    if (key === 'src') {
      const safeSrc = sanitizeSafeUrl(val, 'src');
      if (safeSrc) clean.src = safeSrc;
      continue;
    }

    if (key === 'target') {
      if (val === '_blank' || val === '_self') clean.target = val;
      continue;
    }

    if (key === 'colspan' || key === 'rowspan' || key === 'span' || key === 'start') {
      const safeNum = sanitizePositiveIntAttr(val, key === 'start' ? 9999 : 100);
      if (safeNum) clean[key] = safeNum;
      continue;
    }

    if (key === 'contenteditable' || key === 'spellcheck') {
      const norm = val.toLowerCase().trim();
      if (norm === 'true' || norm === 'false') clean[key] = norm;
      continue;
    }

    if (key === 'class') {
      const safeClasses = val
        .split(/\s+/)
        .map(c => c.trim())
        .filter(c => /^[a-zA-Z0-9_-]{1,64}$/.test(c));
      if (safeClasses.length > 0) clean.class = safeClasses.join(' ');
      continue;
    }

    if (DANGEROUS_ATTR_VALUE_RE.test(val)) continue;
    clean[key] = val;
  }

  if (tag === 'a' && clean.target === '_blank') {
    clean.rel = 'noopener noreferrer';
  }

  return clean;
}

function sanitizeAstNodes(nodes = [], mode = 'document') {
  const out = [];
  for (const node of nodes) {
    if (!node) continue;
    if (node.type === 'text') {
      out.push({ type: 'text', text: node.text || '' });
      continue;
    }
    if (node.type !== 'element') continue;
    const tag = String(node.tag || '').toLowerCase();
    if (!tag || DROP_WITH_CONTENT_TAGS.has(tag)) {
      continue;
    }
    if (tag === 'font') {
      const fontSizeMap = { '1': '8pt', '2': '10pt', '3': '12pt', '4': '14pt', '5': '18pt', '6': '24pt', '7': '36pt' };
      const styleParts = [];
      if (node.attrs?.face) styleParts.push(`font-family: ${String(node.attrs.face).replace(/[;"<>]/g, '').trim()}`);
      if (node.attrs?.color) styleParts.push(`color: ${String(node.attrs.color).replace(/[;"<>]/g, '').trim()}`);
      if (node.attrs?.size) {
        const rawSize = String(node.attrs.size).trim();
        const mappedSize = fontSizeMap[rawSize] || (/^\d+(?:\.\d+)?(?:pt|px)$/i.test(rawSize) ? rawSize : '');
        if (mappedSize) styleParts.push(`font-size: ${mappedSize}`);
      }
      if (node.attrs?.style) styleParts.push(String(node.attrs.style));
      const mergedAttrs = { ...node.attrs, style: styleParts.join('; ') };
      delete mergedAttrs.face;
      delete mergedAttrs.color;
      delete mergedAttrs.size;
      const attrs = sanitizeAttrsForTag('span', mergedAttrs, mode);
      const children = sanitizeAstNodes(node.children || [], mode);
      out.push({
        type: 'element',
        tag: 'span',
        attrs,
        children
      });
      continue;
    }
    if (!ALLOWED_TAGS.has(tag)) {
      // Unwrap tag tidak dikenal (mis. <o:p>, <section>) tanpa membuang teks amannya
      const unwrapped = sanitizeAstNodes(node.children || [], mode);
      out.push(...unwrapped);
      continue;
    }

    const attrs = sanitizeAttrsForTag(tag, node.attrs || {}, mode);
    if (tag === 'img' && !attrs.src) {
      // Buang gambar tanpa sumber valid / berskema berbahaya
      continue;
    }

    const children = sanitizeAstNodes(node.children || [], mode);
    out.push({
      type: 'element',
      tag,
      attrs,
      children
    });
  }
  return out;
}

/**
 * Sanitasi HTML dokumen secara menyeluruh dengan allow-list ketat.
 * Aman untuk dijalankan sebelum menyuntikkan HTML ke `.smart-editable-page`,
 * kanvas Mail Merge, maupun hasil paste dari clipboard/sumber eksternal.
 *
 * @param {string} rawHtml
 * @param {{ mode?: 'document' | 'paste' }} [options]
 * @returns {string}
 */
export function sanitizeDocumentHtml(rawHtml = '', { mode = 'document' } = {}) {
  if (typeof rawHtml !== 'string' || !rawHtml) return '';
  const preStripped = preStripDangerousBlocks(rawHtml);
  const ast = parseHtmlNodes(preStripped);
  const cleanAst = sanitizeAstNodes(ast, mode);
  return serializeHtmlNodes(cleanAst);
}

/**
 * Sanitasi khusus clipboard HTML paste (lebih ketat: buang id, contenteditable,
 * atribut data-* liar, dan hanya sisakan struktur & gaya dasar yang bersih).
 * @param {string} rawHtml
 * @returns {string}
 */
export function sanitizePastedHtml(rawHtml = '') {
  return sanitizeDocumentHtml(rawHtml, { mode: 'paste' });
}
