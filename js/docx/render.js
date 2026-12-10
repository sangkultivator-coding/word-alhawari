/**
 * render.js - Renderer OOXML Microsoft Word (.docx)
 * Mendukung Kop Surat Gambar Banner, Pengaturan Margin Kustom (A4/F4), dan Komponen Surat Resmi.
 */

import { escapeXml, buildTextElement } from '../utils/xml.js';
import { createZipPackage } from '../utils/zip.js';
import { pklProfile } from './profiles/pkl.js';
import { skripsiProfile } from './profiles/skripsi.js';
import { jurnalProfile } from './profiles/jurnal.js';
import { suratDinasProfile } from './profiles/suratDinas.js';
import { buildStylesXml } from './styles.js';
import { buildNumberingXml } from './numbering.js';
import {
  buildKopSuratXml,
  buildKopBannerDrawingXml,
  buildLetterTitleXml,
  buildLetterMetaRecipientXml,
  buildIdentityTableXml,
  buildLetterSignatureXml,
  buildQrDrawingXml,
  buildPictureDrawingXml,
  getRasterImageDimensions,
  parseBase64Image
} from '../letters/builder.js';
import {
  buildPageField,
  buildSeqField,
  buildRefField,
  buildTocBlock,
  buildListOfFiguresBlock,
  buildListOfTablesBlock,
  buildBookmarkStart,
  buildBookmarkEnd
} from './fields.js';
import { cmToTwips, getListStyleSpec, normalizePageNumbering } from '../letters/wordFormat.js';

const suratDinasF4Profile = {
  ...suratDinasProfile,
  id: 'suratDinasF4',
  name: 'Surat Dinas Sekolah (F4 / Folio)',
  page: suratDinasProfile.pageSizes.f4
};

const PROFILES = {
  suratdinas: suratDinasProfile,
  suratdinasf4: suratDinasF4Profile,
  pkl: pklProfile,
  skripsi: skripsiProfile,
  jurnal: jurnalProfile
};

export function getProfile(profileName) {
  const key = (profileName || 'suratDinas').toLowerCase();
  return PROFILES[key] || PROFILES.suratdinas;
}

function normalizeOoxmlHexColor(val) {
  if (!val) return '';
  const raw = String(val).trim();
  if (!raw || raw === 'transparent' || raw === 'inherit') return '';
  const hexMatch = /^#?([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$/.exec(raw);
  if (hexMatch) {
    let h = hexMatch[1].toUpperCase();
    if (h.length === 3) h = h.split('').map(c => c + c).join('');
    return h;
  }
  const rgbMatch = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i.exec(raw);
  if (rgbMatch) {
    const r = Math.min(255, Math.max(0, Number(rgbMatch[1]))).toString(16).padStart(2, '0');
    const g = Math.min(255, Math.max(0, Number(rgbMatch[2]))).toString(16).padStart(2, '0');
    const b = Math.min(255, Math.max(0, Number(rgbMatch[3]))).toString(16).padStart(2, '0');
    return `${r}${g}${b}`.toUpperCase();
  }
  return '';
}

function safeParseEmbeddedImage(dataUrl) {
  if (!dataUrl || typeof dataUrl !== 'string') return null;
  const cleaned = dataUrl.trim().replace(/^([^,]+,)(.+)$/s, (_, head, body) => `${head}${body.replace(/\s+/g, '')}`);
  return parseBase64Image(cleaned);
}

function collectDynamicBodyImages(docModel = {}) {
  const list = [];
  const blocks = Array.isArray(docModel?.blocks) ? docModel.blocks : [];
  let seq = 1;
  blocks.forEach((blk, idx) => {
    if (!blk || (blk.type !== 'image' && blk.type !== 'figure')) return;
    if (!blk.src) return;
    const parsed = safeParseEmbeddedImage(blk.src);
    if (!parsed || !parsed.bytes?.length) return;
    const widthCm = Math.min(16.5, Math.max(1.8, Number(blk.widthCm) || 9.0));
    const heightCm = Math.min(24.0, Math.max(1.2, Number(blk.heightCm) || Math.round(widthCm * 0.65 * 100) / 100));
    const ext = parsed.extension || 'png';
    list.push({
      blockIdx: idx,
      docPrId: 200 + seq,
      relId: `rIdDynImg_${seq}`,
      fileName: `dyn_img_${seq}.${ext}`,
      parsed,
      widthCm,
      heightCm,
      alignment: blk.alignment || 'center',
      wrapMode: blk.wrapMode || 'in_line',
      offsetXCm: Number(blk.offsetXCm) || 0,
      offsetYCm: Number(blk.offsetYCm) || 0,
      caption: String(blk.caption || '').trim(),
      border: Boolean(blk.border)
    });
    seq++;
  });
  return list;
}

/**
 * Mengumpulkan gambar Kop Surat raster (PNG/JPG/WEBP) per blok letterKop (dideduplikasi),
 * mendukung Kop berbeda antar unit (SMK & SMP) dalam satu file Word gabungan.
 */
function collectKopMediaEntries(docModel = {}) {
  const mediaFiles = [];
  const blockKopMap = new Map();
  const seenByUrl = new Map();
  let kopSeq = 0;

  const fallbackRootKop = docModel.letterData?.kopImage || docModel.letterData?.schoolProfile?.kopImage || '';
  const blocks = Array.isArray(docModel?.blocks) ? docModel.blocks : [];

  blocks.forEach((blk, idx) => {
    if (!blk || blk.type !== 'letterKop') return;
    const candidate = blk.image || blk.school?.kopImage || fallbackRootKop || '';
    const parsed = candidate ? safeParseEmbeddedImage(candidate) : null;
    if (!parsed || !parsed.bytes?.length || parsed.extension === 'svg') return;

    const dims = getRasterImageDimensions(parsed.bytes);
    const widthCm = Math.min(18.0, Math.max(12.0, Number(blk.widthCm) || 16.5));
    const heightCm = blk.heightCm
      ? Number(blk.heightCm)
      : (dims ? Number(Math.max(1.8, Math.min(5.5, widthCm * (dims.height / dims.width))).toFixed(2)) : 3.3);

    if (seenByUrl.has(candidate)) {
      const cached = seenByUrl.get(candidate);
      blockKopMap.set(idx, { relId: cached.relId, widthCm, heightCm });
      return;
    }

    kopSeq++;
    const relId = kopSeq === 1 ? 'rIdKop' : `rIdKop_${kopSeq}`;
    const ext = parsed.extension || 'png';
    const fileName = kopSeq === 1 ? `kop.${ext}` : `kop_${kopSeq}.${ext}`;
    const entry = { relId, fileName, parsed, widthCm, heightCm };
    seenByUrl.set(candidate, entry);
    mediaFiles.push(entry);
    blockKopMap.set(idx, { relId, widthCm, heightCm });
  });

  return { mediaFiles, blockKopMap };
}

/**
 * Mengumpulkan semua gambar QR unik per blok signature & TTD digital Admin (dideduplikasi)
 * sehingga Mail Merge gabungan puluhan/ratusan halaman mendukung QR unik tiap halaman.
 */
function collectSignatureMediaEntries(docModel = {}, legacyQrDataUrl = '') {
  const mediaFiles = [];
  const blockRelMap = new Map();
  const seenQrByUrl = new Map();
  const seenAdminByUrl = new Map();
  const seenRightSigByUrl = new Map();
  let qrSeq = 0;
  let adminSeq = 0;
  let rightSigSeq = 0;

  if (legacyQrDataUrl) {
    const parsedLegacy = safeParseEmbeddedImage(legacyQrDataUrl);
    if (parsedLegacy?.bytes?.length) {
      seenQrByUrl.set(legacyQrDataUrl, 'rIdQr');
    }
  }

  const blocks = Array.isArray(docModel?.blocks) ? docModel.blocks : [];
  blocks.forEach((blk, idx) => {
    if (!blk || blk.type !== 'letterSignature') return;
    let qrRelId = '';
    let leftSigRelId = '';
    let rightSigRelId = '';

    if (blk.signatureMode === 'qr' && blk.qrImage) {
      if (seenQrByUrl.has(blk.qrImage)) {
        qrRelId = seenQrByUrl.get(blk.qrImage);
      } else {
        const parsedQr = safeParseEmbeddedImage(blk.qrImage);
        if (parsedQr?.bytes?.length) {
          qrSeq++;
          const relId = qrSeq === 1 && !legacyQrDataUrl ? 'rIdQr' : `rIdSigQr_${qrSeq}`;
          const fileName = relId === 'rIdQr' ? 'qr.png' : `sig_qr_${qrSeq}.${parsedQr.extension || 'png'}`;
          seenQrByUrl.set(blk.qrImage, relId);
          if (relId !== 'rIdQr') {
            mediaFiles.push({ relId, fileName, parsed: parsedQr });
          }
          qrRelId = relId;
        }
      }
    }

    if (blk.showLeftAdminSig && blk.useAdminSigImage !== false && blk.leftSignatureImage) {
      if (seenAdminByUrl.has(blk.leftSignatureImage)) {
        leftSigRelId = seenAdminByUrl.get(blk.leftSignatureImage);
      } else {
        const parsedAdmin = safeParseEmbeddedImage(blk.leftSignatureImage);
        if (parsedAdmin?.bytes?.length) {
          adminSeq++;
          const relId = `rIdSigAdmin_${adminSeq}`;
          const fileName = `sig_admin_${adminSeq}.${parsedAdmin.extension || 'png'}`;
          seenAdminByUrl.set(blk.leftSignatureImage, relId);
          mediaFiles.push({ relId, fileName, parsed: parsedAdmin });
          leftSigRelId = relId;
        }
      }
    }

    if (blk.signatureMode === 'digital' && blk.rightSignatureImage) {
      if (seenRightSigByUrl.has(blk.rightSignatureImage)) {
        rightSigRelId = seenRightSigByUrl.get(blk.rightSignatureImage);
      } else {
        const parsedRight = safeParseEmbeddedImage(blk.rightSignatureImage);
        if (parsedRight?.bytes?.length) {
          rightSigSeq++;
          const relId = `rIdSigRight_${rightSigSeq}`;
          const fileName = `sig_right_${rightSigSeq}.${parsedRight.extension || 'png'}`;
          seenRightSigByUrl.set(blk.rightSignatureImage, relId);
          mediaFiles.push({ relId, fileName, parsed: parsedRight });
          rightSigRelId = relId;
        }
      }
    }

    blockRelMap.set(idx, { qrRelId, leftSigRelId, rightSigRelId });
  });

  return { mediaFiles, blockRelMap };
}

function buildBodyImageDrawingXml(imgSpec) {
  const borderXml = imgSpec.border
    ? '<a:ln w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:ln>'
    : '';
  return buildPictureDrawingXml({
    relId: imgSpec.relId,
    widthCm: imgSpec.widthCm || 9,
    heightCm: imgSpec.heightCm || 6,
    docPrId: imgSpec.docPrId,
    name: imgSpec.fileName,
    fileName: imgSpec.fileName,
    wrapMode: imgSpec.wrapMode || 'in_line',
    offsetXCm: imgSpec.offsetXCm || 0,
    offsetYCm: imgSpec.offsetYCm || 0,
    borderXml
  });
}

function renderRuns(runs = []) {
  return runs.map((run, idx) => {
    const rPrParts = [];
    if (run.fontFamily) {
      const safeFont = escapeXml(String(run.fontFamily));
      rPrParts.push(`<w:rFonts w:ascii="${safeFont}" w:hAnsi="${safeFont}" w:cs="${safeFont}"/>`);
    }
    if (run.bold) rPrParts.push('<w:b/>');
    if (run.italic) rPrParts.push('<w:i/>');
    if (run.underline) rPrParts.push('<w:u w:val="single"/>');
    if (run.strike) rPrParts.push('<w:strike/>');
    if (run.letterSpacing) rPrParts.push(`<w:spacing w:val="${Math.round(Number(run.letterSpacing) * 20)}"/>`);
    if (run.fontSizeHalfPt) {
      rPrParts.push(`<w:sz w:val="${Math.round(Number(run.fontSizeHalfPt))}"/>`);
      rPrParts.push(`<w:szCs w:val="${Math.round(Number(run.fontSizeHalfPt))}"/>`);
    }
    if (run.sup) rPrParts.push('<w:vertAlign w:val="superscript"/>');
    if (run.sub) rPrParts.push('<w:vertAlign w:val="subscript"/>');
    const hexColor = normalizeOoxmlHexColor(run.color);
    if (hexColor) rPrParts.push(`<w:color w:val="${escapeXml(hexColor)}"/>`);
    const hexHighlight = normalizeOoxmlHexColor(run.highlight);
    if (hexHighlight) rPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${escapeXml(hexHighlight)}"/>`);

    const rPrXml = rPrParts.length > 0 ? `<w:rPr>${rPrParts.join('')}</w:rPr>` : '';
    const rawText = String(run.text || '');
    const tabParts = rawText.split('\t');
    const textXml = tabParts.length > 1
      ? tabParts.map(seg => (seg ? buildTextElement(seg) : '')).join('<w:tab/>')
      : buildTextElement(rawText);

    let runXml = `<w:r>${rPrXml}${textXml}</w:r>`;

    if (run.bookmark) {
      const bId = String(idx + 100);
      runXml = `${buildBookmarkStart(bId, run.bookmark)}${runXml}${buildBookmarkEnd(bId)}`;
    }

    return runXml;
  }).join('');
}

function normalizeOoxmlHex(raw, fallback = '') {
  const s = String(raw || '').trim();
  if (!s || /^transparent$/i.test(s) || /^none$/i.test(s)) return fallback;
  const hexMatch = s.match(/^#?([0-9a-f]{3}|[0-9a-f]{6})$/i);
  if (hexMatch) {
    const h = hexMatch[1].toUpperCase();
    return h.length === 3 ? `${h[0]}${h[0]}${h[1]}${h[1]}${h[2]}${h[2]}` : h;
  }
  const rgbMatch = s.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (rgbMatch) {
    const toHex = (n) => Math.max(0, Math.min(255, parseInt(n, 10) || 0)).toString(16).padStart(2, '0').toUpperCase();
    return `${toHex(rgbMatch[1])}${toHex(rgbMatch[2])}${toHex(rgbMatch[3])}`;
  }
  return fallback;
}

function mapLineStyleToOoxml(line) {
  const l = String(line || 'solid').toLowerCase();
  if (l === 'dashed') return 'dashed';
  if (l === 'dotted') return 'dotted';
  if (l === 'double') return 'double';
  return 'single';
}

function pxToOoxmlBorderSz(px, defaultSz = 4, isDouble = false) {
  const n = Number(px);
  if (!Number.isFinite(n) || n <= 0) return String(defaultSz);
  if (isDouble) {
    return String(Math.min(12, Math.max(4, Math.round((n / 2) * 4))));
  }
  if (n === 1) return String(defaultSz);
  return String(Math.min(24, Math.max(4, Math.round(n * 6))));
}

function parseCssBorderSideToOoxml(spec, fallbackColor = '000000') {
  const s = String(spec || '').trim();
  if (!s) return '';
  if (/^none$/i.test(s) || /^0(px|pt)?\b/i.test(s)) return 'w:val="none"';
  const styleMatch = s.match(/\b(double|dashed|dotted|solid)\b/i);
  const ooxmlVal = mapLineStyleToOoxml(styleMatch ? styleMatch[1] : 'solid');
  const pxMatch = s.match(/(\d+(?:\.\d+)?)\s*px/i);
  const ptMatch = s.match(/(\d+(?:\.\d+)?)\s*pt/i);
  const pxVal = pxMatch ? parseFloat(pxMatch[1]) : (ptMatch ? parseFloat(ptMatch[1]) * 1.333 : 1);
  const sz = pxToOoxmlBorderSz(pxVal, 4, ooxmlVal === 'double');
  const colorToken = s.match(/#[0-9a-f]{3,6}|rgba?\([^)]+\)/i);
  const colorHex = normalizeOoxmlHex(colorToken ? colorToken[0] : '', fallbackColor) || fallbackColor;
  return `w:val="${ooxmlVal}" w:sz="${sz}" w:space="0" w:color="${colorHex}"`;
}

function buildTableBordersXml(borderStyle = 'grid', { borderLine = 'solid', borderWidthPx = 1, borderColor = '#000000' } = {}) {
  const lineVal = mapLineStyleToOoxml(borderLine);
  const isDouble = lineVal === 'double';
  const baseSz = pxToOoxmlBorderSz(borderWidthPx, 4, isDouble);
  const thickSz = pxToOoxmlBorderSz(borderWidthPx, 6, isDouble);
  const colorHex = normalizeOoxmlHex(borderColor, '000000') || '000000';

  const b = (val = lineVal, sz = baseSz) => val === 'none'
    ? 'w:val="none"'
    : `w:val="${val}" w:sz="${sz}" w:space="0" w:color="${colorHex}"`;

  if (borderStyle === 'none') {
    return `
      <w:tblBorders>
        <w:top ${b('none')}/><w:bottom ${b('none')}/>
        <w:left ${b('none')}/><w:right ${b('none')}/>
        <w:insideH ${b('none')}/><w:insideV ${b('none')}/>
      </w:tblBorders>
    `.trim();
  }
  if (borderStyle === 'sppd') {
    return `
      <w:tblBorders>
        <w:top ${b(lineVal, thickSz)}/><w:bottom ${b(lineVal, thickSz)}/>
        <w:left ${b('none')}/><w:right ${b('none')}/>
        <w:insideH ${b(lineVal, baseSz)}/><w:insideV ${b(lineVal, baseSz)}/>
      </w:tblBorders>
    `.trim();
  }
  if (borderStyle === 'box') {
    return `
      <w:tblBorders>
        <w:top ${b(lineVal, baseSz)}/><w:bottom ${b(lineVal, baseSz)}/>
        <w:left ${b(lineVal, baseSz)}/><w:right ${b(lineVal, baseSz)}/>
        <w:insideH ${b('none')}/><w:insideV ${b('none')}/>
      </w:tblBorders>
    `.trim();
  }
  if (borderStyle === 'horizontal') {
    return `
      <w:tblBorders>
        <w:top ${b(lineVal, baseSz)}/><w:bottom ${b(lineVal, baseSz)}/>
        <w:left ${b('none')}/><w:right ${b('none')}/>
        <w:insideH ${b(lineVal, baseSz)}/><w:insideV ${b('none')}/>
      </w:tblBorders>
    `.trim();
  }
  if (borderStyle === 'header-only') {
    return `
      <w:tblBorders>
        <w:top ${b(lineVal, thickSz)}/><w:bottom ${b(lineVal, thickSz)}/>
        <w:left ${b('none')}/><w:right ${b('none')}/>
        <w:insideH ${b('none')}/><w:insideV ${b('none')}/>
      </w:tblBorders>
    `.trim();
  }
  return `
    <w:tblBorders>
      <w:top ${b(lineVal, baseSz)}/><w:bottom ${b(lineVal, baseSz)}/>
      <w:left ${b(lineVal, baseSz)}/><w:right ${b(lineVal, baseSz)}/>
      <w:insideH ${b(lineVal, baseSz)}/><w:insideV ${b(lineVal, baseSz)}/>
    </w:tblBorders>
  `.trim();
}

function buildCellBordersXml(borders, { isHeader = false, borderStyle = 'grid', borderLine = 'solid', borderWidthPx = 1, borderColor = '#000000' } = {}) {
  const colorHex = normalizeOoxmlHex(borderColor, '000000') || '000000';
  const sideTags = [];
  const sideOrder = ['top', 'left', 'bottom', 'right'];
  for (const side of sideOrder) {
    let attr = '';
    if (borders && borders[side]) {
      attr = parseCssBorderSideToOoxml(borders[side], colorHex);
    } else if (side === 'bottom' && borderStyle === 'header-only' && isHeader) {
      const lineVal = mapLineStyleToOoxml(borderLine);
      const sz = pxToOoxmlBorderSz(borderWidthPx, 6, lineVal === 'double');
      attr = `w:val="${lineVal}" w:sz="${sz}" w:space="0" w:color="${colorHex}"`;
    }
    if (attr) sideTags.push(`<w:${side} ${attr}/>`);
  }
  if (sideTags.length === 0) return '';
  return `<w:tcBorders>${sideTags.join('')}</w:tcBorders>`;
}

function normalizeTableRowEntry(rowEntry) {
  if (Array.isArray(rowEntry)) {
    return { cells: rowEntry, isHeader: null, minHeightTwips: 0, cantSplit: true };
  }
  if (rowEntry && typeof rowEntry === 'object' && Array.isArray(rowEntry.cells)) {
    const minH = rowEntry.minHeightTwips
      ? Math.round(Number(rowEntry.minHeightTwips))
      : (rowEntry.minHeightCm ? Math.round(Number(rowEntry.minHeightCm) * 567) : 0);
    return {
      cells: rowEntry.cells,
      isHeader: rowEntry.isHeader ?? null,
      minHeightTwips: minH,
      cantSplit: rowEntry.cantSplit !== false
    };
  }
  return { cells: [], isHeader: false, minHeightTwips: 0, cantSplit: true };
}

function normalizeTableCellEntry(cell, fallbackAlign = 'left', fallbackBold = false) {
  if (cell && typeof cell === 'object' && !Array.isArray(cell)) {
    const colspan = Math.max(1, Number(cell.colspan) || 1);
    const rowspan = Math.max(1, Number(cell.rowspan) || 1);
    const align = cell.align || fallbackAlign;
    const bold = cell.bold !== undefined ? Boolean(cell.bold) : fallbackBold;
    const italic = Boolean(cell.italic);
    const underline = Boolean(cell.underline);
    let paragraphs = null;
    if (Array.isArray(cell.paragraphs) && cell.paragraphs.length > 0) {
      paragraphs = cell.paragraphs.map(p => (typeof p === 'string' ? { text: p, align, bold, italic, underline } : { align, bold, italic, underline, ...p }));
    } else if (Array.isArray(cell.lines) && cell.lines.length > 0) {
      paragraphs = cell.lines.map(l => (typeof l === 'string' ? { text: l, align, bold, italic, underline } : { align, bold, italic, underline, ...l }));
    } else {
      const rawText = cell.text !== undefined ? String(cell.text) : '';
      const splitLines = rawText.split(/\r?\n/);
      paragraphs = splitLines.map(lineText => ({ text: lineText, align, bold, italic, underline }));
    }
    return {
      paragraphs,
      colspan,
      rowspan,
      vAlign: cell.vAlign || '',
      shade: normalizeOoxmlHex(cell.shade, ''),
      borders: cell.borders && typeof cell.borders === 'object' ? cell.borders : null,
      qrSlot: Boolean(cell.qrSlot),
      qrCaption: cell.qrCaption || ''
    };
  }
  const splitLines = String(cell ?? '').split(/\r?\n/);
  return {
    paragraphs: splitLines.map(lineText => ({ text: lineText, align: fallbackAlign, bold: fallbackBold })),
    colspan: 1,
    rowspan: 1,
    vAlign: '',
    shade: '',
    borders: null,
    qrSlot: false,
    qrCaption: ''
  };
}

function renderRichTableCellParagraphs(cellObj, { hasQrImage = false, borderStyle = 'grid', cellPadding = 'normal' } = {}) {
  let marTop = borderStyle === 'none' ? 30 : 75;
  let marSide = borderStyle === 'none' ? 60 : 110;
  if (cellPadding === 'compact') {
    marTop = 36;
    marSide = 70;
  } else if (cellPadding === 'relaxed') {
    marTop = 120;
    marSide = 160;
  }
  const pXml = (cellObj.paragraphs || []).map((p) => {
    if (p.qrSlot && hasQrImage) {
      return `
        ${buildQrDrawingXml('rIdQr', 2.0, 2.0)}
        ${p.qrCaption ? `<w:p><w:pPr><w:spacing w:before="0" w:after="20" w:line="200" w:lineRule="auto"/><w:jc w:val="${p.align || 'center'}"/></w:pPr><w:r><w:rPr><w:i/><w:sz w:val="15"/><w:color w:val="166534"/></w:rPr><w:t>${escapeXml(p.qrCaption)}</w:t></w:r></w:p>` : ''}
      `.trim();
    }
    const jc = p.align === 'both' || p.align === 'justify' ? 'both' : (p.align || 'left');
    const runs = Array.isArray(p.runs) && p.runs.length > 0
      ? p.runs.map(r => ({
          ...r,
          bold: r.bold !== undefined ? r.bold : p.bold,
          italic: r.italic !== undefined ? r.italic : p.italic,
          underline: r.underline !== undefined ? r.underline : p.underline,
          fontSizeHalfPt: r.fontSizeHalfPt || p.fontSizeHalfPt
        }))
      : [{
          text: String(p.text ?? ''),
          bold: Boolean(p.bold),
          italic: Boolean(p.italic),
          underline: Boolean(p.underline),
          fontSizeHalfPt: p.fontSizeHalfPt
        }];
    const after = p.spacingAfter !== undefined ? p.spacingAfter : 20;
    const before = p.spacingBefore !== undefined ? p.spacingBefore : 0;
    return `
      <w:p>
        <w:pPr>
          <w:pStyle w:val="Normal"/>
          <w:spacing w:before="${before}" w:after="${after}" w:line="240" w:lineRule="auto"/>
          <w:jc w:val="${jc}"/>
        </w:pPr>
        ${renderRuns(runs)}
      </w:p>
    `.trim();
  }).join('');

  const qrInCellFallback = cellObj.qrSlot && hasQrImage && !(cellObj.paragraphs || []).some(p => p.qrSlot)
    ? buildQrDrawingXml('rIdQr', 2.0, 2.0)
    : '';

  return {
    contentXml: (pXml + qrInCellFallback) || '<w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p>',
    marTop,
    marSide
  };
}

function inferSmartTableColWidthsPct(rawRows = [], numCols = 1, borderStyle = 'grid') {
  if (numCols <= 1) return [100];
  const colMaxLen = Array.from({ length: numCols }, () => 0);
  const colSampleFirst = Array.from({ length: numCols }, () => '');

  for (let rIdx = 0; rIdx < rawRows.length; rIdx++) {
    const cells = rawRows[rIdx]?.cells || [];
    let cPtr = 0;
    for (const rawCell of cells) {
      const cs = Math.max(1, Number(rawCell?.colspan) || 1);
      if (cs === 1 && cPtr < numCols) {
        const txt = typeof rawCell === 'string'
          ? rawCell.trim()
          : (Array.isArray(rawCell?.paragraphs)
              ? rawCell.paragraphs.map(p => p?.text || (p?.runs || []).map(r => r.text).join('')).join(' ').trim()
              : String(rawCell?.text || (rawCell?.runs || []).map(r => r.text).join('') || '').trim());
        if (txt.length > colMaxLen[cPtr]) colMaxLen[cPtr] = txt.length;
        if (rIdx === 0 && !colSampleFirst[cPtr]) colSampleFirst[cPtr] = txt;
      }
      cPtr += cs;
    }
  }

  // Pola 1: 2 kolom label pendek + isi paragraf panjang (mis. "Catatan :" | "Penting: Bagi orang tua...")
  if (numCols === 2 && colMaxLen[0] > 0 && colMaxLen[0] <= 18 && colMaxLen[1] >= Math.max(32, colMaxLen[0] * 2.4)) {
    const p0 = Math.max(12, Math.min(22, Math.round(colMaxLen[0] * 1.45)));
    return [p0, 100 - p0];
  }

  // Pola 2: 3 kolom Identitas / Key : Value (kolom tengah hanya ":")
  if (numCols === 3 && colMaxLen[1] <= 2 && colMaxLen[0] <= 26) {
    const p0 = Math.max(16, Math.min(30, Math.round(colMaxLen[0] * 1.35) + 4));
    const p1 = 4;
    return [p0, p1, 100 - p0 - p1];
  }

  // Pola 3: Tabel bernomor (kolom 0 "No" / "#")
  const hasNoCol = /^(no\.?|#)$/i.test(colSampleFirst[0] || '') || (colMaxLen[0] > 0 && colMaxLen[0] <= 3 && numCols >= 3);
  if (hasNoCol && numCols >= 3) {
    const noPct = 7;
    const weights = colMaxLen.slice(1).map((len, idx) => {
      const hdr = String(colSampleFirst[idx + 1] || '');
      if (/nominal|jumlah|total|nilai|harga|biaya/i.test(hdr) && len <= 22) return 2.8;
      return Math.max(1.5, Math.sqrt(Math.max(4, len)));
    });
    const wSum = weights.reduce((a, b) => a + b, 0) || 1;
    const rest = weights.map(w => Math.max(12, Math.round((w / wSum) * (100 - noPct))));
    const adjSum = rest.reduce((a, b) => a + b, 0);
    rest[0] = Math.max(12, rest[0] + (100 - noPct - adjSum));
    return [noPct, ...rest];
  }

  // Pola umum: bobot proporsional akar panjang teks (agar kolom pendek tidak mengembang 50%)
  const hasStrongAsymmetry = Math.max(...colMaxLen) >= Math.max(24, Math.min(...colMaxLen.map(n => Math.max(1, n))) * 2.5);
  if (borderStyle === 'none' || hasStrongAsymmetry) {
    const weights = colMaxLen.map(len => Math.max(1.2, Math.sqrt(Math.max(3, len))));
    const wSum = weights.reduce((a, b) => a + b, 0) || 1;
    return weights.map(w => Math.max(8, Math.round((w / wSum) * 100)));
  }

  return Array.from({ length: numCols }, () => 100 / numCols);
}

export function renderRichTableXml(block, profile, { hasQrImage = false } = {}) {
  const rawRows = (block.rows || []).map(normalizeTableRowEntry);
  if (rawRows.length === 0) return '';

  const borderStyle = block.borderStyle || 'grid';
  const borderLine = block.borderLine || 'solid';
  const borderWidthPx = Number(block.borderWidthPx) || 1;
  const borderColor = block.borderColor || '#000000';
  const cellPadding = block.cellPadding || 'normal';
  const useHeaderShading = block.headerShading !== undefined ? Boolean(block.headerShading) : (borderStyle === 'grid' && block.headerRow !== false);
  const baseTwips = Math.max(4000, (profile.page?.width || 11906) - (profile.margins?.left || 1418) - (profile.margins?.right || 1134));
  const widthPctFactor = (block.tableWidthPct && Number(block.tableWidthPct) >= 30 && Number(block.tableWidthPct) < 100)
    ? (Number(block.tableWidthPct) / 100)
    : 1;
  const printableTwips = Math.max(3000, Math.round(baseTwips * widthPctFactor));
  const tableJc = ['left', 'center', 'right'].includes(block.tableAlign)
    ? block.tableAlign
    : (widthPctFactor < 1 ? 'left' : 'center');

  // Hitung jumlah kolom maksimal dengan memperhitungkan colspan & rowspan
  const tblColWidths = Array.isArray(block.colWidthsPct) && block.colWidthsPct.length > 0
    ? block.colWidthsPct
    : (Array.isArray(block.colWidths) && block.colWidths.length > 0 ? block.colWidths : null);
  let numCols = tblColWidths ? tblColWidths.length : 0;
  {
    const simTracker = [];
    for (const r of rawRows) {
      let c = 0;
      for (const cell of r.cells) {
        while ((simTracker[c] || 0) > 0) c++;
        const cs = Math.max(1, Number(cell?.colspan) || 1);
        const rs = Math.max(1, Number(cell?.rowspan) || 1);
        if (rs > 1) {
          for (let k = 0; k < cs; k++) simTracker[c + k] = Math.max(simTracker[c + k] || 0, rs - 1);
        }
        c += cs;
        numCols = Math.max(numCols, c);
      }
      for (let k = 0; k < simTracker.length; k++) {
        if (simTracker[k] > 0) simTracker[k]--;
      }
    }
  }
  numCols = Math.max(1, numCols);

  const rawPcts = tblColWidths && tblColWidths.length === numCols
    ? tblColWidths.map(n => Math.max(1, Number(n) || 1))
    : inferSmartTableColWidthsPct(rawRows, numCols, borderStyle);
  const pctSum = rawPcts.reduce((a, b) => a + b, 0) || 100;
  const colWidthsTwips = rawPcts.map(p => Math.round((p / pctSum) * printableTwips));

  const tblGridXml = `<w:tblGrid>${colWidthsTwips.map(w => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`;

  const tracker = Array.from({ length: numCols }, () => 0);
  const rowsXml = rawRows.map((rowEntry, rIdx) => {
    const isHeader = rowEntry.isHeader !== null ? rowEntry.isHeader : (rIdx === 0 && block.headerRow !== false);
    const defaultAlign = isHeader ? 'center' : 'left';
    const cellsXmlParts = [];
    let colPtr = 0;
    let cellIdx = 0;

    while (colPtr < numCols) {
      if (tracker[colPtr] > 0) {
        const w = colWidthsTwips[colPtr] || Math.round(printableTwips / numCols);
        cellsXmlParts.push(`
          <w:tc>
            <w:tcPr>
              <w:tcW w:w="${w}" w:type="dxa"/>
              <w:vMerge/>
            </w:tcPr>
            <w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p>
          </w:tc>
        `.trim());
        tracker[colPtr]--;
        colPtr++;
        continue;
      }

      if (cellIdx >= rowEntry.cells.length) {
        const w = colWidthsTwips[colPtr] || Math.round(printableTwips / numCols);
        cellsXmlParts.push(`
          <w:tc>
            <w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>
            <w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p>
          </w:tc>
        `.trim());
        colPtr++;
        continue;
      }

      const rawCell = rowEntry.cells[cellIdx++];
      const cell = normalizeTableCellEntry(rawCell, defaultAlign, isHeader && (block.headerBold !== false));
      const spanCols = Math.min(cell.colspan, numCols - colPtr);
      let spanWidth = 0;
      for (let k = 0; k < spanCols; k++) {
        spanWidth += colWidthsTwips[colPtr + k] || Math.round(printableTwips / numCols);
        if (cell.rowspan > 1) {
          tracker[colPtr + k] = cell.rowspan - 1;
        }
      }

      const { contentXml, marTop, marSide } = renderRichTableCellParagraphs(cell, { hasQrImage, borderStyle, cellPadding });
      const tcBordersXml = buildCellBordersXml(cell.borders, { isHeader, borderStyle, borderLine, borderWidthPx, borderColor });
      const shadeColor = cell.shade || (isHeader && useHeaderShading ? 'F2F2F2' : '');
      const tcPrParts = [
        `<w:tcW w:w="${spanWidth}" w:type="dxa"/>`,
        spanCols > 1 ? `<w:gridSpan w:val="${spanCols}"/>` : '',
        cell.rowspan > 1 ? '<w:vMerge w:val="restart"/>' : '',
        tcBordersXml,
        shadeColor ? `<w:shd w:val="clear" w:color="auto" w:fill="${escapeXml(shadeColor)}"/>` : '',
        `<w:tcMar><w:top w:w="${marTop}" w:type="dxa"/><w:bottom w:w="${marTop}" w:type="dxa"/><w:left w:w="${marSide}" w:type="dxa"/><w:right w:w="${marSide}" w:type="dxa"/></w:tcMar>`,
        cell.vAlign ? `<w:vAlign w:val="${cell.vAlign === 'middle' ? 'center' : cell.vAlign}"/>` : ''
      ].filter(Boolean).join('');

      cellsXmlParts.push(`<w:tc><w:tcPr>${tcPrParts}</w:tcPr>${contentXml}</w:tc>`);
      colPtr += spanCols;
    }

    const trPrParts = [
      rowEntry.cantSplit ? '<w:cantSplit/>' : '',
      isHeader ? '<w:tblHeader/>' : '',
      rowEntry.minHeightTwips > 0 ? `<w:trHeight w:val="${rowEntry.minHeightTwips}" w:hRule="atLeast"/>` : ''
    ].filter(Boolean).join('');

    return `<w:tr>${trPrParts ? `<w:trPr>${trPrParts}</w:trPr>` : ''}${cellsXmlParts.join('')}</w:tr>`;
  }).join('');

  return `
    <w:tbl>
      <w:tblPr>
        <w:tblStyle w:val="TableNormal"/>
        <w:tblW w:w="${printableTwips}" w:type="dxa"/>
        <w:tblLayout w:type="fixed"/>
        <w:jc w:val="${tableJc}"/>
        ${buildTableBordersXml(borderStyle, { borderLine, borderWidthPx, borderColor })}
      </w:tblPr>
      ${tblGridXml}
      ${rowsXml}
    </w:tbl>
    <w:p><w:pPr><w:spacing w:before="0" w:after="60" w:line="220" w:lineRule="auto"/></w:pPr></w:p>
  `.trim();
}

function buildSectPr(profile, numberFormat = 'none', restartNumbering = false, footerRelId = null, startAt = 1, headerRelId = null) {
  const p = profile.page;
  const m = profile.margins;

  let headerXml = '';
  if (headerRelId) {
    headerXml = `<w:headerReference w:type="default" r:id="${headerRelId}"/>`;
  }

  let footerXml = '';
  if (footerRelId) {
    footerXml = `<w:footerReference w:type="default" r:id="${footerRelId}"/>`;
  }

  let pgNumTypeXml = '';
  const startAttr = (restartNumbering || Number(startAt) > 1) ? ` w:start="${Math.max(1, Number(startAt) || 1)}"` : '';
  if (numberFormat === 'roman' || numberFormat === 'lowerRoman') {
    pgNumTypeXml = `<w:pgNumType w:fmt="lowerRoman"${startAttr}/>`;
  } else if (numberFormat === 'upperRoman') {
    pgNumTypeXml = `<w:pgNumType w:fmt="upperRoman"${startAttr}/>`;
  } else if (numberFormat === 'decimal') {
    pgNumTypeXml = `<w:pgNumType w:fmt="decimal"${startAttr}/>`;
  }

  return `
    <w:sectPr>
      ${headerXml}
      ${footerXml}
      <w:pgSz w:w="${p.width}" w:h="${p.height}" w:orient="${p.orientation}"/>
      <w:pgMar w:top="${m.top}" w:right="${m.right}" w:bottom="${m.bottom}" w:left="${m.left}" w:header="${m.header}" w:footer="${m.footer}"/>
      ${pgNumTypeXml}
    </w:sectPr>
  `.trim();
}

export function renderDocumentBody(doc, profile, hasKopImage = false, hasQrImage = false, customListStartMap = null, dynamicImages = []) {
  const bodyXmlParts = [];
  let figureCounter = 0;
  let tableCounter = 0;
  let bookmarkCounter = 200;
  const dynImgByIdx = new Map((Array.isArray(dynamicImages) ? dynamicImages : []).map(item => [item.blockIdx, item]));

  const isLetter = doc.profile && doc.profile.toLowerCase().startsWith('suratdinas');
  let currentSectionFormat = isLetter ? 'none' : 'none';

  for (let i = 0; i < doc.blocks.length; i++) {
    const block = doc.blocks[i];

    switch (block.type) {
      // 1. KOP SURAT (Prioritas Banner Gambar Kop Raster per Blok; fallback Tabel Profil + Logo)
      case 'letterKop': {
        const kopEntry = dynamicImages?._kopBlockMap?.get(i);
        if (kopEntry?.relId) {
          bodyXmlParts.push(buildKopBannerDrawingXml(kopEntry.relId, kopEntry.widthCm || 16.5, kopEntry.heightCm || 3.3));
        } else if (block.school) {
          bodyXmlParts.push(buildKopSuratXml(block.school, hasKopImage));
        } else if (hasKopImage) {
          bodyXmlParts.push(buildKopBannerDrawingXml('rIdKop', block.widthCm || 16.5, block.heightCm || 3.3));
        }
        break;
      }

      // 2. JUDUL DAN NOMOR SURAT
      case 'letterTitle': {
        bodyXmlParts.push(buildLetterTitleXml(block.title, block.nomor, block.metaRecipient));
        break;
      }

      // 2B. BLOK SIFAT, PERIHAL & KEPADA YTH
      case 'letterMetaRecipient': {
        bodyXmlParts.push(buildLetterMetaRecipientXml(block));
        break;
      }

      // 3. TABEL IDENTITAS SISWA / PEGAWAI
      case 'identityTable': {
        bodyXmlParts.push(buildIdentityTableXml(block.rows || [], block.colWidthsPct || null));
        break;
      }

      // 4. BLOK TANDA TANGAN RESMI
      case 'letterSignature': {
        const sigRel = dynamicImages?._sigRelMap?.get(i) || {};
        const sigPrintableTwips = Math.max(7200, (profile.page?.width || 11906) - (profile.margins?.left || 1418) - (profile.margins?.right || 1134));
        bodyXmlParts.push(buildLetterSignatureXml(block, {
          hasQrImage: hasQrImage || Boolean(sigRel.qrRelId),
          qrRelId: sigRel.qrRelId || (hasQrImage ? 'rIdQr' : ''),
          leftSigRelId: sigRel.leftSigRelId || '',
          rightSigRelId: sigRel.rightSigRelId || '',
          printableTwips: sigPrintableTwips
        }));
        break;
      }

      case 'heading': {
        const lvl = block.level || 1;
        const styleName = `Heading${lvl}`;
        const ilvl = lvl - 1;
        const bId = block.id || `head_${i}`;
        bookmarkCounter++;

        bodyXmlParts.push(`
          <w:p>
            <w:pPr>
              <w:pStyle w:val="${styleName}"/>
              <w:numPr>
                <w:ilvl w:val="${ilvl}"/>
                <w:numId w:val="1"/>
              </w:numPr>
            </w:pPr>
            ${buildBookmarkStart(bookmarkCounter, bId)}
            <w:r>
              <w:t>${escapeXml(block.text)}</w:t>
            </w:r>
            ${buildBookmarkEnd(bookmarkCounter)}
          </w:p>
        `);
        break;
      }

      case 'paragraph': {
        const baseRuns = block.runs || [{ text: block.text || '' }];
        const runs = baseRuns.map((r) => ({
          ...r,
          ...(block.fontFamily && !r.fontFamily ? { fontFamily: block.fontFamily } : {}),
          ...(block.fontSizePt && !r.fontSizeHalfPt ? { fontSizeHalfPt: Math.round(Number(block.fontSizePt) * 2) } : {}),
          ...(block.bold !== undefined && r.bold === undefined ? { bold: Boolean(block.bold) } : {}),
          ...(block.italic !== undefined && r.italic === undefined ? { italic: Boolean(block.italic) } : {}),
          ...(block.underline !== undefined && r.underline === undefined ? { underline: Boolean(block.underline) } : {})
        }));
        const isLetterBody = block.style === 'letterBody' || isLetter;
        const firstLineVal = block.firstLineIndentTwips !== undefined
          ? Number(block.firstLineIndentTwips)
          : (block.firstLineIndentCm !== undefined
              ? cmToTwips(block.firstLineIndentCm)
              : (isLetterBody ? 0 : (profile.typography?.paragraphIndent || 709)));
        const leftIndVal = block.leftIndentTwips !== undefined
          ? Number(block.leftIndentTwips)
          : (block.leftIndentCm !== undefined ? cmToTwips(block.leftIndentCm) : 0);
        const indAttrs = [
          leftIndVal > 0 ? `w:left="${Math.round(leftIndVal)}"` : '',
          firstLineVal > 0 ? `w:firstLine="${Math.round(firstLineVal)}"` : ''
        ].filter(Boolean).join(' ');
        const lineSpacing = block.lineSpacing
          ? Math.round(Number(block.lineSpacing) * 240)
          : (profile.typography?.lineSpacing || 276);
        const spacingAfter = block.spacingAfter !== undefined ? Number(block.spacingAfter) : (isLetterBody ? 100 : (profile.typography?.paragraphSpacingAfter || 120));
        const spacingBefore = block.spacingBefore !== undefined ? Number(block.spacingBefore) : 0;

        bodyXmlParts.push(`
          <w:p>
            <w:pPr>
              <w:pStyle w:val="Normal"/>
              ${indAttrs ? `<w:ind ${indAttrs}/>` : ''}
              <w:spacing w:before="${spacingBefore}" w:line="${lineSpacing}" w:lineRule="auto" w:after="${spacingAfter}"/>
              <w:jc w:val="${((block.alignment || profile.typography?.alignment || 'both') === 'justify' ? 'both' : (block.alignment || profile.typography?.alignment || 'both'))}"/>
            </w:pPr>
            ${renderRuns(runs)}
          </w:p>
        `);
        break;
      }

      case 'list': {
        const spec = getListStyleSpec(block.listStyle, block.ordered !== false);
        const customOverrideId = customListStartMap?.get?.(i);
        const numId = customOverrideId || spec.ooxmlNumId;
        const extraLeft = block.leftIndentCm ? cmToTwips(block.leftIndentCm) : 0;
        const baseLeft = 720 + extraLeft;
        const listSpacing = block.lineSpacing ? Math.round(Number(block.lineSpacing) * 240) : null;
        (block.items || []).forEach(item => {
          const rawRuns = typeof item === 'string'
            ? [{ text: item }]
            : (Array.isArray(item) ? item : [{ text: String(item?.text ?? '') }]);
          const itemRuns = rawRuns.map((r) => ({
            ...r,
            ...(block.fontFamily && !r.fontFamily ? { fontFamily: block.fontFamily } : {}),
            ...(block.fontSizePt && !r.fontSizeHalfPt ? { fontSizeHalfPt: Math.round(Number(block.fontSizePt) * 2) } : {})
          }));
          bodyXmlParts.push(`
            <w:p>
              <w:pPr>
                <w:pStyle w:val="Normal"/>
                <w:numPr>
                  <w:ilvl w:val="0"/>
                  <w:numId w:val="${numId}"/>
                </w:numPr>
                <w:ind w:left="${baseLeft}" w:hanging="360"/>
                ${listSpacing ? `<w:spacing w:line="${listSpacing}" w:lineRule="auto"/>` : ''}
              </w:pPr>
              ${renderRuns(itemRuns)}
            </w:p>
          `);
        });
        break;
      }

      case 'table': {
        tableCounter++;
        const tblCaption = block.caption || `Tabel ${tableCounter}`;
        const bId = block.id || `table_${tableCounter}`;
        bookmarkCounter++;

        if (block.caption) {
          bodyXmlParts.push(`
            <w:p>
              <w:pPr>
                <w:pStyle w:val="Caption"/>
                <w:jc w:val="left"/>
              </w:pPr>
              ${buildBookmarkStart(bookmarkCounter, bId)}
              <w:r><w:t>Tabel </w:t></w:r>
              ${buildSeqField('Tabel', tableCounter)}
              <w:r><w:t>. ${escapeXml(tblCaption)}</w:t></w:r>
              ${buildBookmarkEnd(bookmarkCounter)}
            </w:p>
          `);
        }

        bodyXmlParts.push(renderRichTableXml(block, profile, { hasQrImage }));
        break;
      }

      case 'image': {
        const dynImg = dynImgByIdx.get(i);
        if (dynImg) {
          const jcVal = dynImg.alignment === 'right' || dynImg.alignment === 'float-right'
            ? 'right'
            : (dynImg.alignment === 'left' || dynImg.alignment === 'float-left' ? 'left' : 'center');
          bodyXmlParts.push(`
            <w:p>
              <w:pPr>
                <w:pStyle w:val="Normal"/>
                <w:jc w:val="${jcVal}"/>
                <w:spacing w:before="100" w:after="${dynImg.caption ? 40 : 140}"/>
              </w:pPr>
              <w:r>${buildBodyImageDrawingXml(dynImg)}</w:r>
            </w:p>
          `);
          if (dynImg.caption) {
            bodyXmlParts.push(`
              <w:p>
                <w:pPr>
                  <w:pStyle w:val="Normal"/>
                  <w:jc w:val="${jcVal}"/>
                  <w:spacing w:before="0" w:after="140"/>
                </w:pPr>
                ${renderRuns([{ text: dynImg.caption, italic: true, fontSizeHalfPt: 18, color: '475569' }])}
              </w:p>
            `);
          }
        }
        break;
      }

      case 'divider': {
        const divHex = normalizeOoxmlHexColor(block.color) || '334155';
        const divVal = block.double ? 'double' : 'single';
        const divSz = block.double ? '6' : '12';
        bodyXmlParts.push(`
          <w:p>
            <w:pPr>
              <w:pStyle w:val="Normal"/>
              <w:pBdr>
                <w:bottom w:val="${divVal}" w:sz="${divSz}" w:space="4" w:color="${divHex}"/>
              </w:pBdr>
              <w:spacing w:before="80" w:after="120"/>
            </w:pPr>
          </w:p>
        `);
        break;
      }

      case 'callout':
      case 'blockquote': {
        const cRuns = block.runs?.length ? block.runs : [{ text: String(block.text || '') }];
        const accentHex = normalizeOoxmlHexColor(block.accentColor) || '16A34A';
        const fillHex = normalizeOoxmlHexColor(block.bgColor) || 'F0FDF4';
        bodyXmlParts.push(`
          <w:p>
            <w:pPr>
              <w:pStyle w:val="Normal"/>
              <w:ind w:left="280" w:right="200"/>
              <w:pBdr>
                <w:left w:val="single" w:sz="24" w:space="12" w:color="${accentHex}"/>
                <w:top w:val="single" w:sz="4" w:space="8" w:color="DCFCE7"/>
                <w:bottom w:val="single" w:sz="4" w:space="8" w:color="DCFCE7"/>
                <w:right w:val="single" w:sz="4" w:space="12" w:color="DCFCE7"/>
              </w:pBdr>
              <w:shd w:val="clear" w:color="auto" w:fill="${fillHex}"/>
              <w:spacing w:before="100" w:line="276" w:lineRule="auto" w:after="140"/>
              <w:jc w:val="${(block.alignment || 'left') === 'justify' ? 'both' : (block.alignment || 'left')}"/>
            </w:pPr>
            ${renderRuns(cRuns)}
          </w:p>
        `);
        break;
      }

      case 'figure': {
        figureCounter++;
        const figCaption = block.caption || `Gambar ${figureCounter}`;
        const bId = block.id || `fig_${figureCounter}`;
        bookmarkCounter++;
        const dynFig = dynImgByIdx.get(i);

        bodyXmlParts.push(`
          <w:p>
            <w:pPr>
              <w:pStyle w:val="Normal"/>
              <w:jc w:val="center"/>
              <w:spacing w:before="120" w:after="120"/>
            </w:pPr>
            ${dynFig
              ? `<w:r>${buildBodyImageDrawingXml(dynFig)}</w:r>`
              : `<w:r><w:rPr><w:b/><w:color w:val="666666"/></w:rPr><w:t>[ Ilustrasi: ${escapeXml(figCaption)} ]</w:t></w:r>`
            }
          </w:p>
          <w:p>
            <w:pPr>
              <w:pStyle w:val="Caption"/>
              <w:jc w:val="center"/>
            </w:pPr>
            ${buildBookmarkStart(bookmarkCounter, bId)}
            <w:r><w:t>Gambar </w:t></w:r>
            ${buildSeqField('Gambar', figureCounter)}
            <w:r><w:t>. ${escapeXml(figCaption)}</w:t></w:r>
            ${buildBookmarkEnd(bookmarkCounter)}
          </w:p>
        `);
        break;
      }

      case 'pageBreak': {
        bodyXmlParts.push(`
          <w:p>
            <w:r><w:br w:type="page"/></w:r>
          </w:p>
        `);
        break;
      }

      case 'sectionBreak': {
        const nextFmt = block.numberFormat || 'decimal';
        const restart = block.restart !== false;
        let footerId = currentSectionFormat === 'none' ? null : (currentSectionFormat === 'roman' ? 'rIdFooter1' : 'rIdFooter2');

        bodyXmlParts.push(`
          <w:p>
            <w:pPr>
              ${buildSectPr(profile, currentSectionFormat, restart, footerId)}
            </w:pPr>
          </w:p>
        `);
        currentSectionFormat = nextFmt;
        break;
      }

      case 'toc':
        bodyXmlParts.push(buildTocBlock(block.title || 'DAFTAR ISI'));
        break;
      case 'listOfFigures':
        bodyXmlParts.push(buildListOfFiguresBlock(block.title || 'DAFTAR GAMBAR'));
        break;
      case 'listOfTables':
        bodyXmlParts.push(buildListOfTablesBlock(block.title || 'DAFTAR TABEL'));
        break;

      case 'reference': {
        const bId = block.id || `ref_${i}`;
        bookmarkCounter++;
        bodyXmlParts.push(`
          <w:p>
            <w:pPr>
              <w:pStyle w:val="Normal"/>
              <w:ind w:left="720" w:hanging="720"/>
              <w:spacing w:line="240" w:lineRule="auto" w:after="120"/>
            </w:pPr>
            ${buildBookmarkStart(bookmarkCounter, bId)}
            <w:r><w:t>${escapeXml(block.text)}</w:t></w:r>
            ${buildBookmarkEnd(bookmarkCounter)}
          </w:p>
        `);
        break;
      }

      case 'citation': {
        bodyXmlParts.push(`<w:p><w:r><w:t>[${escapeXml(block.refId)}]</w:t></w:r></w:p>`);
        break;
      }

      case 'crossRef': {
        bodyXmlParts.push(`
          <w:p>
            <w:r><w:t>${escapeXml(block.prefix || '')} </w:t></w:r>
            ${buildRefField(block.targetId, '1')}
          </w:p>
        `);
        break;
      }

      default:
        break;
    }
  }

  const finalPn = normalizePageNumbering(
    doc.pageNumbering || doc.pageSetup?.pageNumbering || doc.letterData?.options?.pageNumbering || profile.pageNumbering
  );
  const finalHf = doc.headerFooter || doc.pageSetup?.headerFooter || doc.letterData?.options?.headerFooter || null;
  const finalWm = doc.watermark || doc.pageSetup?.watermark || doc.letterData?.options?.watermark || null;
  const hasCustomHeader = Boolean(finalHf?.headerText?.trim() || (finalWm?.enabled && finalWm?.text?.trim()));
  const hasCustomFooter = Boolean(finalHf?.footerText?.trim());
  const finalSectFmt = finalPn.enabled ? (finalPn.format || 'decimal') : currentSectionFormat;
  const finalStartAt = finalPn.enabled ? (finalPn.startAt || 1) : 1;
  const finalFooterRelId = finalPn.enabled
    ? (finalPn.position === 'bottom-center' ? 'rIdFooter1' : (finalPn.position === 'bottom-right' ? 'rIdFooter2' : (hasCustomFooter ? 'rIdFooter1' : null)))
    : (hasCustomFooter ? 'rIdFooter1' : null);
  const finalHeaderRelId = (finalPn.enabled && finalPn.position === 'top-right') || hasCustomHeader ? 'rIdHeader1' : null;
  const finalSectPr = buildSectPr(profile, finalSectFmt, finalStartAt > 1, finalFooterRelId, finalStartAt, finalHeaderRelId);

  return `
    <w:body>
      ${bodyXmlParts.join('\n')}
      ${finalSectPr}
    </w:body>
  `.trim();
}

export function buildDocumentXml(doc, profile, hasKopImage = false, hasQrImage = false, customListStartMap = null, dynamicImages = []) {
  const bodyXml = renderDocumentBody(doc, profile, hasKopImage, hasQrImage, customListStartMap, dynamicImages);
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
            xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">
  ${bodyXml}
</w:document>`.trim();
}

export function buildContentTypesXml(hasKopImage = false, hasQrImage = false, dynamicImages = []) {
  const hasAnyImage = hasKopImage || hasQrImage || (Array.isArray(dynamicImages) && dynamicImages.length > 0);
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${hasAnyImage ? '<Default Extension="png" ContentType="image/png"/><Default Extension="jpg" ContentType="image/jpeg"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="webp" ContentType="image/webp"/><Default Extension="gif" ContentType="image/gif"/><Default Extension="bmp" ContentType="image/bmp"/><Default Extension="svg" ContentType="image/svg+xml"/>' : ''}
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
  <Override PartName="/word/footer2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>`.trim();
}

export function buildRootRelsXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`.trim();
}

export function buildDocRelsXml(hasKopImage = false, hasQrImage = false, dynamicImages = [], hasFallbackKopFile = false) {
  const dynRels = (Array.isArray(dynamicImages) ? dynamicImages : [])
    .map(img => `<Relationship Id="${escapeXml(img.relId)}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${escapeXml(img.fileName)}"/>`)
    .join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
  <Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
  <Relationship Id="rIdHeader1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
  <Relationship Id="rIdFooter1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rIdFooter2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer2.xml"/>
  ${hasKopImage ? '<Relationship Id="rIdLogo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>' : ''}
  ${hasFallbackKopFile ? '<Relationship Id="rIdKop" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/kop.png"/>' : ''}
  ${hasQrImage ? '<Relationship Id="rIdQr" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/qr.png"/>' : ''}
  ${dynRels}
</Relationships>`.trim();
}

export function buildSettingsXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:updateFields w:val="true"/>
  <w:defaultTabStop w:val="720"/>
</w:settings>`.trim();
}

export function buildHeader1Xml(headerFooter = null, includePageNum = true, watermark = null) {
  const headerText = String(headerFooter?.headerText || '').trim();
  const hAlign = ['left', 'center', 'right'].includes(String(headerFooter?.headerAlign || '').toLowerCase())
    ? String(headerFooter.headerAlign).toLowerCase()
    : 'right';
  const hasWm = Boolean(watermark?.enabled && String(watermark?.text || '').trim());
  const wmText = escapeXml(String(watermark?.text || '').trim());
  const wmColor = escapeXml(String(watermark?.color || '#64748B'));
  const wmOpacity = Math.max(0.06, Math.min(0.45, Number(watermark?.opacity) || 0.16));
  const wmPictXml = hasWm
    ? `
  <w:p>
    <w:r>
      <w:pict>
        <v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e">
          <v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/></v:formulas>
          <v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/>
          <v:textpath on="t" fitshape="t"/>
          <v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/></v:handles>
          <o:lock v:ext="edit" text="t" shapetype="t"/>
        </v:shapetype>
        <v:shape id="PowerPlusWaterMarkObject1" o:spid="_x0000_s2049" type="#_x0000_t136"
          style="position:absolute;margin-left:0;margin-top:0;width:468pt;height:117pt;rotation:315;z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin"
          o:allowincell="f" fillcolor="${wmColor}" stroked="f">
          <v:fill opacity="${wmOpacity}"/>
          <v:textpath style="font-family:'Calibri';font-size:1pt" string="${wmText}"/>
        </v:shape>
      </w:pict>
    </w:r>
  </w:p>`
    : '';
  const textXml = headerText
    ? `<w:r><w:rPr><w:color w:val="475569"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">${escapeXml(headerText)}</w:t></w:r>${includePageNum ? '<w:r><w:t xml:space="preserve">   </w:t></w:r>' : ''}`
    : '';
  const pageXml = includePageNum ? buildPageField() : '';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
       xmlns:v="urn:schemas-microsoft-com:vml"
       xmlns:o="urn:schemas-microsoft-com:office:office">
  ${wmPictXml}
  ${(textXml || pageXml) ? `<w:p><w:pPr><w:pStyle w:val="Header"/><w:jc w:val="${hAlign}"/></w:pPr>${textXml}${pageXml}</w:p>` : ''}
</w:hdr>`.trim();
}

export function buildFooter1Xml(headerFooter = null, includePageNum = true) {
  const footerText = String(headerFooter?.footerText || '').trim();
  const fAlign = ['left', 'center', 'right'].includes(String(headerFooter?.footerAlign || '').toLowerCase())
    ? String(headerFooter.footerAlign).toLowerCase()
    : 'center';
  const textXml = footerText
    ? `<w:r><w:rPr><w:color w:val="475569"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">${escapeXml(footerText)}</w:t></w:r>${includePageNum ? '<w:r><w:t xml:space="preserve">   •   </w:t></w:r>' : ''}`
    : '';
  const pageXml = includePageNum ? buildPageField() : '';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:pStyle w:val="Footer"/><w:jc w:val="${textXml && !includePageNum ? fAlign : 'center'}"/></w:pPr>
    ${textXml}${pageXml}
  </w:p>
</w:ftr>`.trim();
}

export function buildFooter2Xml(headerFooter = null, includePageNum = true) {
  const footerText = String(headerFooter?.footerText || '').trim();
  const textXml = footerText
    ? `<w:r><w:rPr><w:color w:val="475569"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">${escapeXml(footerText)}</w:t></w:r>${includePageNum ? '<w:r><w:t xml:space="preserve">   •   </w:t></w:r>' : ''}`
    : '';
  const pageXml = includePageNum ? buildPageField() : '';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p>
    <w:pPr><w:pStyle w:val="Footer"/><w:jc w:val="right"/></w:pPr>
    ${textXml}${pageXml}
  </w:p>
</w:ftr>`.trim();
}

/**
 * Fungsi Utama: Merender Document Model JSON menjadi paket berkas .docx
 */
export async function renderDocx(docModel, outputType = 'blob') {
  let profile = { ...getProfile(docModel.profile) };
  profile.page = { ...(profile.page || {}) };
  profile.fonts = { ...(profile.fonts || {}) };
  profile.typography = { ...(profile.typography || {}) };
  const setup = docModel.pageSetup || docModel.letterData?.options || {};

  // 1. Terapkan ukuran kertas kustom (A4, F4, Letter, Legal)
  const paperKey = (docModel.paperSize || setup.paperSize || 'a4').toLowerCase();
  if (profile.pageSizes && profile.pageSizes[paperKey]) {
    profile.page = { ...profile.pageSizes[paperKey] };
  }

  // 2. Terapkan orientasi kertas (portrait / landscape)
  const orientation = (docModel.orientation || setup.orientation || 'portrait').toLowerCase();
  if (orientation === 'landscape') {
    const origW = profile.page.width;
    const origH = profile.page.height;
    profile.page.width = Math.max(origW, origH);
    profile.page.height = Math.min(origW, origH);
    profile.page.orientation = 'landscape';
  }

  // 3. Terapkan margin kustom
  const customM = docModel.customMargins || setup.margins;
  if (customM) {
    const toTwips = (val) => {
      const n = Number(val);
      if (!Number.isFinite(n) || n < 0) return undefined;
      return n <= 25 ? Math.round(n * 567) : Math.round(n);
    };
    profile.margins = {
      ...profile.margins,
      ...(customM.top !== undefined && toTwips(customM.top) !== undefined ? { top: toTwips(customM.top) } : {}),
      ...(customM.bottom !== undefined && toTwips(customM.bottom) !== undefined ? { bottom: toTwips(customM.bottom) } : {}),
      ...(customM.left !== undefined && toTwips(customM.left) !== undefined ? { left: toTwips(customM.left) } : {}),
      ...(customM.right !== undefined && toTwips(customM.right) !== undefined ? { right: toTwips(customM.right) } : {})
    };
  }

  // 4. Terapkan tipografi global & penomoran halaman Word
  const rawFontFamily = docModel.fontFamily || setup.fontFamily;
  if (rawFontFamily) {
    profile.fonts.primary = String(rawFontFamily);
    profile.fonts.heading = String(rawFontFamily);
  }
  const rawFontSize = parseFloat(docModel.fontSize || setup.fontSize);
  if (Number.isFinite(rawFontSize) && rawFontSize >= 8 && rawFontSize <= 72) {
    profile.typography.bodySize = Math.round(rawFontSize * 2);
  }
  const rawLineSpacing = parseFloat(docModel.lineSpacing || setup.lineSpacing);
  if (Number.isFinite(rawLineSpacing) && rawLineSpacing >= 0.8 && rawLineSpacing <= 3.5) {
    profile.typography.lineSpacing = Math.round(rawLineSpacing * 240);
  }
  const rawParaSpacing = docModel.paragraphSpacing ?? setup.paragraphSpacing;
  if (rawParaSpacing !== undefined && rawParaSpacing !== null && Number.isFinite(Number(rawParaSpacing))) {
    profile.typography.paragraphSpacingAfter = Math.round(Number(rawParaSpacing) * 20);
  }
  const rawPn = docModel.pageNumbering ?? setup.pageNumbering;
  if (rawPn !== undefined) {
    profile.pageNumbering = normalizePageNumbering(rawPn, profile.pageNumbering);
  }

  // 5. Kumpulkan override startAt untuk list bernomor (startAt > 1)
  const customNumberingOverrides = [];
  const customListStartMap = new Map();
  (docModel.blocks || []).forEach((blk, idx) => {
    if (!blk || blk.type !== 'list') return;
    const startAt = Math.max(1, parseInt(blk.startAt || 1, 10) || 1);
    if (startAt <= 1) return;
    const spec = getListStyleSpec(blk.listStyle, blk.ordered !== false);
    if (spec.abstractNumId) {
      const customNumId = String(20 + customNumberingOverrides.length);
      customListStartMap.set(idx, customNumId);
      customNumberingOverrides.push({
        numId: customNumId,
        abstractNumId: spec.abstractNumId,
        startAt
      });
    }
  });

  // Cari gambar banner kop surat (multi-unit) maupun logo sekolah fallback
  const kopMedia = collectKopMediaEntries(docModel);
  const kopBlock = (docModel.blocks || []).find(b => b.type === 'letterKop');
  const logoFallbackUrl = kopBlock?.school?.logo || docModel.letterData?.schoolProfile?.logo || kopBlock?.image || docModel.letterData?.kopImage || kopBlock?.school?.kopImage || docModel.letterData?.schoolProfile?.kopImage || '';
  let logoParsed = logoFallbackUrl ? safeParseEmbeddedImage(logoFallbackUrl) : null;
  if (logoParsed && logoParsed.extension === 'svg' && kopMedia.mediaFiles[0]?.parsed) {
    logoParsed = kopMedia.mediaFiles[0].parsed;
  }

  // Cari gambar Barcode QR pengesahan jika signatureMode === 'qr'
  const firstQrBlk = (docModel.blocks || []).find(b => b.type === 'letterSignature' && b.signatureMode === 'qr' && b.qrImage);
  const qrDataUrl = docModel.qrSignatureOverlay?.qrImage || firstQrBlk?.qrImage || '';
  const qrParsed = qrDataUrl ? safeParseEmbeddedImage(qrDataUrl) : null;

  const hasKopLogo = Boolean(logoParsed && logoParsed.bytes?.length && logoParsed.extension !== 'svg');
  const hasQrImage = !!qrParsed;
  const bodyImages = collectDynamicBodyImages(docModel);
  const sigMedia = collectSignatureMediaEntries(docModel, qrDataUrl);
  const dynamicImages = [...kopMedia.mediaFiles, ...bodyImages, ...sigMedia.mediaFiles];
  dynamicImages._sigRelMap = sigMedia.blockRelMap;
  dynamicImages._kopBlockMap = kopMedia.blockKopMap;

  const docxHeaderFooter = docModel.headerFooter || setup.headerFooter || null;
  const docxWatermark = docModel.watermark || setup.watermark || null;
  const docxPn = normalizePageNumbering(rawPn, profile.pageNumbering);

  const hasFallbackKopFile = hasKopLogo && kopMedia.mediaFiles.length === 0;
  const includeFooterPn = Boolean(docxPn.enabled && docxPn.position !== 'top-right');

  const files = {
    '[Content_Types].xml': buildContentTypesXml(hasKopLogo, hasQrImage, dynamicImages),
    '_rels/.rels': buildRootRelsXml(),
    'word/_rels/document.xml.rels': buildDocRelsXml(hasKopLogo, hasQrImage, dynamicImages, hasFallbackKopFile),
    'word/settings.xml': buildSettingsXml(),
    'word/styles.xml': buildStylesXml(profile),
    'word/numbering.xml': buildNumberingXml(customNumberingOverrides),
    'word/header1.xml': buildHeader1Xml(docxHeaderFooter, Boolean(docxPn.enabled && docxPn.position === 'top-right'), docxWatermark),
    'word/footer1.xml': buildFooter1Xml(docxHeaderFooter, includeFooterPn),
    'word/footer2.xml': buildFooter2Xml(docxHeaderFooter, includeFooterPn),
    'word/document.xml': buildDocumentXml(docModel, profile, hasKopLogo, hasQrImage, customListStartMap, dynamicImages)
  };

  if (hasKopLogo) {
    files['word/media/logo.png'] = logoParsed.bytes;
    if (kopMedia.mediaFiles.length === 0) {
      files['word/media/kop.png'] = logoParsed.bytes;
    }
  }

  if (hasQrImage) {
    files['word/media/qr.png'] = qrParsed.bytes;
  }

  for (const dynImg of dynamicImages) {
    files[`word/media/${dynImg.fileName}`] = dynImg.parsed.bytes;
  }

  return createZipPackage(files, outputType);
}
