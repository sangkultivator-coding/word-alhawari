/**
 * smartWordCanvas.js - Kanvas Editor Surat Word Pro (Mode Dokumen Berkelanjutan Multi-Halaman)
 *
 * Fitur utama:
 * - Editor konten bebas (free-flow MS Word style): TIDAK membagi tiap paragraf ke dalam kotak/blok terpisah.
 *   Pengguna dapat mengetik, menyeleksi teks lintas judul/paragraf/tabel/penutup, Enter, Backspace,
 *   Ctrl+A, dan Copy-Paste persis seperti Microsoft Word asli.
 * - Multi-Halaman Dinamis: otomatis mengalirkan konten ke Halaman 2, 3, dst. bila melebihi 1 kertas
 *   (A4 / F4 / Letter / Legal), mendukung penambahan halaman manual (+ Halaman / Ctrl+Enter), hapus halaman,
 *   serta ekspor .docx (<w:br w:type="page"/>) dan Cetak PDF multi-halaman utuh.
 * - Paritas Penuh Fitur Sistem + AI Copilot: Quick AI Edit, AI Copilot Surat Sekolah (Buat Baru, Edit Terbuka,
 *   Rapihkan Dokumen, PUEBI, Tanggal Hari Ini), Gudang API & Basis Pengetahuan, Galeri Kop Surat, Gudang Surat,
 *   Buku Agenda Surat Keluar dengan penomoran otomatis berurutan, Impor .docx, dan Pengaturan Kertas/Margin.
 *
 * Catatan: Modul ini terpisah 100% dari js/ui/wordCanvas.js agar kanvas lama tetap stabil tanpa perubahan.
 */

import { store, computeDefaultDesktopZoom } from '../state.js';
import { showToast } from './notification.js';
import {
  uiIcon,
  ICON_GALLERY, ICON_EYE, ICON_EYE_OFF, ICON_UPLOAD,
  ICON_SAVE, ICON_SEND_OUT, ICON_SPARKLE, ICON_WAND,
  ICON_CONVERT, ICON_SETTINGS, ICON_RULER, ICON_SHADING,
  ICON_ALIGN_LEFT, ICON_ALIGN_CENTER, ICON_ALIGN_RIGHT, ICON_ALIGN_JUSTIFY,
  ICON_LIST_BULLET, ICON_LIST_NUMBER, ICON_OUTDENT, ICON_INDENT,
  ICON_ERASER, ICON_TABLE, ICON_UNDO, ICON_REDO, ICON_PILCROW,
  ICON_GLOBE, ICON_MAXIMIZE, ICON_CASE, ICON_PORTRAIT,
  ICON_MAIL, ICON_FOLDER, ICON_BUILDING, ICON_ID_CARD,
  ICON_BRIEFCASE, ICON_USERS, ICON_CALENDAR, ICON_TARGET,
  ICON_PLUS, ICON_BOT_SPARK, ICON_OPEN_BOOK, ICON_PENCIL_NOTE,
  ICON_CLIPBOARD_CHECK, ICON_PAGE_ADD, ICON_COPY_DOC, ICON_DOC_UPLOAD,
  ICON_REFRESH, ICON_SCISSORS, ICON_PASTE, ICON_PAINTBRUSH,
  ICON_IMAGE, ICON_SHAPES, ICON_LINK, ICON_MINUS, ICON_PAGE_BREAK,
  ICON_COLUMNS, ICON_BORDERS, ICON_LINE_SPACING, ICON_CALLOUT,
  ICON_PDF, ICON_SPREADSHEET, ICON_GRADUATION, ICON_QR,
  ICON_HEADER_FOOTER, ICON_HASH, ICON_PALETTE, ICON_SPELLCHECK,
  ICON_FOCUS, ICON_FIT_WIDTH, ICON_FIT_PAGE, ICON_PANEL_LEFT,
  ICON_PANEL_RIGHT, ICON_CHEVRON_UP, ICON_CHEVRON_DOWN, ICON_TRASH,
  ICON_SEARCH, ICON_HISTORY, ICON_PRINTER, ICON_DOWNLOAD, ICON_DOC
} from './icons.js';
import {
  getPersistedPanelPrefs,
  saveNavCollapsed,
  saveRibbonCollapsed,
  attachPanelResizer,
  renderHorizontalCmRuler,
  renderVerticalCmRuler,
  syncZoomedPaperBox,
  extractDocumentOutline,
  attachFloatingSelectionToolbar,
  dispatchHeaderDocMeta,
  toggleFixedRibbonPopover,
  closeFixedRibbonPopover,
  closeAllFixedRibbonPopovers,
  toggleAppFullscreen,
  attachCanvasPinchAndWheelZoom,
  STORAGE_KEYS
} from './workspaceShellHelper.js';
import { parseDocxForEditing, convertDocxToDocumentModel } from '../docx/patch.js';
import { DEFAULT_KOP_DATA_URL } from '../letters/defaultKop.js';
import { matchesSmartQuery } from '../utils/smartSearch.js';
import { generateLetterNumber, formatSmartNomorSurat, detectLetterTypeCode, LETTER_TYPE_CODES } from '../letters/numbering.js';
import { extractDocumentMetadata, buildDocumentDownloadFilename } from '../letters/smartNaming.js';
import { prepareDocModelForDocxExport } from '../letters/imageMedia.js';
import { exportPaperSheetsToPdf, exportDocModelToVectorPdf } from '../utils/pdfExport.js';
import { sanitizeDocumentHtml, sanitizePastedHtml, sanitizeSafeUrl } from '../utils/htmlSanitizer.js';
import {
  createAutoRecoverController,
  openAutoRecoverModal,
  openProseMirrorWorkspaceModal
} from './unifiedEditorBridge.js';
import {
  getSchoolCodeFromProfile,
  detectTargetUnitFromText,
  resolveDocumentSchoolProfile,
  resolveSchoolProfileForUnit,
  adaptDocumentModelForUnit,
  adaptTextForSchoolUnit
} from '../letters/schoolProfile.js';
import { callAiWithValidation, polishMessyDocumentWithAi, editDocumentWithAi, convertAiBlocksToDocumentBlocks } from '../ai/client.js';
import { COPILOT_SYSTEM_PROMPT, buildCopilotUserPrompt } from '../ai/prompts.js';
import { summarizeKnowledgeBaseStats, describeAiMatchFeedback } from '../ai/knowledgeBase.js';
import { extractClipboardImageFiles, processEmbeddedImageSource, clampImageWidthCm } from '../letters/imageMedia.js';
import { buildDocImageFigureHtml, attachInteractiveImages, attachInteractiveSignatureElements, normalizeWrapMode } from './imageCanvasHelper.js';
import { renderCanvasVaultBadge, openLockedMasterSaveChoiceModal, buildMetaAutoScanBarHtml, buildVaultSaveScanBarHtml, buildVaultCategoryOptionsHtml, wireMetaAutoScanBar } from './vaultSaveHelper.js';
import { mountCompactChatDrawer } from './aiChatWorkspace.js';
import { renderDocx } from '../docx/render.js';
import { downloadFile } from '../utils/download.js';
import { applySignatureModeToDocModel, buildSignerSelectionInfo, formatSignerNipLine } from '../letters/verification.js';
import { canSignWithRole, resolveDefaultAllowedSignerRole } from '../auth/permissions.js';
import {
  openPrintSignatureChoiceModal,
  buildSignerRoleSelectorHtml,
  wireArchiveFormatSelector,
  readArchiveChoiceFromRoot,
  readSelectedSignerRoleFromRoot,
  scanDocumentBracketPlaceholders,
  jumpToFirstBracketPlaceholder,
  attachAuthorizeModalAccessibility,
  authorizeAndRecordOutgoing,
  issueCanvasQrOnly,
  updateExistingOutgoingFromEditor,
  requestAccForOutgoing,
  refreshActiveCanvasQr,
  removeActiveCanvasQr,
  printWithTemporaryQrOverlay,
  openVectorPdfPrintPreviewModal,
  syncGlobalPrintPageStyle
} from './printChoiceModal.js';
import { buildSuratTugasSppdDocModel } from '../letters/templates/suratTugasSppd.js';
import { attachInteractiveTables } from './tableInteraction.js';
import {
  buildAdvancedTableContextBarHtml,
  attachAdvancedTableController,
  openCustomTableBuilderModal,
  normalizeHexColor
} from './tableToolsEngine.js';
import {
  computePrintableDimsMm,
  mountInteractiveFloatingQr,
  updateCanvasQrToggleButton,
  normalizeQrPlacement,
  findPreferredSignatureQrPlacement,
  calibratePlacementFromDom,
  measureQrDomAnchor
} from './qrFloatingHelper.js';
import {
  escapeHtmlText,
  decodeHtmlEntities,
  parseHtmlNodes,
  getNodePlainText
} from '../utils/htmlAst.js';
import {
  shouldAllowLayoutRestructure,
  buildSurgicalIndexFromSmartPages,
  applySurgicalPatchesToSmartPages
} from '../ai/surgicalEdit.js';
import {
  SUPPORTED_PAPER_SIZES,
  SUPPORTED_FONT_FAMILIES,
  LIST_STYLE_CONFIG,
  PAGE_NUMBERING_DEFAULT,
  HEADER_FOOTER_DEFAULT,
  WATERMARK_DEFAULT,
  cssLenToCm,
  normalizeAlignment,
  normalizeFontFamily,
  normalizeListStyle,
  getListStyleSpec,
  parseListNodeMeta,
  formatPageNumberLabel,
  normalizePageNumbering,
  normalizeHeaderFooter,
  normalizeWatermark,
  normalizePageSetupOptions,
  extractPageSetupFromAiPayload
} from '../letters/wordFormat.js';
import { requestAccCloud } from '../sync/workspaceClient.js';
import { setLastKnownSyncRev } from '../sync/liveSync.js';

const SMART_ICON_SEARCH = `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="11" cy="11" r="8"/><line x1="21" y1="21" x2="16.65" y2="16.65"/></svg>`;
const SMART_ICON_HISTORY = `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/></svg>`;

export { escapeHtmlText, decodeHtmlEntities, parseHtmlNodes };

/**
 * Membersihkan HTML halaman Word Pro sebelum disimpan ke Gudang Surat / Cloud
 * agar bebas dari class seleksi/drag editor sementara & overlay QR melayang,
 * serta menormalkan tag <font> menjadi <span style="..."> yang konsisten 1:1.
 */
export function cleanSmartPageHtmlForStorage(rawHtml = '') {
  const withoutFloatingQr = String(rawHtml || '').replace(
    /<div[^>]*(?:data-floating-qr|data-qr-floating)=["']?(?:true|1)["']?[^>]*>[\s\S]*?<\/div>\s*/gi,
    ''
  );
  const cleanedClasses = withoutFloatingQr.replace(
    /\bclass=(["'])([^"']*)\1/gi,
    (_, quote, cls) => {
      const next = cls
        .split(/\s+/)
        .filter(c => c && !['word-table-whole-selected', 'word-table-dragging-source', 'is-dragging', 'is-resizing'].includes(c))
        .join(' ');
      return next ? `class=${quote}${next}${quote}` : '';
    }
  );
  return sanitizeDocumentHtml(cleanedClasses, { mode: 'document' }) || '<p><br></p>';
}

// =========================================================================
// BAGIAN 1: PARSER HTML RINGAN & KONVERTER HTML <-> DOCUMENT MODEL (PURE JS)
// =========================================================================

function detectCssAlignment(node) {
  const style = (node?.attrs?.style || '').toLowerCase();
  const alignAttr = (node?.attrs?.align || '').toLowerCase();
  const m = style.match(/text-align\s*:\s*(left|center|right|justify)/);
  const val = m ? m[1] : alignAttr;
  if (val === 'center') return 'center';
  if (val === 'right') return 'right';
  if (val === 'justify') return 'both';
  if (val === 'left') return 'left';
  return '';
}

function detectCssVerticalAlignment(node) {
  const style = (node?.attrs?.style || '').toLowerCase();
  const valignAttr = (node?.attrs?.valign || '').toLowerCase();
  const m = style.match(/vertical-align\s*:\s*(top|middle|bottom|center)/);
  const val = m ? m[1] : valignAttr;
  if (val === 'middle' || val === 'center') return 'center';
  if (val === 'bottom') return 'bottom';
  if (val === 'top') return 'top';
  return '';
}

function parseSpacingTwips(node, side = 'after') {
  const dataKey = side === 'before' ? 'data-space-before' : 'data-space-after';
  const rawAttr = node?.attrs?.[dataKey];
  if (rawAttr !== undefined && rawAttr !== '') {
    const n = Number(rawAttr);
    if (!Number.isNaN(n) && n >= 0) return Math.round(n);
  }
  const style = (node?.attrs?.style || '').toLowerCase();
  const prop = side === 'before' ? 'margin-top' : 'margin-bottom';
  const m = style.match(new RegExp(`${prop}\\s*:\\s*([\\d.]+)\\s*(pt|px)`));
  if (!m) return undefined;
  const val = parseFloat(m[1]);
  if (Number.isNaN(val) || val < 0) return undefined;
  return m[2] === 'pt' ? Math.round(val * 20) : Math.round(val * 15);
}

function parseCssFontSizeHalfPt(node) {
  const style = (node?.attrs?.style || '').toLowerCase();
  const mPt = style.match(/font-size\s*:\s*([\d.]+)\s*pt/);
  if (mPt) {
    const pt = parseFloat(mPt[1]);
    return Number.isNaN(pt) ? undefined : Math.round(pt * 2);
  }
  const mPx = style.match(/font-size\s*:\s*([\d.]+)\s*px/);
  if (mPx) {
    const px = parseFloat(mPx[1]);
    if (!Number.isNaN(px) && px > 0) {
      const pt = (px * 72) / 96;
      return Math.round(pt * 2);
    }
  }
  return undefined;
}

function normalizePreservedHtmlText(text = '', preserveNewlines = false) {
  const raw = String(text ?? '');
  if (preserveNewlines) {
    return raw.replace(/\r\n/g, '\n');
  }
  // Hanya ubah newline + indentasi sumber HTML antar baris menjadi spasi tunggal;
  // pertahankan spasi berulang ('   '), non-breaking space (\u00a0), dan tab (\t) milik pengguna.
  return raw.replace(/\r?\n[ \t]*/g, ' ');
}

function formatRunTextToHtml(text = '') {
  return escapeHtmlText(text)
    .replace(/ (?= )/g, '&nbsp;')
    .replace(/^ /, '&nbsp;')
    .replace(/\u00a0/g, '&nbsp;')
    .replace(/\r?\n/g, '<br>');
}

function extractColorToken(style = '', prop = 'color') {
  const re = new RegExp(`(?:^|;)\\s*${prop}\\s*:\\s*([^;]+)`, 'i');
  const m = re.exec(style);
  if (!m) return '';
  const raw = m[1].trim();
  const hex = /^#([0-9a-f]{3,8})$/i.exec(raw);
  if (hex) return hex[1].toUpperCase();
  const rgb = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i.exec(raw);
  if (rgb) {
    return [rgb[1], rgb[2], rgb[3]]
      .map(n => Math.min(255, Math.max(0, Number(n))).toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase();
  }
  return '';
}

function extractInlineRuns(nodes, inherited = {}, opts = {}) {
  const runs = [];
  const preserveNewlines = Boolean(opts?.preserveNewlines);

  for (const node of nodes || []) {
    if (node.type === 'text') {
      const clean = normalizePreservedHtmlText(node.text, preserveNewlines);
      if (clean) {
        runs.push({
          text: clean,
          ...(inherited.bold ? { bold: true } : {}),
          ...(inherited.italic ? { italic: true } : {}),
          ...(inherited.underline ? { underline: true } : {}),
          ...(inherited.strike ? { strike: true } : {}),
          ...(inherited.sup ? { sup: true } : {}),
          ...(inherited.sub ? { sub: true } : {}),
          ...(inherited.fontSizeHalfPt ? { fontSizeHalfPt: inherited.fontSizeHalfPt } : {}),
          ...(inherited.fontFamily ? { fontFamily: inherited.fontFamily } : {}),
          ...(inherited.color ? { color: inherited.color } : {}),
          ...(inherited.highlight ? { highlight: inherited.highlight } : {})
        });
      }
      continue;
    }

    if (node.type !== 'element') continue;
    if (node.tag === 'br') {
      runs.push({
        text: preserveNewlines ? '\n' : ' ',
        ...(inherited.bold ? { bold: true } : {}),
        ...(inherited.italic ? { italic: true } : {}),
        ...(inherited.underline ? { underline: true } : {}),
        ...(inherited.strike ? { strike: true } : {}),
        ...(inherited.fontSizeHalfPt ? { fontSizeHalfPt: inherited.fontSizeHalfPt } : {}),
        ...(inherited.fontFamily ? { fontFamily: inherited.fontFamily } : {}),
        ...(inherited.color ? { color: inherited.color } : {}),
        ...(inherited.highlight ? { highlight: inherited.highlight } : {})
      });
      continue;
    }

    const style = (node.attrs?.style || '').toLowerCase();
    let fontHalf = parseCssFontSizeHalfPt(node);
    let nextColor = extractColorToken(style, 'color');
    const nextBg = extractColorToken(style, 'background(?:-color)?') || (node.tag === 'mark' ? 'FEF08A' : '');
    const ffMatch = style.match(/(?:^|;)\s*font-family\s*:\s*['"]?([^;'"]+)/i);
    let nextFontFamily = (ffMatch && ffMatch[1]?.trim()) || '';
    if (node.tag === 'font') {
      if (!nextFontFamily && node.attrs?.face) {
        nextFontFamily = String(node.attrs.face).trim();
      }
      if (!nextColor && node.attrs?.color) {
        nextColor = extractColorToken(`color: ${node.attrs.color}`, 'color');
      }
      if (!fontHalf && node.attrs?.size) {
        const sizeMapPt = { '1': 8, '2': 10, '3': 12, '4': 14, '5': 18, '6': 24, '7': 36 };
        const sz = sizeMapPt[String(node.attrs.size).trim()];
        if (sz) fontHalf = sz * 2;
      }
    }
    const nextFmt = {
      bold: inherited.bold || node.tag === 'b' || node.tag === 'strong' || /font-weight\s*:\s*(bold|700|800|900)/.test(style),
      italic: inherited.italic || node.tag === 'i' || node.tag === 'em' || /font-style\s*:\s*italic/.test(style),
      underline: inherited.underline || node.tag === 'u' || /text-decoration[^;]*underline/.test(style),
      strike: inherited.strike || node.tag === 's' || node.tag === 'strike' || node.tag === 'del' || /text-decoration[^;]*line-through/.test(style),
      sup: inherited.sup || node.tag === 'sup',
      sub: inherited.sub || node.tag === 'sub',
      fontSizeHalfPt: fontHalf || inherited.fontSizeHalfPt,
      fontFamily: nextFontFamily || inherited.fontFamily,
      color: nextColor || inherited.color,
      highlight: nextBg || inherited.highlight
    };

    const inner = extractInlineRuns(node.children, nextFmt, opts);
    runs.push(...inner);
  }

  // Merge adjacent runs with identical formatting cleanly
  const merged = [];
  for (const r of runs) {
    const prev = merged[merged.length - 1];
    if (
      prev &&
      Boolean(prev.bold) === Boolean(r.bold) &&
      Boolean(prev.italic) === Boolean(r.italic) &&
      Boolean(prev.underline) === Boolean(r.underline) &&
      Boolean(prev.strike) === Boolean(r.strike) &&
      Boolean(prev.sup) === Boolean(r.sup) &&
      Boolean(prev.sub) === Boolean(r.sub) &&
      (prev.fontSizeHalfPt || 0) === (r.fontSizeHalfPt || 0) &&
      (prev.fontFamily || '') === (r.fontFamily || '') &&
      (prev.color || '') === (r.color || '') &&
      (prev.highlight || '') === (r.highlight || '')
    ) {
      prev.text += r.text;
    } else {
      merged.push({ ...r });
    }
  }
  return merged;
}

function parseCellParagraphChild(pNode) {
  const align = detectCssAlignment(pNode);
  const spacingBefore = parseSpacingTwips(pNode, 'before');
  const spacingAfter = parseSpacingTwips(pNode, 'after');
  if (pNode?.attrs?.['data-qr-slot'] === 'true') {
    return {
      text: '',
      align: align || 'center',
      qrSlot: true,
      qrCaption: pNode.attrs?.['data-qr-caption'] || 'Disahkan secara elektronik',
      ...(spacingBefore !== undefined ? { spacingBefore } : {}),
      ...(spacingAfter !== undefined ? { spacingAfter } : {})
    };
  }
  const runs = extractInlineRuns(pNode.children, {}, { preserveNewlines: true });
  const rawText = getNodePlainText(pNode).replace(/\r\n/g, '\n').replace(/^[\r\n]+|[\r\n]+$/g, '');
  const nonEmptyRuns = runs.filter(r => (r.text || '').trim());
  const allBold = nonEmptyRuns.length > 0 && nonEmptyRuns.every(r => r.bold);
  const allItalic = nonEmptyRuns.length > 0 && nonEmptyRuns.every(r => r.italic);
  const allUnderline = nonEmptyRuns.length > 0 && nonEmptyRuns.every(r => r.underline);
  const firstFont = nonEmptyRuns[0]?.fontSizeHalfPt;
  const uniformFont = firstFont && nonEmptyRuns.every(r => r.fontSizeHalfPt === firstFont) ? firstFont : undefined;

  const res = {
    text: rawText,
    ...(align ? { align } : {}),
    ...(allBold ? { bold: true } : {}),
    ...(allItalic ? { italic: true } : {}),
    ...(allUnderline ? { underline: true } : {}),
    ...(uniformFont ? { fontSizeHalfPt: uniformFont } : {}),
    ...(spacingBefore !== undefined ? { spacingBefore } : {}),
    ...(spacingAfter !== undefined ? { spacingAfter } : {})
  };
  if (nonEmptyRuns.length > 1 && !(allBold && allItalic === Boolean(nonEmptyRuns[0]?.italic) && allUnderline === Boolean(nonEmptyRuns[0]?.underline))) {
    res.runs = runs;
  }
  return res;
}

function extractRichCellData(cellNode) {
  const rawNodeText = getNodePlainText(cellNode);
  const plainText = rawNodeText.trim()
    ? rawNodeText.replace(/\r?\n[ \t]*/g, ' ').replace(/^[\r\n]+|[\r\n]+$/g, '')
    : '';
  const multilineText = rawNodeText.trim()
    ? rawNodeText.replace(/\r\n/g, '\n').replace(/^[\r\n]+|[\r\n]+$/g, '')
    : '';
  const colspan = Math.max(1, parseInt(cellNode.attrs?.colspan || '1', 10) || 1);
  const rowspan = Math.max(1, parseInt(cellNode.attrs?.rowspan || '1', 10) || 1);
  const align = detectCssAlignment(cellNode);
  const vAlign = detectCssVerticalAlignment(cellNode) || cellNode.attrs?.['data-v-align'] || '';
  const qrSlot = cellNode.attrs?.['data-qr-slot'] === 'true';
  const styleAttr = String(cellNode.attrs?.style || '');
  const bgMatch = styleAttr.match(/background(?:-color)?\s*:\s*([^;]+)/i);
  const rawShade = cellNode.attrs?.['data-cell-shade'] || (bgMatch ? bgMatch[1].trim() : '');
  const shade = rawShade && rawShade !== 'transparent' ? normalizeHexColor(rawShade, '') : '';
  let borders = null;
  const rawBordersAttr = cellNode.attrs?.['data-cell-borders'] || '';
  if (rawBordersAttr) {
    try {
      const parsedB = JSON.parse(rawBordersAttr);
      if (parsedB && typeof parsedB === 'object' && Object.keys(parsedB).length > 0) borders = parsedB;
    } catch {}
  }

  const blockChildren = (cellNode.children || []).filter(ch => ch.type === 'element' && (ch.tag === 'p' || ch.tag === 'div'));
  if (blockChildren.length > 0) {
    const paragraphs = blockChildren.map(parseCellParagraphChild);
    const modelObj = {
      paragraphs,
      ...(colspan > 1 ? { colspan } : {}),
      ...(rowspan > 1 ? { rowspan } : {}),
      ...(align ? { align } : {}),
      ...(vAlign ? { vAlign } : {}),
      ...(shade ? { shade } : {}),
      ...(borders ? { borders } : {}),
      ...(qrSlot ? { qrSlot: true } : {})
    };
    return { plainText, isRich: true, modelObj };
  }

  const runs = extractInlineRuns(cellNode.children, {}, { preserveNewlines: true });
  const nonEmptyRuns = runs.filter(r => (r.text || '').trim());
  const hasInlineFmt = nonEmptyRuns.some(r => r.bold || r.italic || r.underline || r.fontSizeHalfPt || r.color);
  const hasMultiline = multilineText.includes('\n');
  const isRich = colspan > 1 || rowspan > 1 || Boolean(align) || Boolean(vAlign) || Boolean(shade) || Boolean(borders) || qrSlot || hasInlineFmt || hasMultiline;

  if (!isRich) {
    return { plainText, isRich: false, modelObj: plainText };
  }

  const allBold = nonEmptyRuns.length > 0 && nonEmptyRuns.every(r => r.bold);
  const allItalic = nonEmptyRuns.length > 0 && nonEmptyRuns.every(r => r.italic);
  const allUnderline = nonEmptyRuns.length > 0 && nonEmptyRuns.every(r => r.underline);
  const modelObj = {
    text: multilineText || plainText,
    ...(colspan > 1 ? { colspan } : {}),
    ...(rowspan > 1 ? { rowspan } : {}),
    ...(align ? { align } : {}),
    ...(vAlign ? { vAlign } : {}),
    ...(shade ? { shade } : {}),
    ...(borders ? { borders } : {}),
    ...(allBold ? { bold: true } : {}),
    ...(allItalic ? { italic: true } : {}),
    ...(allUnderline ? { underline: true } : {}),
    ...(qrSlot ? { qrSlot: true } : {})
  };
  if (hasInlineFmt && nonEmptyRuns.length > 1) {
    modelObj.paragraphs = multilineText.split(/\r?\n/).map(line => ({ text: line, ...(align ? { align } : {}), ...(allBold ? { bold: true } : {}) }));
  }
  return { plainText, isRich: true, modelObj };
}

function parseTableColWidthsPct(tableNode) {
  const attr = (tableNode?.attrs?.['data-col-widths'] || '').trim();
  if (attr) {
    const parsed = attr.split(',').map(v => parseFloat(v.trim())).filter(n => !Number.isNaN(n) && n > 0);
    if (parsed.length > 0) return parsed;
  }
  const colgroup = (tableNode?.children || []).find(c => c.type === 'element' && c.tag === 'colgroup');
  if (colgroup) {
    const cols = (colgroup.children || []).filter(c => c.type === 'element' && c.tag === 'col');
    const widths = cols.map(c => {
      const m = (c.attrs?.style || '').match(/width\s*:\s*([\d.]+)\s*%/i);
      return m ? parseFloat(m[1]) : 0;
    });
    if (widths.length > 0 && widths.every(w => w > 0)) return widths;
  }
  return [];
}

function collectTableRows(tableNode) {
  const rows = [];
  const walk = (n, inThead = false) => {
    if (!n || n.type !== 'element') return;
    if (n.tag === 'tr') {
      const cellNodes = (n.children || []).filter(c => c.type === 'element' && (c.tag === 'td' || c.tag === 'th'));
      const style = (n.attrs?.style || '').toLowerCase();
      let minHeightCm = parseFloat(n.attrs?.['data-min-height'] || '0') || 0;
      if (!minHeightCm) {
        const mh = style.match(/(?:min-)?height\s*:\s*([\d.]+)\s*(cm|px)/i);
        if (mh) {
          minHeightCm = mh[2] === 'cm' ? parseFloat(mh[1]) : Math.round((parseFloat(mh[1]) / 37.795) * 100) / 100;
        }
      }
      const parsedCells = cellNodes.map(extractRichCellData);
      rows.push({
        isHeader: n.attrs?.['data-header'] === 'true' || inThead || (cellNodes.length > 0 && cellNodes.every(c => c.tag === 'th')),
        minHeightCm,
        cells: parsedCells.map(pc => pc.plainText),
        richCells: parsedCells
      });
      return;
    }
    const nextInThead = inThead || n.tag === 'thead';
    (n.children || []).forEach(child => walk(child, nextInThead));
  };
  walk(tableNode, false);
  return rows;
}

function findAllImgsInNode(node, out = []) {
  if (!node || node.type !== 'element') return out;
  if (node.tag === 'img') out.push(node);
  (node.children || []).forEach(ch => findAllImgsInNode(ch, out));
  return out;
}

function parseSignatureTableToBlock(sigTableNode, schoolProfile = {}) {
  let trNode = null;
  const findFirstTr = (n) => {
    if (!n || n.type !== 'element' || trNode) return;
    if (n.tag === 'tr') { trNode = n; return; }
    (n.children || []).forEach(findFirstTr);
  };
  findFirstTr(sigTableNode);

  const cells = trNode
    ? (trNode.children || []).filter(c => c.type === 'element' && (c.tag === 'td' || c.tag === 'th'))
    : [];

  let leftCell = null;
  let gapCell = null;
  let rightCell = null;
  if (cells.length >= 3) {
    leftCell = cells[0];
    gapCell = cells[1];
    rightCell = cells[cells.length - 1];
  } else if (cells.length === 2) {
    leftCell = cells[0];
    rightCell = cells[1];
  } else if (cells.length === 1) {
    rightCell = cells[0];
  }

  const rightLines = rightCell ? collectLinesFromCell(rightCell).map(l => l.trim()).filter(Boolean) : [];
  const rightImgs = rightCell ? findAllImgsInNode(rightCell) : [];
  const qrImgNode = rightImgs.find(img => /\bqr\b/i.test(`${img.attrs?.['data-sig-role'] || ''} ${img.attrs?.class || ''} ${img.attrs?.alt || ''}`) || /qr/i.test(img.attrs?.['data-sig-role'] || ''));
  const kepsekImgNode = !qrImgNode ? rightImgs.find(img => /kepsek|digital|principal/i.test(`${img.attrs?.['data-sig-role'] || ''} ${img.attrs?.class || ''} ${img.attrs?.alt || ''}`) || /^data:image\//i.test(img.attrs?.src || '')) : null;
  const cleanedRightLines = rightLines.filter(l => !/^disahkan\s+secara\s+elektronik/i.test(l) && !/^\[belum upload ttd digital/i.test(l));

  const sigBlock = cleanedRightLines.length > 0
    ? parseSignatureLinesToBlock(cleanedRightLines, schoolProfile)
    : {
        type: 'letterSignature',
        city: schoolProfile.city || 'Garut',
        date: '',
        title: schoolProfile.principalTitle || 'Kepala Sekolah',
        name: schoolProfile.principalName || 'Dian Nurhamdani, S.Pd.',
        nip: schoolProfile.principalNip || '-',
        showRightKepsekSig: false
      };

  const attrQrCm = parseFloat(sigTableNode.attrs?.['data-qr-cm'] || qrImgNode?.attrs?.['data-qr-cm'] || '0');
  if (Number.isFinite(attrQrCm) && attrQrCm >= 1.4 && attrQrCm <= 4.0) {
    sigBlock.qrSizeCm = attrQrCm;
  }
  const attrSigImgCm = parseFloat(sigTableNode.attrs?.['data-sig-img-cm'] || '0');
  const attrAdminCm = parseFloat(sigTableNode.attrs?.['data-admin-cm'] || '0') || attrSigImgCm;
  const attrKepsekCm = parseFloat(sigTableNode.attrs?.['data-kepsek-cm'] || kepsekImgNode?.attrs?.['data-kepsek-cm'] || '0') || attrSigImgCm;
  if (Number.isFinite(attrAdminCm) && attrAdminCm >= 1.8 && attrAdminCm <= 5.0) {
    sigBlock.adminSigWidthCm = attrAdminCm;
  }
  if (Number.isFinite(attrKepsekCm) && attrKepsekCm >= 1.8 && attrKepsekCm <= 5.0) {
    sigBlock.rightSigWidthCm = attrKepsekCm;
    sigBlock.kepsekSigWidthCm = attrKepsekCm;
  }
  const attrLeftPct = parseFloat(sigTableNode.attrs?.['data-left-col-pct'] || '0');
  if (Number.isFinite(attrLeftPct) && attrLeftPct >= 20 && attrLeftPct <= 60) {
    sigBlock.leftColPct = attrLeftPct;
  }
  const attrGapPct = parseFloat(sigTableNode.attrs?.['data-gap-pct'] || '');
  if (Number.isFinite(attrGapPct) && attrGapPct >= 0 && attrGapPct <= 40) {
    sigBlock.sigGapPct = attrGapPct;
  } else if (gapCell) {
    const gapWMatch = String(gapCell.attrs?.style || '').match(/width\s*:\s*([\d.]+)%/i);
    if (gapWMatch) sigBlock.sigGapPct = parseFloat(gapWMatch[1]);
  }

  if (qrImgNode?.attrs?.src) {
    sigBlock.signatureMode = 'qr';
    sigBlock.qrImage = qrImgNode.attrs.src;
    const capLine = rightLines.find(l => /disahkan\s+secara\s+elektronik/i.test(l));
    if (capLine) sigBlock.qrCaption = capLine;
  } else if (kepsekImgNode?.attrs?.src) {
    sigBlock.signatureMode = 'digital';
    sigBlock.rightSignatureImage = kepsekImgNode.attrs.src;
  }

  if (leftCell) {
    const isSpacerOnly = /smart-sig-spacer/i.test(leftCell.attrs?.class || '') && leftCell.attrs?.['data-sig-left'] !== '1';
    const leftLines = isSpacerOnly ? [] : collectLinesFromCell(leftCell).map(l => l.trim()).filter(Boolean);
    const leftImgs = isSpacerOnly ? [] : findAllImgsInNode(leftCell);
    const isLeftActive = !isSpacerOnly && (
      leftCell.attrs?.['data-sig-left'] === '1'
      || /smart-sig-left/i.test(leftCell.attrs?.class || '')
      || leftLines.length > 0
      || leftImgs.length > 0
    );
    if (isLeftActive) {
      sigBlock.showLeftAdminSig = true;
      sigBlock.leftLead = leftLines.length >= 3 ? leftLines[0] : (leftLines.length === 2 && /hormat|mengetahui/i.test(leftLines[0]) ? leftLines[0] : '');
      const titleIdx = sigBlock.leftLead ? 1 : 0;
      sigBlock.leftTitle = leftLines.length >= titleIdx + 2 ? leftLines[titleIdx] : (schoolProfile.adminFinanceTitle || 'Bagian Administrasi');
      sigBlock.leftName = leftLines.length >= 1 ? leftLines[leftLines.length - 1] : (schoolProfile.adminFinanceName || schoolProfile.tuName || '');
      if (leftImgs[0]?.attrs?.src) {
        sigBlock.leftSignatureImage = leftImgs[0].attrs.src;
        sigBlock.useAdminSigImage = true;
      }
    }
  }

  const findWrapAttr = (rootNode, role, attr, fallbackAttr = '') => {
    let hit = '';
    const walk = (n) => {
      if (!n || n.type !== 'element' || hit) return;
      if (n.attrs?.['data-sig-role'] === role || (n.attrs?.class || '').includes(`smart-sig-${role}-wrap`)) {
        if (n.attrs?.[attr] !== undefined && n.attrs[attr] !== '') {
          hit = String(n.attrs[attr]);
          return;
        }
      }
      (n.children || []).forEach(walk);
    };
    walk(rootNode);
    if (hit !== '') return hit;
    return fallbackAttr && sigTableNode.attrs?.[fallbackAttr] !== undefined ? String(sigTableNode.attrs[fallbackAttr]) : '';
  };

  const qrWrapRaw = findWrapAttr(rightCell, 'qr', 'data-wrap-mode', 'data-qr-wrap');
  if (qrWrapRaw) sigBlock.qrWrapMode = normalizeWrapMode(qrWrapRaw);
  const qrOxRaw = parseFloat(findWrapAttr(rightCell, 'qr', 'data-ox-cm', 'data-qr-ox'));
  if (Number.isFinite(qrOxRaw) && qrOxRaw !== 0) sigBlock.qrOffsetXCm = qrOxRaw;
  const qrOyRaw = parseFloat(findWrapAttr(rightCell, 'qr', 'data-oy-cm', 'data-qr-oy'));
  if (Number.isFinite(qrOyRaw) && qrOyRaw !== 0) sigBlock.qrOffsetYCm = qrOyRaw;

  const kepsekWrapRaw = findWrapAttr(rightCell, 'kepsek', 'data-wrap-mode', 'data-kepsek-wrap');
  if (kepsekWrapRaw) sigBlock.kepsekWrapMode = normalizeWrapMode(kepsekWrapRaw);
  const kepsekOxRaw = parseFloat(findWrapAttr(rightCell, 'kepsek', 'data-ox-cm', 'data-kepsek-ox'));
  if (Number.isFinite(kepsekOxRaw) && kepsekOxRaw !== 0) sigBlock.kepsekOffsetXCm = kepsekOxRaw;
  const kepsekOyRaw = parseFloat(findWrapAttr(rightCell, 'kepsek', 'data-oy-cm', 'data-kepsek-oy'));
  if (Number.isFinite(kepsekOyRaw) && kepsekOyRaw !== 0) sigBlock.kepsekOffsetYCm = kepsekOyRaw;

  const adminWrapRaw = findWrapAttr(leftCell, 'admin', 'data-wrap-mode', 'data-admin-wrap');
  if (adminWrapRaw) sigBlock.adminWrapMode = normalizeWrapMode(adminWrapRaw);
  const adminOxRaw = parseFloat(findWrapAttr(leftCell, 'admin', 'data-ox-cm', 'data-admin-ox'));
  if (Number.isFinite(adminOxRaw) && adminOxRaw !== 0) sigBlock.adminOffsetXCm = adminOxRaw;
  const adminOyRaw = parseFloat(findWrapAttr(leftCell, 'admin', 'data-oy-cm', 'data-admin-oy'));
  if (Number.isFinite(adminOyRaw) && adminOyRaw !== 0) sigBlock.adminOffsetYCm = adminOyRaw;

  return sigBlock;
}

function parseSignatureCellLines(sigTableNode) {
  const rows = [];
  const walk = (n) => {
    if (!n || n.type !== 'element') return;
    if (n.tag === 'tr') {
      const cells = (n.children || []).filter(c => c.type === 'element' && (c.tag === 'td' || c.tag === 'th'));
      const sigCell = cells[cells.length - 1];
      if (sigCell) {
        const htmlText = collectLinesFromCell(sigCell);
        rows.push(...htmlText);
      }
      return;
    }
    (n.children || []).forEach(walk);
  };
  walk(sigTableNode);
  return rows.map(l => l.trim()).filter(Boolean);
}

function collectLinesFromCell(cellNode) {
  const lines = [];
  let buf = '';
  const walk = (n) => {
    if (n.type === 'text') {
      buf += n.text;
      return;
    }
    if (n.type !== 'element') return;
    if (n.tag === 'br') {
      lines.push(buf);
      buf = '';
      return;
    }
    if (['p', 'div'].includes(n.tag)) {
      if (buf.trim()) {
        lines.push(buf);
        buf = '';
      }
      (n.children || []).forEach(walk);
      lines.push(buf);
      buf = '';
      return;
    }
    (n.children || []).forEach(walk);
  };
  (cellNode.children || []).forEach(walk);
  if (buf) lines.push(buf);
  return lines;
}

const CONTAINER_BLOCK_TAGS = new Set(['table', 'p', 'div', 'h1', 'h2', 'h3', 'h4', 'ul', 'ol', 'blockquote']);

function hasNestedBlockChild(node) {
  return (node?.children || []).some(ch => ch?.type === 'element' && (CONTAINER_BLOCK_TAGS.has(ch.tag) || hasNestedBlockChild(ch)));
}

/**
 * Mengonversi HTML satu halaman Smart Canvas menjadi daftar blok DocumentModel terstruktur.
 */
export function parseSmartPageHtmlToBlocks(html = '', schoolProfile = {}) {
  const blocks = [];

  const processBlockNodes = (rawNodes = []) => {
    const nodes = (rawNodes || []).filter(n => !(n.type === 'text' && !n.text.trim()));
    for (let idx = 0; idx < nodes.length; idx++) {
      const node = nodes[idx];

      if (node.type === 'text') {
        if (node.text.trim()) {
          const preserved = normalizePreservedHtmlText(node.text, false);
          blocks.push({ type: 'paragraph', style: 'letterBody', runs: [{ text: preserved }] });
        }
        continue;
      }

      if (node.type !== 'element') continue;
      const role = node.attrs?.['data-smart-role'] || '';

      // 1. Judul + Nomor (+ opsional Meta Recipient bila tepat mengikuti)
      if (role === 'title') {
        const titleText = getNodePlainText(node).replace(/\s+/g, ' ').trim();
        let nomorText = '';
        let metaRecipient = null;

        const nextNode = nodes[idx + 1];
        if (nextNode?.type === 'element' && nextNode.attrs?.['data-smart-role'] === 'nomor') {
          nomorText = getNodePlainText(nextNode).replace(/\s+/g, ' ').trim();
          idx++;
        }

        const afterNomorNode = nodes[idx + 1];
        if (afterNomorNode?.type === 'element' && afterNomorNode.attrs?.['data-smart-role'] === 'meta-recipient') {
          metaRecipient = parseMetaRecipientTable(afterNomorNode);
          idx++;
        }

        blocks.push({
          type: 'letterTitle',
          title: titleText,
          nomor: nomorText,
          ...(metaRecipient ? { metaRecipient } : {})
        });
        continue;
      }

      if (role === 'nomor') {
        const nomorText = getNodePlainText(node).replace(/\s+/g, ' ').trim();
        if (nomorText) {
          blocks.push({
            type: 'paragraph',
            style: 'letterBody',
            alignment: 'center',
            runs: [{ text: nomorText }]
          });
        }
        continue;
      }

      if (role === 'meta-recipient') {
        blocks.push({
          type: 'letterMetaRecipient',
          ...parseMetaRecipientTable(node)
        });
        continue;
      }

      // 2. Tabel (Identity Table / Signature Table / Bordered Word Grid Table)
      if (node.tag === 'table') {
        if (role === 'signature') {
          const sigBlock = parseSignatureTableToBlock(node, schoolProfile);
          blocks.push(sigBlock);
          continue;
        }

        const rows = collectTableRows(node);
        if (rows.length === 0) continue;

        if (role === 'identity-table') {
          const idColWidths = parseTableColWidthsPct(node);
          blocks.push({
            type: 'identityTable',
            ...(idColWidths.length >= 2 ? { colWidthsPct: idColWidths } : {}),
            rows: rows.map(r => ({
              label: r.cells[0] || '',
              value: r.cells[1] !== undefined ? r.cells[1] : ''
            }))
          });
          continue;
        }

        const classAttr = (node.attrs?.class || '').toLowerCase();
        const borderStyle = node.attrs?.['data-border-style']
          || (classAttr.includes('smart-table-sppd') ? 'sppd'
            : classAttr.includes('smart-table-none') ? 'none'
              : classAttr.includes('smart-table-box') ? 'box'
                : classAttr.includes('smart-table-horizontal') ? 'horizontal'
                  : classAttr.includes('smart-table-header-only') ? 'header-only'
                    : 'grid');
        const borderLine = node.attrs?.['data-border-line'] || '';
        const borderWidthPx = parseFloat(node.attrs?.['data-border-width'] || '0') || 0;
        const borderColor = node.attrs?.['data-border-color'] || '';
        const tableAlign = node.attrs?.['data-table-align'] || '';
        const cellPadding = node.attrs?.['data-cell-padding'] || '';
        const headerShading = node.attrs?.['data-header-shading'] === 'false' || classAttr.includes('no-header-bg')
          ? false
          : (node.attrs?.['data-header-shading'] === 'true' ? true : undefined);
        const headerBold = node.attrs?.['data-header-bold'] === 'false' || classAttr.includes('no-header-bold')
          ? false
          : (node.attrs?.['data-header-bold'] === 'true' ? true : undefined);
        const colWidthsPct = parseTableColWidthsPct(node);
        const tableWidthPct = parseFloat(node.attrs?.['data-table-width-pct'] || '0') || 0;

        const hasRichRowMeta = rows.some((r, rIdx) => r.minHeightCm > 0 || (r.isHeader && rIdx > 0));
        const hasRichCells = rows.some(r => r.richCells.some(c => c.isRich));
        const hasCustomProps = Boolean(borderLine || borderWidthPx || borderColor || tableAlign || cellPadding);
        const isRichTable = borderStyle !== 'grid' || hasCustomProps || headerShading !== undefined || headerBold !== undefined || colWidthsPct.length > 0 || (tableWidthPct > 0 && tableWidthPct < 100) || hasRichRowMeta || hasRichCells;

        if (!isRichTable) {
          blocks.push({
            type: 'table',
            headerRow: rows[0]?.isHeader || false,
            rows: rows.map(r => r.cells)
          });
        } else {
          const formattedRows = rows.map(r => {
            const cellList = r.richCells.map(c => c.modelObj);
            if (hasRichRowMeta || r.minHeightCm > 0) {
              return {
                isHeader: Boolean(r.isHeader),
                ...(r.minHeightCm > 0 ? { minHeightCm: r.minHeightCm } : {}),
                cells: cellList
              };
            }
            return cellList;
          });
          blocks.push({
            type: 'table',
            borderStyle,
            ...(borderLine ? { borderLine } : {}),
            ...(borderWidthPx > 0 ? { borderWidthPx } : {}),
            ...(borderColor ? { borderColor } : {}),
            ...(tableAlign ? { tableAlign } : {}),
            ...(cellPadding ? { cellPadding } : {}),
            headerRow: rows.some(r => r.isHeader),
            ...(headerShading !== undefined ? { headerShading } : {}),
            ...(headerBold !== undefined ? { headerBold } : {}),
            ...(colWidthsPct.length > 0 ? { colWidthsPct } : {}),
            ...(tableWidthPct > 0 && tableWidthPct < 100 ? { tableWidthPct } : {}),
            rows: formattedRows
          });
        }
        continue;
      }

      // 3. List (<ul> / <ol>)
      if (node.tag === 'ul' || node.tag === 'ol') {
        const listMeta = parseListNodeMeta(node);
        const listStyleAttr = String(node.attrs?.style || '');
        const listLeftMatch = listStyleAttr.match(/(?:^|;)\s*(?:margin-left|padding-left)\s*:\s*([^;]+)/i);
        const listLeftCm = listLeftMatch ? cssLenToCm(listLeftMatch[1]) : undefined;
        const listLineMatch = listStyleAttr.match(/(?:^|;)\s*line-height\s*:\s*([\d.]+)/i);
        const listLineSpacing = listLineMatch ? parseFloat(listLineMatch[1]) : undefined;
        const items = (node.children || [])
          .filter(c => c.type === 'element' && c.tag === 'li')
          .map(li => {
            const runs = extractInlineRuns(li.children);
            return runs.length > 0 ? runs : [{ text: getNodePlainText(li).trim() }];
          })
          .filter(item => item.some(r => r.text.trim()));

        if (items.length > 0) {
          blocks.push({
            type: 'list',
            ordered: listMeta.ordered,
            listStyle: listMeta.listStyle,
            ...(listMeta.startAt > 1 ? { startAt: listMeta.startAt } : {}),
            ...(listLeftCm && listLeftCm > 0 ? { leftIndentCm: listLeftCm } : {}),
            ...(Number.isFinite(listLineSpacing) ? { lineSpacing: listLineSpacing } : {}),
            items
          });
        }
        continue;
      }

      // 4. Headings (<h1>, <h2>, <h3>)
      if (['h1', 'h2', 'h3', 'h4'].includes(node.tag)) {
        const txtCheck = getNodePlainText(node).replace(/\u00a0/g, ' ').trim();
        if (!txtCheck) continue;
        const align = detectCssAlignment(node) || 'left';
        const hFontHalf = parseCssFontSizeHalfPt(node);
        const hRuns = extractInlineRuns(node.children, { bold: true, ...(hFontHalf ? { fontSizeHalfPt: hFontHalf } : {}) });
        blocks.push({
          type: 'paragraph',
          style: 'letterBody',
          alignment: align,
          runs: hRuns.length > 0 ? hRuns : [{ text: txtCheck, bold: true }]
        });
        continue;
      }

      // 4A. Garis Pembatas Horizontal (<hr>)
      if (node.tag === 'hr') {
        const cls = (node.attrs?.class || '').toLowerCase();
        blocks.push({ type: 'divider', ...(cls.includes('is-double') ? { double: true } : {}) });
        continue;
      }

      // 4A.1 Kop Surat Tertanam (<div class="sheet-kop-container">...</div> atau <img class="sheet-kop-image">)
      {
        const clsLower = String(node.attrs?.class || '').toLowerCase();
        const isKopContainer = (node.tag === 'div' || node.tag === 'header' || node.tag === 'section')
          && (clsLower.includes('sheet-kop-container') || clsLower.includes('smart-kop-container'));
        const isDirectKopImg = node.tag === 'img' && clsLower.includes('sheet-kop-image');
        if (isKopContainer || isDirectKopImg) {
          const findKopImg = (n) => {
            if (!n || n.type !== 'element') return null;
            if (n.tag === 'img') return n;
            for (const ch of n.children || []) {
              const hit = findKopImg(ch);
              if (hit) return hit;
            }
            return null;
          };
          const kopImgNode = isDirectKopImg ? node : findKopImg(node);
          const kopSrc = kopImgNode?.attrs?.src || schoolProfile?.kopImage || '';
          blocks.push({
            type: 'letterKop',
            school: schoolProfile,
            ...(kopSrc ? { image: kopSrc } : {})
          });
          continue;
        }
      }

      // 4B. Gambar / Ilustrasi (<figure class="doc-img-block"> atau <img>)
      if (node.tag === 'figure' || node.tag === 'img') {
        const findFirstImg = (n) => {
          if (!n || n.type !== 'element') return null;
          if (n.tag === 'img') return n;
          for (const ch of n.children || []) {
            const hit = findFirstImg(ch);
            if (hit) return hit;
          }
          return null;
        };
        const imgNode = findFirstImg(node);
        const src = imgNode?.attrs?.src || '';
        if (src) {
          const widthCmAttr = parseFloat(node.attrs?.['data-width-cm'] || '0') || 0;
          const heightCmAttr = parseFloat(node.attrs?.['data-height-cm'] || '0') || 0;
          const alignAttr = String(node.attrs?.['data-align'] || 'center');
          const borderAttr = node.attrs?.['data-border'] === '1' || (node.attrs?.class || '').includes('has-border');
          const wrapAttr = normalizeWrapMode(node.attrs?.['data-wrap-mode'] || 'in_line');
          const oxAttr = parseFloat(node.attrs?.['data-ox-cm'] || '0') || 0;
          const oyAttr = parseFloat(node.attrs?.['data-oy-cm'] || '0') || 0;
          const findCaption = (n) => {
            if (!n || n.type !== 'element') return '';
            if (n.tag === 'figcaption') return getNodePlainText(n).trim();
            for (const ch of n.children || []) {
              const found = findCaption(ch);
              if (found) return found;
            }
            return '';
          };
          const capText = (node.attrs?.['data-caption'] || findCaption(node) || '').trim();
          blocks.push({
            type: 'image',
            src,
            widthCm: clampImageWidthCm(widthCmAttr || 9.0),
            ...(heightCmAttr > 0 ? { heightCm: heightCmAttr } : {}),
            alignment: alignAttr,
            ...(wrapAttr !== 'in_line' ? { wrapMode: wrapAttr } : {}),
            ...(oxAttr !== 0 ? { offsetXCm: oxAttr } : {}),
            ...(oyAttr !== 0 ? { offsetYCm: oyAttr } : {}),
            ...(capText ? { caption: capText } : {}),
            ...(borderAttr ? { border: true } : {})
          });
          continue;
        }
      }

      // 4C. Kotak Sorotan / Callout Box (<blockquote class="doc-callout-box">)
      if ((node.tag === 'blockquote' || node.tag === 'div') && (node.attrs?.class || '').includes('doc-callout-box')) {
        const cRuns = extractInlineRuns(node.children, {});
        const txtCheck = getNodePlainText(node).replace(/\u00a0/g, ' ').trim();
        if (txtCheck || cRuns.length > 0) {
          blocks.push({
            type: 'callout',
            alignment: detectCssAlignment(node) || 'left',
            runs: cRuns.length > 0 ? cRuns : [{ text: txtCheck }]
          });
        }
        continue;
      }

      // 4D. Container div pembungkus blok (<div ...><table>...</table></div>): buka isinya secara rekursif agar tabel tidak rata jadi teks
      if ((node.tag === 'div' || node.tag === 'blockquote' || node.tag === 'section') && hasNestedBlockChild(node)) {
        processBlockNodes(node.children || []);
        continue;
      }

      // 5. Paragraph / Leaf Div standar MS Word
      if (node.tag === 'p' || node.tag === 'div' || node.tag === 'blockquote') {
        const spacingBefore = parseSpacingTwips(node, 'before');
        const spacingAfter = parseSpacingTwips(node, 'after');
        const pFontHalf = parseCssFontSizeHalfPt(node);
        const pStyleStr = String(node.attrs?.style || '');
        const indentMatch = pStyleStr.match(/(?:^|;)\s*text-indent\s*:\s*([^;]+)/i);
        const leftMatch = pStyleStr.match(/(?:^|;)\s*(?:padding-left|margin-left)\s*:\s*([^;]+)/i);
        const lineMatch = pStyleStr.match(/(?:^|;)\s*line-height\s*:\s*([\d.]+)/i);
        const fontFamMatch = pStyleStr.match(/(?:^|;)\s*font-family\s*:\s*([^;]+)/i);
        const firstLineIndentCm = indentMatch ? cssLenToCm(indentMatch[1]) : undefined;
        const leftIndentCm = leftMatch ? cssLenToCm(leftMatch[1]) : undefined;
        const pLineSpacing = lineMatch ? parseFloat(lineMatch[1]) : undefined;
        const pFontFamily = fontFamMatch ? normalizeFontFamily(fontFamMatch[1], '') : '';
        const pBold = /font-weight\s*:\s*(?:bold|700)/i.test(pStyleStr);
        const pItalic = /font-style\s*:\s*italic/i.test(pStyleStr);
        const pUnderline = /text-decoration[^:]*:\s*[^;]*underline/i.test(pStyleStr);
        const rawTxt = getNodePlainText(node).replace(/\u00a0/g, ' ').trim();
        if (!rawTxt) {
          blocks.push({
            type: 'paragraph',
            style: 'letterBody',
            ...(spacingBefore !== undefined ? { spacingBefore } : {}),
            ...(spacingAfter !== undefined ? { spacingAfter } : {}),
            runs: [{ text: '' }]
          });
          continue;
        }
        const inherited = {
          ...(pFontHalf ? { fontSizeHalfPt: pFontHalf } : {}),
          ...(pFontFamily ? { fontFamily: pFontFamily } : {}),
          ...(pBold ? { bold: true } : {}),
          ...(pItalic ? { italic: true } : {}),
          ...(pUnderline ? { underline: true } : {})
        };
        const runs = extractInlineRuns(node.children, inherited);
        const alignment = detectCssAlignment(node);
        blocks.push({
          type: 'paragraph',
          style: 'letterBody',
          ...(alignment ? { alignment } : {}),
          ...(firstLineIndentCm !== undefined && firstLineIndentCm > 0 ? { firstLineIndentCm } : {}),
          ...(leftIndentCm !== undefined && leftIndentCm > 0 ? { leftIndentCm } : {}),
          ...(Number.isFinite(pLineSpacing) && pLineSpacing >= 0.8 ? { lineSpacing: pLineSpacing } : {}),
          ...(pFontFamily ? { fontFamily: pFontFamily } : {}),
          ...(pFontHalf ? { fontSizePt: Math.round((pFontHalf / 2) * 10) / 10 } : {}),
          ...(spacingBefore !== undefined ? { spacingBefore } : {}),
          ...(spacingAfter !== undefined ? { spacingAfter } : {}),
          runs: runs.length > 0 ? runs : [{ text: rawTxt, ...inherited }]
        });
      }
    }
  };

  processBlockNodes(parseHtmlNodes(html));
  return blocks;
}

function parseMetaRecipientTable(tableNode) {
  const rows = collectTableRows(tableNode);
  const metaRows = [];
  const recipientLines = [];

  for (const r of rows) {
    const leftText = (r.cells[0] || '').trim();
    const rightText = (r.cells[1] || '').trim();
    if (leftText) {
      // Bentuk "Sifat : Penting" atau 2/3 kolom
      const colonIdx = leftText.indexOf(':');
      if (colonIdx > 0) {
        metaRows.push({
          label: leftText.slice(0, colonIdx).trim(),
          value: leftText.slice(colonIdx + 1).trim()
        });
      } else if (r.cells.length >= 2 && (r.cells[1] || '').trim().startsWith(':')) {
        metaRows.push({
          label: leftText,
          value: (r.cells[1] || '').replace(/^:\s*/, '').trim()
        });
      } else {
        metaRows.push({ label: leftText, value: '' });
      }
    }
    if (rightText && r.cells.length <= 2) {
      recipientLines.push(rightText);
    } else if (r.cells[r.cells.length - 1] && r.cells.length > 2) {
      recipientLines.push(r.cells[r.cells.length - 1].trim());
    }
  }

  // Pisahkan isi sel bila memakai newline / multi baris dalam satu <td>
  const expandedRecipient = [];
  const rowList = [];
  const walkTr = (n) => {
    if (!n || n.type !== 'element') return;
    if (n.tag === 'tr') {
      rowList.push(n);
      return;
    }
    (n.children || []).forEach(walkTr);
  };
  walkTr(tableNode);

  if (rowList.length > 0) {
    const tr = rowList[0];
    const tds = (tr.children || []).filter(c => c.type === 'element' && (c.tag === 'td' || c.tag === 'th'));
    if (tds.length >= 1) {
      const leftLines = collectLinesFromCell(tds[0]).map(l => l.trim()).filter(Boolean);
      metaRows.length = 0;
      for (const line of leftLines) {
        const cIdx = line.indexOf(':');
        if (cIdx > 0) {
          metaRows.push({ label: line.slice(0, cIdx).trim(), value: line.slice(cIdx + 1).trim() });
        } else {
          metaRows.push({ label: line, value: '' });
        }
      }
    }
    if (tds.length >= 2) {
      const rightLines = collectLinesFromCell(tds[tds.length - 1]).map(l => l.trim()).filter(Boolean);
      expandedRecipient.push(...rightLines);
    }
  }

  return {
    metaRows,
    recipientLines: expandedRecipient.length > 0 ? expandedRecipient : recipientLines
  };
}

function parseSignatureLinesToBlock(lines = [], schoolProfile = {}) {
  const firstLine = lines[0] || '';
  let city = schoolProfile.city || 'Garut';
  let date = '';
  const cityDateMatch = firstLine.match(/^([^,]+),\s*(.+)$/);
  if (cityDateMatch) {
    city = cityDateMatch[1].trim();
    date = cityDateMatch[2].trim();
  } else if (firstLine) {
    date = firstLine;
  }

  const title = lines[1] || schoolProfile.principalTitle || 'Kepala Sekolah';
  let name = schoolProfile.principalName || 'Dian Nurhamdani, S.Pd.';
  let nip = schoolProfile.principalNip || '-';

  const nipLine = lines.find(l => /^nip\b/i.test(l));
  if (nipLine) {
    nip = nipLine.replace(/^nip\.?\s*:?\s*/i, '').trim() || '-';
  }

  const candidates = lines.slice(2).filter(l => !/^nip\b/i.test(l) && !/^\s*$/.test(l));
  if (candidates.length > 0) {
    name = candidates[candidates.length - 1];
  }

  return { city, date, title, name, nip, type: 'letterSignature' };
}

/**
 * Menggabungkan seluruh halaman Smart Word Canvas menjadi satu DocumentModel utuh untuk diekspor ke .docx.
 */
export function buildDocModelFromSmartPagesData({
  pages = [],
  schoolProfile = {},
  letterOptions = {},
  meta = {}
} = {}) {
  const profileName = letterOptions.paperSize === 'f4' ? 'suratDinasF4' : 'suratDinas';
  const showKop = letterOptions.showKop !== false;
  const parsedBodyBlocks = [];

  let extractedTitle = meta.title || 'Surat Dinas Sekolah';
  let extractedNomor = meta.nomorSurat || '';
  let embeddedKopBlock = null;

  pages.forEach((page, pageIdx) => {
    if (pageIdx > 0) {
      parsedBodyBlocks.push({ type: 'pageBreak' });
    }
    const pageBlocks = parseSmartPageHtmlToBlocks(page?.html || '', schoolProfile);
    for (const b of pageBlocks) {
      if (b.type === 'letterKop') {
        if (pageIdx === 0 && !embeddedKopBlock) {
          embeddedKopBlock = {
            ...b,
            school: b.school || schoolProfile,
            image: b.image || schoolProfile?.kopImage || ''
          };
        }
        continue;
      }
      if (b.type === 'letterTitle') {
        if (b.title) extractedTitle = b.title;
        if (b.nomor) extractedNomor = b.nomor.replace(/^Nomor\s*:\s*/i, '').trim();
      }
      parsedBodyBlocks.push(b);
    }
  });

  const blocks = [];
  if (showKop) {
    const resolvedKop = embeddedKopBlock || {
      type: 'letterKop',
      school: schoolProfile,
      ...(schoolProfile?.kopImage ? { image: schoolProfile.kopImage } : {})
    };
    if (!resolvedKop.image && schoolProfile?.kopImage) {
      resolvedKop.image = schoolProfile.kopImage;
    }
    blocks.push(resolvedKop);
  } else if (embeddedKopBlock && embeddedKopBlock.image) {
    // Tetap pertahankan Kop bila eksplisit disematkan langsung di dalam HTML halaman
    blocks.push(embeddedKopBlock);
  }
  blocks.push(...parsedBodyBlocks);

  const normOpts = normalizePageSetupOptions(letterOptions);
  const resolvedRootKopImage = (blocks.find(b => b?.type === 'letterKop')?.image) || schoolProfile?.kopImage || '';

  return {
    meta: {
      title: extractedTitle,
      author: schoolProfile.schoolName || 'SMK IT Al-Hawari',
      year: new Date().getFullYear().toString()
    },
    profile: profileName,
    paperSize: normOpts.paperSize,
    orientation: normOpts.orientation,
    customMargins: normOpts.margins,
    fontFamily: normOpts.fontFamily,
    fontSize: normOpts.fontSize,
    lineSpacing: normOpts.lineSpacing,
    paragraphSpacing: normOpts.paragraphSpacing,
    pageNumbering: normOpts.pageNumbering,
    pageSetup: normOpts,
    letterData: {
      templateId: 'smart_word_pro',
      schoolProfile,
      ...(resolvedRootKopImage ? { kopImage: resolvedRootKopImage } : {}),
      formData: {
        judulSurat: extractedTitle,
        nomorSurat: extractedNomor
      },
      options: normOpts
    },
    blocks
  };
}

function runsToHtml(runs = []) {
  if (!Array.isArray(runs) || runs.length === 0) return '';
  return runs.map((r) => {
    let html = formatRunTextToHtml(r.text || '');
    if (r.bold) html = `<strong>${html}</strong>`;
    if (r.italic) html = `<em>${html}</em>`;
    if (r.underline) html = `<u>${html}</u>`;
    if (r.strike) html = `<s>${html}</s>`;
    if (r.sup) html = `<sup>${html}</sup>`;
    if (r.sub) html = `<sub>${html}</sub>`;
    const styleParts = [];
    if (r.fontFamily) {
      styleParts.push(`font-family: '${escapeHtmlText(r.fontFamily)}', serif`);
    }
    if (r.fontSizeHalfPt && r.fontSizeHalfPt !== 24) {
      styleParts.push(`font-size: ${Math.round((r.fontSizeHalfPt / 2) * 10) / 10}pt`);
    }
    if (r.color) {
      styleParts.push(`color: #${String(r.color).replace(/^#/, '')}`);
    }
    if (r.highlight) {
      styleParts.push(`background-color: #${String(r.highlight).replace(/^#/, '')}`);
    }
    if (styleParts.length > 0) {
      html = `<span style="${styleParts.join('; ')}">${html}</span>`;
    }
    return html;
  }).join('');
}

function renderTableCellParagraphHtml(p = {}) {
  const spParts = [];
  if (p.align) spParts.push(`text-align: ${p.align === 'both' ? 'justify' : p.align};`);
  if (p.spacingBefore !== undefined && p.spacingBefore > 0) {
    spParts.push(`margin-top: ${(p.spacingBefore / 20).toFixed(1)}pt;`);
  }
  if (p.spacingAfter !== undefined && p.spacingAfter > 0) {
    spParts.push(`margin-bottom: ${(p.spacingAfter / 20).toFixed(1)}pt;`);
  }
  const dataAttrs = `${p.spacingBefore !== undefined ? ` data-space-before="${p.spacingBefore}"` : ''}${p.spacingAfter !== undefined ? ` data-space-after="${p.spacingAfter}"` : ''}`;

  if (p.qrSlot) {
    return `<p class="smart-qr-slot" data-qr-slot="true"${p.qrCaption ? ` data-qr-caption="${escapeHtmlText(p.qrCaption)}"` : ''}${dataAttrs} style="${spParts.join(' ') || 'text-align: center;'}"></p>`;
  }

  const inner = Array.isArray(p.runs) && p.runs.length > 0
    ? runsToHtml(p.runs)
    : runsToHtml([{
        text: p.text ?? '',
        bold: p.bold,
        italic: p.italic,
        underline: p.underline,
        fontSizeHalfPt: p.fontSizeHalfPt,
        color: p.color
      }]);
  const styleAttr = spParts.length > 0 ? ` style="${spParts.join(' ')}"` : '';
  return `<p${dataAttrs}${styleAttr}>${inner || '<br>'}</p>`;
}

function renderRichTableCellHtml(cell, tag = 'td') {
  if (cell && typeof cell === 'object' && !Array.isArray(cell)) {
    const attrs = [];
    if (cell.colspan > 1) attrs.push(`colspan="${cell.colspan}"`);
    if (cell.rowspan > 1) attrs.push(`rowspan="${cell.rowspan}"`);
    if (cell.qrSlot) attrs.push(`data-qr-slot="true"`);
    if (cell.qrCaption) attrs.push(`data-qr-caption="${escapeHtmlText(cell.qrCaption)}"`);

    const styles = [];
    if (cell.align) styles.push(`text-align: ${cell.align === 'both' ? 'justify' : cell.align};`);
    if (cell.vAlign) {
      styles.push(`vertical-align: ${cell.vAlign === 'center' ? 'middle' : cell.vAlign};`);
      attrs.push(`data-v-align="${escapeHtmlText(cell.vAlign)}"`);
    }
    if (cell.shade) {
      const hex = cell.shade.startsWith('#') ? cell.shade : `#${cell.shade}`;
      styles.push(`background-color: ${hex};`);
      attrs.push(`data-cell-shade="${escapeHtmlText(hex)}"`);
    }
    if (cell.borders && typeof cell.borders === 'object' && Object.keys(cell.borders).length > 0) {
      attrs.push(`data-cell-borders="${escapeHtmlText(JSON.stringify(cell.borders))}"`);
      for (const side of ['top', 'bottom', 'left', 'right']) {
        if (cell.borders[side]) styles.push(`border-${side}: ${cell.borders[side]};`);
      }
    }
    if (styles.length > 0) attrs.push(`style="${styles.join(' ')}"`);
    const attrStr = attrs.length > 0 ? ` ${attrs.join(' ')}` : '';

    if (Array.isArray(cell.paragraphs) && cell.paragraphs.length > 0) {
      return `<${tag}${attrStr}>${cell.paragraphs.map(renderTableCellParagraphHtml).join('')}</${tag}>`;
    }

    const inner = Array.isArray(cell.runs) && cell.runs.length > 0
      ? runsToHtml(cell.runs)
      : runsToHtml([{
          text: cell.text ?? '',
          bold: cell.bold,
          italic: cell.italic,
          underline: cell.underline,
          fontSizeHalfPt: cell.fontSizeHalfPt,
          color: cell.color
        }]);
    return `<${tag}${attrStr}>${inner}</${tag}>`;
  }
  return `<${tag}>${formatRunTextToHtml(cell ?? '')}</${tag}>`;
}

export function renderTableBlockToHtml(b = {}) {
  const rows = b.rows || [];
  const borderStyle = b.borderStyle || 'grid';
  const classes = ['smart-word-table'];
  if (['sppd', 'none', 'box', 'horizontal', 'header-only'].includes(borderStyle)) {
    classes.push(`smart-table-${borderStyle}`);
  }
  if (b.headerShading === false) classes.push('no-header-bg');
  if (b.headerBold === false) classes.push('no-header-bold');

  const attrs = [`class="${classes.join(' ')}"`];
  const tblStyles = [];
  if (borderStyle !== 'grid') attrs.push(`data-border-style="${borderStyle}"`);
  if (b.borderLine && b.borderLine !== 'solid') {
    attrs.push(`data-border-line="${escapeHtmlText(b.borderLine)}"`);
    tblStyles.push(`--tbl-bs: ${b.borderLine};`);
  }
  if (Number(b.borderWidthPx) > 0 && Number(b.borderWidthPx) !== 1) {
    attrs.push(`data-border-width="${Number(b.borderWidthPx)}"`);
    tblStyles.push(`--tbl-bw: ${Number(b.borderWidthPx)}px;`);
  }
  if (b.borderColor && String(b.borderColor).toUpperCase() !== '#000000') {
    const bc = normalizeHexColor(b.borderColor, '#000000');
    attrs.push(`data-border-color="${escapeHtmlText(bc)}"`);
    tblStyles.push(`--tbl-bc: ${bc};`);
  }
  if (b.tableAlign && b.tableAlign !== 'left') {
    attrs.push(`data-table-align="${escapeHtmlText(b.tableAlign)}"`);
  }
  if (b.cellPadding && b.cellPadding !== 'normal') {
    attrs.push(`data-cell-padding="${escapeHtmlText(b.cellPadding)}"`);
  }
  if (b.headerShading === false) attrs.push('data-header-shading="false"');
  if (b.headerBold === false) attrs.push('data-header-bold="false"');
  if (Array.isArray(b.colWidthsPct) && b.colWidthsPct.length > 0) {
    attrs.push(`data-col-widths="${b.colWidthsPct.join(',')}"`);
  }
  if (b.tableWidthPct && Number(b.tableWidthPct) >= 30 && Number(b.tableWidthPct) < 100) {
    attrs.push(`data-table-width-pct="${b.tableWidthPct}"`);
    tblStyles.push(`width: ${b.tableWidthPct}%;`);
  }
  if (tblStyles.length > 0) {
    attrs.push(`style="${tblStyles.join(' ')}"`);
  }

  const colgroupHtml = Array.isArray(b.colWidthsPct) && b.colWidthsPct.length > 0
    ? `<colgroup>${b.colWidthsPct.map(w => `<col style="width: ${w}%;">`).join('')}</colgroup>`
    : '';

  const headRows = [];
  const bodyRows = [];
  let reachedBody = false;

  rows.forEach((rowEntry, idx) => {
    const rowObj = (rowEntry && typeof rowEntry === 'object' && !Array.isArray(rowEntry))
      ? {
          cells: rowEntry.cells || [],
          isHeader: 'isHeader' in rowEntry ? Boolean(rowEntry.isHeader) : (b.headerRow !== false && idx === 0),
          minHeightCm: Number(rowEntry.minHeightCm) || 0
        }
      : {
          cells: Array.isArray(rowEntry) ? rowEntry : [],
          isHeader: b.headerRow !== false && idx === 0,
          minHeightCm: 0
        };

    if (!reachedBody && rowObj.isHeader) {
      headRows.push(rowObj);
    } else {
      reachedBody = true;
      bodyRows.push(rowObj);
    }
  });

  const renderRowHtml = (rowObj, tag) => {
    const rAttrs = [];
    if (rowObj.isHeader) rAttrs.push('data-header="true"');
    if (rowObj.minHeightCm > 0) {
      rAttrs.push(`data-min-height="${rowObj.minHeightCm}"`);
      rAttrs.push(`style="height: ${rowObj.minHeightCm}cm;"`);
    }
    const rAttrStr = rAttrs.length > 0 ? ` ${rAttrs.join(' ')}` : '';
    return `<tr${rAttrStr}>${(rowObj.cells || []).map(c => renderRichTableCellHtml(c, tag)).join('')}</tr>`;
  };

  const headHtml = headRows.length > 0
    ? `<thead>${headRows.map(r => renderRowHtml(r, 'th')).join('')}</thead>`
    : '';
  const bodyHtml = bodyRows.length > 0
    ? `<tbody>${bodyRows.map(r => renderRowHtml(r, 'td')).join('')}</tbody>`
    : '';

  return `<table ${attrs.join(' ')}>${colgroupHtml}${headHtml}${bodyHtml}</table>`;
}

/**
 * Mengonversi DocumentModel (baik bawaan, hasil AI, atau hasil impor .docx) ke daftar halaman Smart HTML.
 */
export function docModelToSmartPages(docModel, schoolProfile = {}) {
  const blocks = docModel?.blocks || [];
  const pages = [{ id: `spage-${Date.now()}-1`, html: '', isManualBreak: false }];
  let currentParts = [];

  const flushPage = (isManual = false) => {
    pages[pages.length - 1].html = currentParts.join('\n') || '<p><br></p>';
    currentParts = [];
    pages.push({ id: `spage-${Date.now()}-${pages.length + 1}`, html: '', isManualBreak: isManual });
  };

  for (const b of blocks) {
    if (!b || b.type === 'letterKop') continue;

    if (b.type === 'pageBreak') {
      flushPage(true);
      continue;
    }

    if (b.type === 'letterTitle') {
      const titleText = b.title || 'SURAT DINAS SEKOLAH';
      const nomorText = b.hideNomor || b.nomor === '' ? '' : (b.nomor || 'Nomor: -');
      currentParts.push(`<h2 class="smart-doc-title" data-smart-role="title" style="text-align: center;">${escapeHtmlText(titleText)}</h2>`);
      if (nomorText) {
        currentParts.push(`<p class="smart-doc-nomor" data-smart-role="nomor" style="text-align: center;">${escapeHtmlText(nomorText)}</p>`);
      }

      if (b.metaRecipient) {
        currentParts.push(renderMetaRecipientTableHtml(b.metaRecipient));
      }
      continue;
    }

    if (b.type === 'letterMetaRecipient') {
      currentParts.push(renderMetaRecipientTableHtml(b));
      continue;
    }

    if (b.type === 'identityTable') {
      const hasCustomW = Array.isArray(b.colWidthsPct) && b.colWidthsPct.length >= 2;
      const w0 = hasCustomW ? b.colWidthsPct[0] : 30;
      const w1 = hasCustomW ? b.colWidthsPct[1] : 70;
      const colAttr = hasCustomW ? ` data-col-widths="${w0},${w1}"` : '';
      const colGroup = hasCustomW ? `<colgroup><col style="width: ${w0}%;"><col style="width: ${w1}%;"></colgroup>` : '';
      const rowsHtml = (b.rows || []).map(r => {
        const rawLabel = String(r.label ?? '').replace(/^[\r\n]+|[\r\n]+$/g, '');
        const rawVal = String(r.value ?? '').replace(/^[\r\n]+|[\r\n]+$/g, '');
        const trimmedVal = rawVal.trimStart();
        const normVal = trimmedVal.startsWith(':')
          ? rawVal
          : (trimmedVal ? `: ${rawVal}` : ': ');
        return `<tr><td style="width: ${w0}%;">${formatRunTextToHtml(rawLabel)}</td><td>${formatRunTextToHtml(normVal)}</td></tr>`;
      }).join('');
      currentParts.push(`<table class="smart-identity-table" data-smart-role="identity-table"${colAttr}>${colGroup}<tbody>${rowsHtml}</tbody></table>`);
      continue;
    }

    if (b.type === 'table') {
      currentParts.push(renderTableBlockToHtml(b));
      continue;
    }

    if (b.type === 'list') {
      const spec = getListStyleSpec(b.listStyle, b.ordered !== false);
      const startNum = Math.max(1, parseInt(b.startAt || 1, 10) || 1);
      const typeAttr = spec.htmlType ? ` type="${spec.htmlType}"` : '';
      const startAttr = spec.htmlTag === 'ol' && startNum > 1 ? ` start="${startNum}"` : '';
      const listStyles = [`list-style-type: ${spec.cssType}`];
      if (b.leftIndentCm && Number(b.leftIndentCm) > 0) listStyles.push(`margin-left: ${Number(b.leftIndentCm)}cm`);
      if (b.lineSpacing) listStyles.push(`line-height: ${b.lineSpacing}`);
      const liHtml = (b.items || []).map(item => {
        if (typeof item === 'string') return `<li>${formatRunTextToHtml(item)}</li>`;
        if (Array.isArray(item)) return `<li>${runsToHtml(item)}</li>`;
        return `<li>${formatRunTextToHtml(item?.text || '')}</li>`;
      }).join('');
      currentParts.push(`<${spec.htmlTag} data-list-style="${spec.key}"${typeAttr}${startAttr} style="${listStyles.join('; ')}">${liHtml}</${spec.htmlTag}>`);
      continue;
    }

    if (b.type === 'image' && b.src) {
      currentParts.push(buildDocImageFigureHtml(b));
      continue;
    }

    if (b.type === 'divider') {
      currentParts.push(`<hr class="doc-divider-line${b.double ? ' is-double' : ''}">`);
      continue;
    }

    if (b.type === 'callout' || b.type === 'blockquote') {
      const inner = b.runs ? runsToHtml(b.runs) : formatRunTextToHtml(b.text || '');
      currentParts.push(`<blockquote class="doc-callout-box">${inner}</blockquote>`);
      continue;
    }

    if (b.type === 'heading') {
      const lvl = Math.min(Math.max(Number(b.level) || 2, 1), 3);
      const inner = b.runs ? runsToHtml(b.runs) : formatRunTextToHtml(b.text || '');
      currentParts.push(`<h${lvl}>${inner}</h${lvl}>`);
      continue;
    }

    if (b.type === 'letterSignature') {
      currentParts.push(renderSignatureTableHtml(b, schoolProfile));
      continue;
    }

    if (b.type === 'paragraph') {
      const inner = b.runs ? runsToHtml(b.runs) : formatRunTextToHtml(b.text || '');
      const styleParts = [];
      if (b.alignment) {
        styleParts.push(`text-align: ${b.alignment === 'both' ? 'justify' : b.alignment};`);
      }
      if (b.firstLineIndentCm !== undefined && Number(b.firstLineIndentCm) > 0) {
        styleParts.push(`text-indent: ${Number(b.firstLineIndentCm)}cm;`);
      }
      if (b.leftIndentCm !== undefined && Number(b.leftIndentCm) > 0) {
        styleParts.push(`padding-left: ${Number(b.leftIndentCm)}cm;`);
      }
      if (b.lineSpacing !== undefined && Number(b.lineSpacing) > 0) {
        styleParts.push(`line-height: ${Number(b.lineSpacing)};`);
      }
      if (b.fontFamily) {
        styleParts.push(`font-family: '${escapeHtmlText(b.fontFamily)}', serif;`);
      }
      if (b.fontSizePt) {
        styleParts.push(`font-size: ${Number(b.fontSizePt)}pt;`);
      }
      if (b.bold !== undefined) {
        styleParts.push(`font-weight: ${b.bold ? 'bold' : 'normal'};`);
      }
      if (b.italic !== undefined) {
        styleParts.push(`font-style: ${b.italic ? 'italic' : 'normal'};`);
      }
      if (b.underline !== undefined) {
        styleParts.push(`text-decoration: ${b.underline ? 'underline' : 'none'};`);
      }
      if (b.spacingBefore !== undefined && b.spacingBefore > 0) {
        styleParts.push(`margin-top: ${(b.spacingBefore / 20).toFixed(1)}pt;`);
      }
      if (b.spacingAfter !== undefined && b.spacingAfter > 0) {
        styleParts.push(`margin-bottom: ${(b.spacingAfter / 20).toFixed(1)}pt;`);
      }
      const dataAttrs = `${b.spacingBefore !== undefined ? ` data-space-before="${b.spacingBefore}"` : ''}${b.spacingAfter !== undefined ? ` data-space-after="${b.spacingAfter}"` : ''}`;
      const styleAttr = styleParts.length > 0 ? ` style="${styleParts.join(' ')}"` : '';
      currentParts.push(`<p${dataAttrs}${styleAttr}>${inner || '<br>'}</p>`);
    }
  }

  pages[pages.length - 1].html = currentParts.join('\n') || '<p><br></p>';

  return {
    pages,
    meta: {
      title: docModel?.meta?.title || 'Surat Dinas Sekolah',
      nomorSurat: docModel?.letterData?.formData?.nomorSurat || ''
    }
  };
}

function renderMetaRecipientTableHtml(mr = {}) {
  const effectiveRows = (Array.isArray(mr.metaRows) && mr.metaRows.length > 0)
    ? mr.metaRows
    : [
        ...(mr.sifat ? [{ label: 'Sifat', value: String(mr.sifat) }] : []),
        ...(mr.lampiran ? [{ label: 'Lampiran', value: String(mr.lampiran) }] : []),
        ...((mr.perihal || mr.hal) ? [{ label: 'Perihal', value: String(mr.perihal || mr.hal) }] : [])
      ];
  const leftLines = effectiveRows
    .map(m => `${escapeHtmlText(m.label || '')} : ${escapeHtmlText(m.value || '')}`)
    .join('<br>');
  const rightLines = (mr.recipientLines || [])
    .map(l => escapeHtmlText(l))
    .join('<br>');

  return `
<table class="smart-meta-table" data-smart-role="meta-recipient">
  <tbody>
    <tr>
      <td style="width: 55%;">${leftLines || 'Sifat : Penting<br>Perihal : Surat Dinas'}</td>
      <td style="width: 45%;">${rightLines || 'Kepada<br>Yth. Bapak/Ibu<br>Di Tempat'}</td>
    </tr>
  </tbody>
</table>`.trim();
}

export function renderSignatureTableHtml(sig = {}, school = {}) {
  const showLeft = Boolean(sig.showLeftAdminSig);
  const showRight = sig.showRightKepsekSig !== false;
  if (!showLeft && !showRight) return '';

  const city = sig.city || school.city || 'Garut';
  const date = sig.date || new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
  const title = sig.title || school.principalTitle || 'Kepala Sekolah';
  const name = sig.name || school.principalName || 'Dian Nurhamdani, S.Pd.';
  const nipRaw = sig.nip && sig.nip !== '-' ? sig.nip : (school.principalNip || '-');
  const nipLine = `<br>${escapeHtmlText(formatSignerNipLine(nipRaw))}`;

  const qrSizeCm = Math.max(1.6, Math.min(3.8, Number(sig.qrSizeCm) || 2.4));
  const adminWidthCm = Math.max(1.8, Math.min(5.0, Number(sig.adminSigWidthCm) || Number(sig.sigImgWidthCm) || 3.1));
  const adminMaxHCm = Number((adminWidthCm * 0.47).toFixed(2));
  const kepsekWidthCm = Math.max(1.8, Math.min(5.0, Number(sig.kepsekSigWidthCm) || Number(sig.rightSigWidthCm) || Number(sig.sigImgWidthCm) || 3.1));
  const kepsekMaxHCm = Number((kepsekWidthCm * 0.47).toFixed(2));
  const useInlineQr = sig.signatureMode === 'qr' && Boolean(sig.qrImage);
  const useDigitalRight = !useInlineQr && sig.signatureMode === 'digital';
  const rightSigImg = useDigitalRight ? (sig.rightSignatureImage || school.principalSignatureImage || '') : '';
  const qrCaption = sig.qrCaption || 'Disahkan secara elektronik';

  const leftLead = String(sig.leftLead ?? school.adminFinanceLead ?? 'Hormat kami').trim();
  const leftTitle = String(sig.leftTitle || school.adminFinanceTitle || 'Bagian Administrasi').trim();
  const leftName = String(sig.leftName || school.adminFinanceName || school.tuName || '').trim();
  const leftImg = (sig.useAdminSigImage !== false) ? (sig.leftSignatureImage || '') : '';
  const adminWrap = normalizeWrapMode(sig.adminWrapMode || 'in_line');
  const adminOx = Number(sig.adminOffsetXCm) || 0;
  const adminOy = Number(sig.adminOffsetYCm) || 0;
  const kepsekWrap = normalizeWrapMode(sig.kepsekWrapMode || 'in_line');
  const kepsekOx = Number(sig.kepsekOffsetXCm) || 0;
  const kepsekOy = Number(sig.kepsekOffsetYCm) || 0;
  const qrWrap = normalizeWrapMode(sig.qrWrapMode || 'in_line');
  const qrOx = Number(sig.qrOffsetXCm) || 0;
  const qrOy = Number(sig.qrOffsetYCm) || 0;
  const buildSigWrapStyle = (w, ox, oy) => {
    const parts = [];
    if (w !== 'in_line' || ox !== 0 || oy !== 0) {
      parts.push('position: relative', `left: ${ox}cm`, `top: ${oy}cm`);
    }
    if (w === 'behind') parts.push('z-index: 0', 'opacity: 0.88');
    else if (w === 'front') parts.push('z-index: 25');
    return parts.length ? ` style="${parts.join('; ')};"` : '';
  };

  const hasCustomGap = Number.isFinite(Number(sig.sigGapPct));
  const gapPct = hasCustomGap ? Math.max(0, Math.min(32, Number(sig.sigGapPct))) : 18;
  const leftPct = showLeft ? Math.max(26, Math.min(50, Number(sig.leftColPct) || 38)) : Math.max(42, Math.min(68, 42 + gapPct));
  const dualGapPct = (showLeft && showRight) ? Math.min(gapPct, Math.max(0, 72 - leftPct)) : 0;
  const rightPct = showLeft
    ? Math.max(28, 100 - leftPct - dualGapPct)
    : Math.max(30, 100 - leftPct);

  const leftTdHtml = showLeft
    ? `
      <td class="smart-sig-left" data-sig-left="1" style="width: ${leftPct}%; text-align: center; vertical-align: top;">
        ${leftLead ? `<strong>${escapeHtmlText(leftLead)}</strong><br>` : ''}
        <span>${escapeHtmlText(leftTitle)}</span><br>
        ${leftImg
          ? `<div class="smart-sig-admin-wrap wrap-${adminWrap}" data-sig-role="admin" data-wrap-mode="${adminWrap}" data-ox-cm="${adminOx}" data-oy-cm="${adminOy}"${buildSigWrapStyle(adminWrap, adminOx, adminOy)}><img src="${escapeHtmlText(leftImg)}" alt="TTD Administrasi" class="smart-sig-admin-img" data-sig-role="admin" data-admin-cm="${adminWidthCm}" style="width: ${adminWidthCm}cm; max-height: ${adminMaxHCm}cm;" /></div>`
          : `<div class="smart-sig-manual-space"><br><br><br></div>`
        }
        <div><strong><u>${escapeHtmlText(leftName)}</u></strong></div>
      </td>
    `.trim()
    : `<td class="smart-sig-spacer" style="width: ${leftPct}%;"></td>`;

  const gapTdHtml = (showLeft && showRight && dualGapPct > 0)
    ? `<td class="smart-sig-gap" data-sig-gap="1" style="width: ${dualGapPct}%;"></td>`
    : '';

  const rightBodyHtml = useInlineQr
    ? `
      <div class="smart-sig-qr-wrap wrap-${qrWrap}" data-sig-role="qr" data-wrap-mode="${qrWrap}" data-ox-cm="${qrOx}" data-oy-cm="${qrOy}"${buildSigWrapStyle(qrWrap, qrOx, qrOy)}>
        <img src="${escapeHtmlText(sig.qrImage)}" alt="Barcode QR Pengesahan Surat" class="smart-sig-qr-img" data-sig-role="qr" data-qr-cm="${qrSizeCm}" style="width: ${qrSizeCm}cm; height: ${qrSizeCm}cm;" />
        <div class="smart-sig-qr-cap">${escapeHtmlText(qrCaption)}</div>
      </div>
    `.trim()
    : (useDigitalRight
      ? (rightSigImg
        ? `<div class="smart-sig-kepsek-wrap wrap-${kepsekWrap}" data-sig-role="kepsek" data-wrap-mode="${kepsekWrap}" data-ox-cm="${kepsekOx}" data-oy-cm="${kepsekOy}"${buildSigWrapStyle(kepsekWrap, kepsekOx, kepsekOy)}><img src="${escapeHtmlText(rightSigImg)}" alt="TTD Digital Kepala Sekolah" class="smart-sig-kepsek-img" data-sig-role="kepsek" data-kepsek-cm="${kepsekWidthCm}" style="width: ${kepsekWidthCm}cm; max-height: ${kepsekMaxHCm}cm;" /></div>`
        : `<div class="smart-sig-kepsek-placeholder">[Belum Upload TTD Digital Kepsek di Profil]</div>`)
      : '<div class="smart-sig-manual-space"><br><br><br></div>');

  const rightTdHtml = showRight
    ? `
      <td class="smart-sig-cell" style="width: ${rightPct}%; text-align: left; vertical-align: top;">
        ${escapeHtmlText(city)}, ${escapeHtmlText(date)}<br>
        ${escapeHtmlText(title)}<br>
        ${rightBodyHtml}
        <div><strong><u>${escapeHtmlText(name)}</u></strong>${nipLine}</div>
      </td>
    `.trim()
    : '<td class="smart-sig-spacer"></td>';

  return `
<table class="smart-sig-table" data-smart-role="signature" data-sig-layout="${showLeft ? 'dual' : 'single'}" data-left-col-pct="${leftPct}" data-gap-pct="${showLeft ? dualGapPct : gapPct}" data-qr-cm="${qrSizeCm}" data-admin-cm="${adminWidthCm}" data-kepsek-cm="${kepsekWidthCm}" data-admin-wrap="${adminWrap}" data-admin-ox="${adminOx}" data-admin-oy="${adminOy}" data-kepsek-wrap="${kepsekWrap}" data-kepsek-ox="${kepsekOx}" data-kepsek-oy="${kepsekOy}" data-qr-wrap="${qrWrap}" data-qr-ox="${qrOx}" data-qr-oy="${qrOy}">
  <tbody>
    <tr>
      ${leftTdHtml}
      ${gapTdHtml}
      ${rightTdHtml}
    </tr>
  </tbody>
</table>`.trim();
}

/**
 * Mengekstrak snapshot JSON dari halaman Smart Word Canvas untuk dikirim ke `editDocumentWithAi`.
 */
export function extractSmartSnapshotFromPages(pages = [], schoolProfile = {}) {
  const docModel = buildDocModelFromSmartPagesData({ pages, schoolProfile });
  let letterTitle = 'SURAT DINAS SEKOLAH';
  let nomorSurat = '';
  let hideMetaRecipient = true;
  let sifat = 'Penting';
  let hal = '';
  let tujuan = '';
  const bodyBlocks = [];
  let signer = {
    city: schoolProfile.city || 'Garut',
    date: new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' }),
    title: schoolProfile.principalTitle || 'Kepala Sekolah',
    name: schoolProfile.principalName || 'Dian Nurhamdani, S.Pd.',
    nip: schoolProfile.principalNip || '-'
  };

  for (const b of docModel.blocks) {
    if (b.type === 'letterTitle') {
      letterTitle = b.title || letterTitle;
      nomorSurat = (b.nomor || '').replace(/^Nomor\s*:\s*/i, '').trim();
      if (b.metaRecipient) {
        hideMetaRecipient = false;
        const sifatRow = (b.metaRecipient.metaRows || []).find(r => /sifat/i.test(r.label));
        const halRow = (b.metaRecipient.metaRows || []).find(r => /hal|perihal/i.test(r.label));
        if (sifatRow) sifat = sifatRow.value;
        if (halRow) hal = halRow.value;
        tujuan = (b.metaRecipient.recipientLines || []).join(' ');
      }
    } else if (b.type === 'letterMetaRecipient') {
      hideMetaRecipient = false;
      const sifatRow = (b.metaRows || []).find(r => /sifat/i.test(r.label));
      const halRow = (b.metaRows || []).find(r => /hal|perihal/i.test(r.label));
      if (sifatRow) sifat = sifatRow.value;
      if (halRow) hal = halRow.value;
      tujuan = (b.recipientLines || []).join(' ');
    } else if (b.type === 'identityTable') {
      bodyBlocks.push({ type: 'identityTable', rows: b.rows || [] });
    } else if (b.type === 'table') {
      bodyBlocks.push({
        type: 'table',
        borderStyle: b.borderStyle || 'grid',
        headerRow: b.headerRow !== false,
        ...(b.headerShading !== undefined ? { headerShading: b.headerShading } : {}),
        ...(b.headerBold !== undefined ? { headerBold: b.headerBold } : {}),
        ...(Array.isArray(b.colWidthsPct) ? { colWidthsPct: b.colWidthsPct } : {}),
        rows: b.rows || []
      });
    } else if (b.type === 'pageBreak') {
      bodyBlocks.push({ type: 'pageBreak' });
    } else if (b.type === 'paragraph') {
      const txt = (b.runs || []).map(r => r.text).join('').trim();
      if (txt) {
        bodyBlocks.push({
          type: 'paragraph',
          text: txt,
          ...(b.alignment ? { alignment: b.alignment } : {})
        });
      }
    } else if (b.type === 'list') {
      const itemsText = (b.items || []).map(it => (Array.isArray(it) ? it.map(r => r.text).join('') : String(it)));
      itemsText.forEach((it, idx) => bodyBlocks.push({ type: 'paragraph', text: `${idx + 1}. ${it}` }));
    } else if (b.type === 'letterSignature') {
      signer = {
        city: b.city || signer.city,
        date: b.date || signer.date,
        title: b.title || signer.title,
        name: b.name || signer.name,
        nip: b.nip || signer.nip
      };
    }
  }

  return {
    letterTitle,
    nomorSurat,
    hideMetaRecipient,
    sifat,
    hal,
    tujuan,
    blocks: bodyBlocks,
    signer
  };
}

/**
 * Mengonversi respons JSON dari AI Copilot (`COPILOT_SYSTEM_PROMPT`) atau AI Editor (`EDITOR_SYSTEM_PROMPT`)
 * menjadi DocumentModel lengkap siap ditampilkan di Smart Word Canvas.
 */
export function aiJsonToSmartDocModel(parsedJson = {}, schoolProfile = {}, letterOptions = {}) {
  const extracted = extractPageSetupFromAiPayload(parsedJson, letterOptions);
  const resolvedOpts = extracted ? extracted.full : normalizePageSetupOptions(letterOptions);

  if (parsedJson.templatePreset === 'surat_tugas_sppd') {
    const sppdModel = buildSuratTugasSppdDocModel(
      parsedJson.formData || parsedJson,
      schoolProfile,
      {
        ...resolvedOpts,
        paperSize: extracted?.partial?.paperSize || parsedJson.paperSize || resolvedOpts.paperSize || 'f4'
      }
    );
    sppdModel.pageSetup = normalizePageSetupOptions(
      { ...resolvedOpts, paperSize: sppdModel.paperSize || resolvedOpts.paperSize },
      resolvedOpts
    );
    sppdModel.fontFamily = sppdModel.pageSetup.fontFamily;
    sppdModel.fontSize = sppdModel.pageSetup.fontSize;
    sppdModel.lineSpacing = sppdModel.pageSetup.lineSpacing;
    sppdModel.paragraphSpacing = sppdModel.pageSetup.paragraphSpacing;
    sppdModel.pageNumbering = sppdModel.pageSetup.pageNumbering;
    return sppdModel;
  }

  const documentKind = String(parsedJson.documentKind || '').toLowerCase() === 'long_document' ? 'long_document' : 'letter';
  const isLongDoc = documentKind === 'long_document';
  const showKop = parsedJson.hideKop === true || parsedJson?.pageSetup?.showKop === false ? false : resolvedOpts.showKop !== false;
  const finalOpts = showKop === resolvedOpts.showKop ? resolvedOpts : { ...resolvedOpts, showKop };
  const finalPartial = showKop ? extracted?.partial : { ...(extracted?.partial || {}), showKop: false };

  const title = (parsedJson.letterTitle || parsedJson.title || (isLongDoc ? 'DOKUMEN RESMI' : 'SURAT DINAS SEKOLAH')).trim();
  const contextText = `${title} ${parsedJson.hal || parsedJson.perihal || ''}`;
  const rawNomor = (parsedJson.nomorSurat || '').trim();
  const hideNomor = parsedJson.hideNomor === true || (isLongDoc && !rawNomor && parsedJson.hideNomor !== false);
  const unitSchoolCode = getSchoolCodeFromProfile(schoolProfile);
  const nomorFinal = hideNomor
    ? ''
    : (rawNomor
        ? formatSmartNomorSurat({
            rawNomor,
            contextText,
            forcedTypeCode: parsedJson.kodeJenisSurat || '',
            schoolCode: unitSchoolCode,
            numberingPattern: schoolProfile?.numberingPattern || '',
            numberingPatternCustomized: Boolean(schoolProfile?.numberingPatternCustomized)
          })
        : formatSmartNomorSurat({
            forcedTypeCode: detectLetterTypeCode(contextText),
            sequenceNumber: store.getNextOutgoingSequence(),
            schoolCode: unitSchoolCode,
            numberingPattern: schoolProfile?.numberingPattern || '',
            numberingPatternCustomized: Boolean(schoolProfile?.numberingPatternCustomized)
          }));

  const blocks = showKop ? [{ type: 'letterKop', school: schoolProfile }] : [];
  const hideMeta = parsedJson.hideMetaRecipient !== undefined
    ? parsedJson.hideMetaRecipient === true
    : isLongDoc;

  const metaRecipient = hideMeta
    ? null
    : {
        metaRows: [
          { label: 'Sifat', value: parsedJson.sifat || 'Penting' },
          ...(parsedJson.lampiran && parsedJson.lampiran !== '-' ? [{ label: 'Lampiran', value: parsedJson.lampiran }] : []),
          { label: 'Perihal', value: parsedJson.hal || parsedJson.perihal || title }
        ],
        recipientLines: [
          'Kepada',
          parsedJson.tujuan
            ? (parsedJson.tujuan.toLowerCase().startsWith('yth') ? parsedJson.tujuan : `Yth. ${parsedJson.tujuan}`)
            : 'Yth. Bapak/Ibu',
          'Di Tempat'
        ]
      };

  blocks.push(
    {
      type: 'letterTitle',
      title: title.toUpperCase(),
      nomor: hideNomor ? '' : `Nomor: ${nomorFinal}`,
      hideNomor,
      ...(metaRecipient ? { metaRecipient } : {})
    },
    ...convertAiBlocksToDocumentBlocks(parsedJson.blocks)
  );

  if (parsedJson.hideSignature !== true) {
    const sig = parsedJson.signer || {};
    blocks.push({
      type: 'letterSignature',
      city: sig.city || schoolProfile.city || 'Garut',
      date: sig.date || parsedJson.tanggalSurat || new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' }),
      title: sig.title || schoolProfile.principalTitle || 'Kepala Sekolah',
      name: sig.name || schoolProfile.principalName || 'Dian Nurhamdani, S.Pd.',
      nip: sig.nip && sig.nip !== '-' ? sig.nip : (schoolProfile.principalNip || '-')
    });
  }

  if (Array.isArray(parsedJson.tembusan) && parsedJson.tembusan.length > 0) {
    blocks.push({
      type: 'paragraph',
      style: 'letterBody',
      alignment: 'left',
      runs: [{ text: 'Tembusan:', bold: true }]
    });
    parsedJson.tembusan.forEach((t) => {
      blocks.push({
        type: 'paragraph',
        style: 'letterBody',
        alignment: 'left',
        runs: [{ text: String(t) }]
      });
    });
  }

  const resolvedPaper = finalOpts.paperSize || 'a4';

  return {
    meta: {
      title,
      author: schoolProfile.schoolName || 'SMK IT Al-Hawari',
      year: new Date().getFullYear().toString()
    },
    documentKind,
    profile: resolvedPaper === 'f4' ? 'suratDinasF4' : 'suratDinas',
    paperSize: resolvedPaper,
    orientation: finalOpts.orientation,
    customMargins: finalOpts.margins,
    fontFamily: finalOpts.fontFamily,
    fontSize: finalOpts.fontSize,
    lineSpacing: finalOpts.lineSpacing,
    paragraphSpacing: finalOpts.paragraphSpacing,
    pageNumbering: finalOpts.pageNumbering,
    headerFooter: finalOpts.headerFooter,
    watermark: finalOpts.watermark,
    pageSetup: finalOpts,
    ...(finalPartial ? { extractedPageSetup: finalPartial } : {}),
    letterData: {
      templateId: isLongDoc ? 'smart_long_document_ai' : 'smart_word_ai',
      schoolProfile,
      formData: {
        judulSurat: title,
        nomorSurat: nomorFinal
      },
      options: finalOpts
    },
    blocks
  };
}

// =========================================================================
// BAGIAN 2: BRIDGE GETTER UNTUK HEADER DOWNLOAD GLOBAL & STATE HELPERS
// =========================================================================

let activeLivePagesExtractor = null;
let activeSmartAuthorizeHandler = null;
let activeSmartRequestAccHandler = null;
let activeSmartPostPrintHandler = null;
let activeSmartPagesRoot = null;

/**
 * Mengambil DocumentModel terkini dari Kanvas Word Pro (dipanggil header Unduh .docx atau Simpan).
 */
export function getActiveSmartDocModel() {
  const state = store.getState();
  const baseSchool = state.smartDocument?.schoolProfile
    || resolveDocumentSchoolProfile(state.smartDocument?.pendingDocModel || state.smartDocument, store.getSchoolProfile(), state.kopGallery || []);
  const liveStack = (activeSmartPagesRoot && activeSmartPagesRoot.isConnected)
    ? activeSmartPagesRoot
    : (typeof document !== 'undefined' ? document.getElementById('smart-pages-stack') : null);
  const liveKopImg = liveStack?.querySelector?.('#smart-kop-container .sheet-kop-image, .sheet-kop-image');
  const liveKopSrc = liveKopImg?.getAttribute?.('src') || liveKopImg?.src || '';
  const school = (liveKopSrc && baseSchool)
    ? { ...baseSchool, kopImage: liveKopSrc }
    : baseSchool;

  const opts = state.letterOptions || {};
  const pages = activeLivePagesExtractor
    ? activeLivePagesExtractor()
    : (state.smartDocument?.pages?.length
        ? state.smartDocument.pages
        : state.smartDocument?.pendingDocModel
        ? docModelToSmartPages(state.smartDocument.pendingDocModel, school).pages
        : docModelToSmartPages(state.document, school).pages);

  const model = buildDocModelFromSmartPagesData({
    pages,
    schoolProfile: school,
    letterOptions: opts,
    meta: state.smartDocument?.meta || {}
  });
  model.targetUnitId = state.smartDocument?.targetUnitId || school?.unitId || store.getActiveUnitId();
  if (state.smartDocument?.verification) {
    model.verification = state.smartDocument.verification;
  }
  if (state.smartDocument?.qrPlacement) {
    model.qrPlacement = state.smartDocument.qrPlacement;
  }
  return model;
}

/**
 * Helper global Cetak / PDF untuk Kanvas Word Pro dengan Pilihan Barcode QR vs Kosongan TTD Manual.
 */
export function triggerSmartCanvasPrintWithChoice() {
  const smartDoc = store.getState().smartDocument;
  const verification = smartDoc?.verification || null;
  const isRevoked = verification?.verificationStatus === 'revoked';
  const isVerifiedSah = Boolean(verification?.isVerifiedSah && !isRevoked && verification?.qrDataUrl);
  const model = getActiveSmartDocModel();

  const stackEl = (activeSmartPagesRoot && activeSmartPagesRoot.isConnected)
    ? activeSmartPagesRoot
    : document.getElementById('smart-pages-stack');
  const sheetEls = stackEl ? Array.from(stackEl.querySelectorAll('.smart-paper-sheet')) : [];
  const school = store.getEffectiveSchoolForDocument(model);
  const effectiveRole = verification?.signerRole || 'kepala_sekolah';
  const printOpts = store.getLetterOptions();
  const resolvedPageNumPos = printOpts.pageNumbering?.enabled
    ? (printOpts.pageNumbering.position || 'bottom-center')
    : printOpts.pageNumberPosition;

  // Tombol Cetak tidak pernah memicu pengesahan: cetak melalui PDF Vektor Presisi
  // (tanpa barcode bila belum SAH; dengan barcode bila pengesahan sudah berhasil; otomatis fallback aman ke cetak browser).
  printWithTemporaryQrOverlay({
    mode: isVerifiedSah ? 'qr' : 'manual',
    useVectorPdf: true,
    pageSheetEls: sheetEls,
    qrPlacement: smartDoc?.qrPlacement || null,
    docModel: model,
    qrDataUrl: isVerifiedSah ? verification.qrDataUrl : '',
    signerRole: effectiveRole,
    principalName: school.principalName || '',
    signerName: verification?.signerName || '',
    school,
    paperSize: printOpts.paperSize,
    orientation: printOpts.orientation,
    margins: printOpts.margins,
    fontFamily: printOpts.fontFamily,
    fontSize: printOpts.fontSize,
    lineHeight: printOpts.lineSpacing || printOpts.lineHeight,
    pageNumberPosition: resolvedPageNumPos,
    headerFooter: printOpts.headerFooter,
    watermark: printOpts.watermark,
    onAfterPrint: () => {
      if (typeof activeSmartPostPrintHandler === 'function') activeSmartPostPrintHandler();
    }
  });
}

/**
 * Membuka Pratinjau Cetak PDF Vektor 1:1 langsung di layar (Hal 1..N + Zoom + Cetak/Unduh).
 */
export function triggerSmartCanvasPrintPreview() {
  const smartDoc = store.getState().smartDocument;
  const verification = smartDoc?.verification || null;
  const isRevoked = verification?.verificationStatus === 'revoked';
  const isVerifiedSah = Boolean(verification?.isVerifiedSah && !isRevoked && verification?.qrDataUrl);
  const model = getActiveSmartDocModel();

  const stackEl = (activeSmartPagesRoot && activeSmartPagesRoot.isConnected)
    ? activeSmartPagesRoot
    : document.getElementById('smart-pages-stack');
  const sheetEls = stackEl ? Array.from(stackEl.querySelectorAll('.smart-paper-sheet')) : [];
  const school = store.getEffectiveSchoolForDocument(model);
  const printOpts = store.getLetterOptions();
  const dlMeta = extractDocumentMetadata({
    docModel: model,
    smartPages: smartDoc?.pages || [],
    schoolProfile: school
  });
  const pdfName = buildDocumentDownloadFilename({
    kind: verification?.outgoingId ? 'outgoing' : 'vault',
    sequenceNumber: verification?.sequenceNumber || 0,
    typeCode: dlMeta.typeCode,
    title: dlMeta.formattedTitle,
    perihal: dlMeta.perihal,
    recipientName: dlMeta.recipientName,
    tanggalSurat: dlMeta.tanggalSurat,
    unitId: school?.unitId,
    schoolProfile: school
  }).replace(/\.docx$/i, '.pdf');

  openVectorPdfPrintPreviewModal({
    docModel: model,
    mode: isVerifiedSah ? 'qr' : 'manual',
    qrDataUrl: isVerifiedSah ? verification.qrDataUrl : '',
    qrPlacement: smartDoc?.qrPlacement || null,
    pageSheetEls: sheetEls,
    signerRole: verification?.signerRole || 'kepala_sekolah',
    signerName: verification?.signerName || '',
    school,
    paperSize: printOpts.paperSize,
    orientation: printOpts.orientation,
    margins: printOpts.margins,
    fontFamily: printOpts.fontFamily,
    fontSize: printOpts.fontSize,
    lineHeight: printOpts.lineSpacing || printOpts.lineHeight,
    pageNumberPosition: printOpts.pageNumbering?.enabled ? (printOpts.pageNumbering.position || 'bottom-center') : printOpts.pageNumberPosition,
    headerFooter: printOpts.headerFooter,
    watermark: printOpts.watermark,
    filename: pdfName
  });
}

/**
 * Helper global Unduh .docx untuk Kanvas Word Pro dengan Pilihan Barcode QR vs Kosongan TTD Manual.
 */
export function triggerSmartCanvasDownloadWithChoice() {
  const smartDoc = store.getState().smartDocument;
  const verification = smartDoc?.verification || null;
  const isRevoked = verification?.verificationStatus === 'revoked';
  const isPendingAcc = verification?.verificationStatus === 'pending_acc' || verification?.accStatus === 'pending';
  const isRejectedAcc = verification?.verificationStatus === 'rejected';
  const isVerifiedSah = Boolean(verification?.isVerifiedSah && !isRevoked && verification?.qrDataUrl);
  const model = getActiveSmartDocModel();
  const titleText = model.letterData?.formData?.judulSurat || model.meta?.title || 'SURAT DINAS';
  const nomorText = model.letterData?.formData?.nomorSurat || verification?.nomorSurat || '-';

  const runSmartDownload = async (mode, overrideVerif = null) => {
    const v = overrideVerif || verification;
    const liveModel = getActiveSmartDocModel();
    const school = store.getEffectiveSchoolForDocument(liveModel);
    const signerInfo = v ? buildSignerSelectionInfo(school, v.signerRole) : null;
    const hasQrSlotInTable = liveModel.blocks.some(b =>
      b.type === 'table' && (b.rows || []).some(r =>
        (Array.isArray(r) ? r : r?.cells || []).some(c =>
          c?.qrSlot || (Array.isArray(c?.paragraphs) && c.paragraphs.some(p => p?.qrSlot))
        )
      )
    );

    if (mode === 'qr' && v?.qrDataUrl && !liveModel.blocks.some(b => b.type === 'letterSignature') && !hasQrSlotInTable) {
      liveModel.blocks.push({
        type: 'letterSignature',
        city: school.city || 'Garut',
        date: new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' }),
        title: signerInfo?.signerTitle || school.principalTitle || 'Kepala Sekolah',
        name: signerInfo?.signerName || school.principalName || 'Dian Nurhamdani, S.Pd.',
        nip: signerInfo?.signerNip ?? (school.principalNip || '-'),
        rank: signerInfo?.signerRank || ''
      });
    }

    const finalModel = applySignatureModeToDocModel(liveModel, {
      mode,
      qrDataUrl: mode === 'qr' ? (v?.qrDataUrl || '') : '',
      verificationUrl: mode === 'qr' ? (v?.verificationUrl || '') : '',
      signerRole: v?.signerRole || 'kepala_sekolah',
      signerInfo,
      school,
      syncSignerFields: false
    });

    showToast(`Menyusun berkas Word Pro .docx (${mode === 'qr' ? 'dengan Barcode QR' : 'kosongan TTD manual'})...`, 'info');
    try {
      const exportModel = await prepareDocModelForDocxExport(finalModel);
      const blob = await renderDocx(exportModel, 'blob');
      const dlMeta = extractDocumentMetadata({
        docModel: finalModel,
        smartPages: store.getState().smartDocument?.pages || [],
        schoolProfile: school
      });
      const fileName = buildDocumentDownloadFilename({
        kind: v?.outgoingId ? 'outgoing' : 'vault',
        sequenceNumber: v?.sequenceNumber || 0,
        typeCode: dlMeta.typeCode,
        title: dlMeta.formattedTitle,
        perihal: dlMeta.perihal,
        recipientName: dlMeta.recipientName,
        tanggalSurat: dlMeta.tanggalSurat,
        unitId: school?.unitId,
        schoolProfile: school
      });
      downloadFile(blob, fileName);
      showToast(`Berkas ${fileName} berhasil diunduh.`, 'success');
      if (typeof activeSmartPostPrintHandler === 'function') activeSmartPostPrintHandler();
    } catch (err) {
      showToast(`Gagal mengunduh: ${err.message}`, 'error');
    }
  };

  openPrintSignatureChoiceModal({
    actionType: 'docx',
    isVerifiedSah,
    isRevoked,
    isPendingAcc,
    isRejectedAcc,
    rejectedReason: verification?.rejectedReason || '',
    nomorSurat: nomorText,
    title: titleText,
    qrDataUrl: verification?.qrDataUrl || '',
    defaultSignerRole: verification?.signerRole || 'kepala_sekolah',
    signerLabel: verification?.roleLabel || verification?.signerTitle || 'Kepala Sekolah',
    signerName: verification?.signerName || '',
    school: store.getEffectiveSchoolForDocument(model),
    onChooseQr: () => runSmartDownload('qr'),
    onChooseManual: () => runSmartDownload('manual'),
    onAuthorizeAndQr: async (selectedRole) => {
      if (typeof activeSmartAuthorizeHandler !== 'function') return;
      const result = await activeSmartAuthorizeHandler(selectedRole, false);
      const roleInfo = buildSignerSelectionInfo(store.getEffectiveSchoolForDocument(model), selectedRole);
      await runSmartDownload('qr', {
        qrDataUrl: result.qrDataUrl,
        verificationUrl: result.payload?.verificationUrl,
        signerRole: selectedRole,
        roleLabel: roleInfo.roleLabel
      });
    },
    onRequestAcc: async (selectedRole) => {
      if (typeof activeSmartRequestAccHandler !== 'function') return;
      const res = await activeSmartRequestAccHandler(selectedRole, false);
      showToast(`⏳ Surat #${String(res.recorded.sequenceNumber).padStart(3, '0')} masuk Antrean ACC Kepala Sekolah!`, 'info');
    }
  });
}

// =========================================================================
// BAGIAN 3: RENDER UI KANVAS WORD PRO & LOGIKA MULTI-HALAMAN MS WORD
// =========================================================================

const PAPER_LABELS = {
  a4: 'A4 (21 x 29,7 cm)',
  f4: 'F4 / Folio (21,5 x 33 cm)',
  letter: 'Letter (21,6 x 27,9 cm)',
  legal: 'Legal (21,6 x 35,6 cm)'
};

export function createEmptySmartDocument() {
  return {
    pages: [{ id: `spage-${Date.now()}-1`, html: '<p><br></p>', isManualBreak: false }],
    meta: { title: 'Dokumen Baru', nomorSurat: '' },
    isBlankDraft: true
  };
}

export function renderSmartWordCanvas(container) {
  closeAllFixedRibbonPopovers();
  const state = store.getState();
  const school = state.schoolProfile;

  // Konsumsi pendingDocModel (misalnya dari Gudang Surat / Template SPPD) sebelum membaca paperSize
  let smartDoc = state.smartDocument;
  if (smartDoc?.pendingDocModel) {
    const pendingModel = smartDoc.pendingDocModel;
    const pendingSchool = smartDoc.schoolProfile
      || resolveDocumentSchoolProfile(pendingModel, school, state.kopGallery || []);
    const converted = docModelToSmartPages(pendingModel, pendingSchool);
    const pendingSetupPatch = {};
    if (pendingModel.pageSetup && typeof pendingModel.pageSetup === 'object') {
      Object.assign(pendingSetupPatch, pendingModel.pageSetup);
    }
    if (pendingModel.paperSize) pendingSetupPatch.paperSize = pendingModel.paperSize;
    if (pendingModel.orientation) pendingSetupPatch.orientation = pendingModel.orientation;
    if (pendingModel.customMargins) pendingSetupPatch.margins = pendingModel.customMargins;
    if (pendingModel.fontFamily) pendingSetupPatch.fontFamily = pendingModel.fontFamily;
    if (pendingModel.fontSize) pendingSetupPatch.fontSize = pendingModel.fontSize;
    if (pendingModel.lineSpacing) pendingSetupPatch.lineSpacing = pendingModel.lineSpacing;
    if (pendingModel.paragraphSpacing !== undefined) pendingSetupPatch.paragraphSpacing = pendingModel.paragraphSpacing;
    if (pendingModel.pageNumbering !== undefined) pendingSetupPatch.pageNumbering = pendingModel.pageNumbering;
    if (Object.keys(pendingSetupPatch).length > 0) {
      store.updateLetterOptions(pendingSetupPatch);
    }
    smartDoc = {
      pages: converted.pages,
      meta: converted.meta || smartDoc.meta || {},
      targetUnitId: pendingModel.targetUnitId || smartDoc.targetUnitId || pendingSchool.unitId,
      schoolProfile: pendingSchool,
      isBlankDraft: false,
      updatedAt: new Date().toISOString(),
      ...(smartDoc.verification ? { verification: smartDoc.verification } : {}),
      ...(pendingModel.qrPlacement || smartDoc.qrPlacement ? { qrPlacement: pendingModel.qrPlacement || smartDoc.qrPlacement } : {})
    };
    store.setState({ smartDocument: smartDoc }, false);
  } else if (!smartDoc || !Array.isArray(smartDoc.pages) || smartDoc.pages.length === 0) {
    smartDoc = createEmptySmartDocument();
    store.setState({ smartDocument: smartDoc }, false);
  }

  const opts = normalizePageSetupOptions(store.getLetterOptions());
  const paperSize = opts.paperSize || 'a4';
  const orientation = opts.orientation || 'portrait';
  const customMargins = opts.margins || { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 };
  const fontFamily = opts.fontFamily || 'Times New Roman';
  const fontSize = opts.fontSize || '12';
  const lineSpacing = opts.lineSpacing || '1.15';
  const paragraphSpacing = opts.paragraphSpacing || '6';
  const showKop = opts.showKop !== false;
  syncGlobalPrintPageStyle(opts);

  const panelPrefs = getPersistedPanelPrefs();
  const initialZoomPct = state.zoomUserAdjusted ? (state.zoomLevel || 100) : computeDefaultDesktopZoom();
  let currentZoom = Number((initialZoomPct / 100).toFixed(2));
  let navVisible = typeof window !== 'undefined' ? (window.innerWidth >= 1024 && !panelPrefs.navCollapsed) : true;
  let copilotVisible = typeof window !== 'undefined' ? (window.innerWidth >= 1120 || panelPrefs.copilotPinned) : true;
  let ribbonCollapsed = Boolean(panelPrefs.ribbonCollapsed);
  let activeRibbonTab = 'home';
  let activeNavTab = 'pages';
  let navSearchQuery = '';
  let spellcheckEnabled = true;
  let focusModeActive = false;
  let showFormattingMarks = false;
  let activePageIndex = 0;
  let lastSavedRange = null;
  const smartUndoStack = [];
  const smartRedoStack = [];

  const apiVault = state.apiVault || [];
  let selectedApiId = apiVault.find(a => a.isActive)?.id || apiVault[0]?.id || '';
  const kbStats = summarizeKnowledgeBaseStats(state.letterVault || []);

  const kopUrl = school.kopImage || DEFAULT_KOP_DATA_URL;
  const initDims = computePrintableDimsMm({ paperSize, orientation, margins: customMargins });
  const marginStyles = `
    --margin-top: ${customMargins.top}cm;
    --margin-bottom: ${customMargins.bottom}cm;
    --margin-left: ${customMargins.left}cm;
    --margin-right: ${customMargins.right}cm;
    --printable-h-mm: ${initDims.printableHeightMm}mm;
    --doc-font: '${fontFamily}', serif;
    --doc-font-size: ${fontSize}pt;
    --doc-line-height: ${lineSpacing};
    --doc-para-after: ${paragraphSpacing}pt;
  `;

  container.innerHTML = `
    <div class="word-workspace smart-word-workspace" id="smart-workspace-root">
      <!-- 1. CONTEXTUAL RIBBON TOOLBAR (COLLAPSIBLE & ENTERPRISE GROUPED) -->
      <div class="ws-ribbon-shell ${ribbonCollapsed ? 'is-collapsed' : ''} no-print" id="smart-ribbon-shell">
        <div class="ws-ribbon-tabbar">
          <div class="ws-ribbon-tabs" role="tablist" aria-label="Tab Ribbon Editor">
            <button type="button" role="tab" aria-selected="true" class="ws-ribbon-tab is-active" data-ribbon-tab="home">${uiIcon('doc', 14)}<span>Beranda</span></button>
            <button type="button" role="tab" aria-selected="false" class="ws-ribbon-tab" data-ribbon-tab="insert">${uiIcon('plus', 14)}<span>Sisipkan</span></button>
            <button type="button" role="tab" aria-selected="false" class="ws-ribbon-tab" data-ribbon-tab="layout">${uiIcon('ruler', 14)}<span>Tata Letak</span></button>
            <button type="button" role="tab" aria-selected="false" class="ws-ribbon-tab" data-ribbon-tab="document">${uiIcon('archive', 14)}<span>Dokumen</span></button>
          </div>

          <div class="ws-ribbon-right-tools">
            <div class="ws-unit-toggle" role="group" title="Pilih Sekolah / Kop / Kepala Sekolah untuk dokumen ini">
              <button type="button" class="doc-unit-switch-btn ${((smartDoc?.targetUnitId || school?.unitId) === 'smp') ? '' : 'is-active'}" data-smart-switch-unit="smk">SMK</button>
              <button type="button" class="doc-unit-switch-btn ${((smartDoc?.targetUnitId || school?.unitId) === 'smp') ? 'is-active' : ''}" data-smart-switch-unit="smp">SMP</button>
            </div>
            <button type="button" class="ws-ribbon-chip-btn is-primary-action" id="smart-btn-record-outgoing" title="Sahkan Dokumen dengan QR &amp; catat ke Surat Keluar">
              ${ICON_SEND_OUT} <span>Sahkan Dokumen</span>
            </button>
            <button type="button" class="ws-ribbon-chip-btn ${navVisible ? 'is-active' : ''}" id="smart-btn-toggle-nav" title="Tampilkan / Sembunyikan Panel Navigasi Halaman" aria-label="Toggle Panel Navigasi">
              ${ICON_PANEL_LEFT} <span>Navigasi</span>
            </button>
            <button type="button" class="ws-ribbon-chip-btn ${copilotVisible ? 'is-active' : ''}" id="smart-btn-toggle-copilot" title="Tampilkan / Sembunyikan Panel AI Copilot" aria-label="Toggle AI Copilot">
              ${ICON_SPARKLE} <span>AI Copilot</span>
            </button>
            <button type="button" class="ws-icon-btn-sm" id="smart-btn-open-about" title="Panduan Sistem, Shortcut Keyboard (F1), &amp; Solusi Kendala" aria-label="Buka Halaman About dan Panduan">
              ${ICON_OPEN_BOOK}
            </button>
            <button type="button" class="ws-icon-btn-sm" id="smart-btn-collapse-ribbon" title="${ribbonCollapsed ? 'Perluas Ribbon Toolbar' : 'Sembunyikan Ribbon Toolbar'}" aria-label="Collapse Ribbon">
              ${ribbonCollapsed ? ICON_CHEVRON_DOWN : ICON_CHEVRON_UP}
            </button>
          </div>
        </div>

        <div class="word-ribbon ws-ribbon-body no-print">
          <!-- TAB 1: BERANDA (CLIPBOARD | FONT | PARAGRAF | GAYA | SISIPKAN CEPAT) -->
          <div class="ws-ribbon-panel is-active" data-ribbon-panel="home">
            <!-- Clipboard -->
            <div class="ribbon-group">
              <div class="ribbon-hybrid-row">
                <button type="button" class="ribbon-tile" id="smart-btn-paste" title="Tempel dari Clipboard (Ctrl+V)" aria-label="Tempel">
                  ${ICON_PASTE}
                  <span>Tempel</span>
                </button>
                <div class="ribbon-rows-wrapper">
                  <div class="ribbon-row">
                    <button type="button" class="ribbon-btn-icon" id="smart-btn-cut" data-cmd="cut" title="Potong (Ctrl+X)" aria-label="Potong">${ICON_SCISSORS}</button>
                    <button type="button" class="ribbon-btn-icon" id="smart-btn-copy" data-cmd="copy" title="Salin (Ctrl+C)" aria-label="Salin">${ICON_COPY_DOC}</button>
                  </div>
                  <div class="ribbon-row">
                    <button type="button" class="ribbon-btn-icon" id="smart-btn-format-painter" title="Format Painter: salin format teks terpilih ke teks tujuan" aria-label="Format Painter">${ICON_PAINTBRUSH}</button>
                    <button type="button" class="ribbon-btn-icon" id="smart-btn-clear-fmt" title="Bersihkan Pemformatan Teks" aria-label="Bersihkan Format">${ICON_ERASER}</button>
                  </div>
                </div>
              </div>
              <div class="ribbon-label">Clipboard</div>
            </div>

            <!-- Font -->
            <div class="ribbon-group">
              <div class="ribbon-rows-wrapper">
                <div class="ribbon-row">
                  <select class="ribbon-select" id="smart-font-family" title="Jenis Huruf Dokumen" aria-label="Jenis Huruf" style="width: 132px;">
                    ${SUPPORTED_FONT_FAMILIES.map(f =>
                      `<option value="${f}" ${fontFamily === f ? 'selected' : ''}>${f}</option>`
                    ).join('')}
                  </select>
                  <select class="ribbon-select" id="smart-font-size" title="Ukuran Huruf (pt)" aria-label="Ukuran Huruf" style="width: 52px;">
                    ${['8', '9', '10', '11', '12', '13', '14', '16', '18', '20', '22', '24', '28'].map(sz =>
                      `<option value="${sz}" ${String(fontSize) === sz ? 'selected' : ''}>${sz}</option>`
                    ).join('')}
                  </select>
                  <button type="button" class="ribbon-btn-icon" id="smart-btn-font-up" title="Perbesar Huruf" aria-label="Perbesar Huruf"><strong>A<sup>+</sup></strong></button>
                  <button type="button" class="ribbon-btn-icon" id="smart-btn-font-down" title="Perkecil Huruf" aria-label="Perkecil Huruf"><strong>A<sup>−</sup></strong></button>
                  <button type="button" class="ribbon-btn-icon" id="smart-btn-change-case" title="Ubah Kapitalisasi (UPPER / lower / Title)" aria-label="Ubah Kapitalisasi">${ICON_CASE}</button>
                </div>
                <div class="ribbon-row">
                  <button type="button" class="ribbon-btn-icon" data-cmd="bold" title="Tebal (Ctrl+B)" aria-label="Tebal"><b>B</b></button>
                  <button type="button" class="ribbon-btn-icon" data-cmd="italic" title="Miring (Ctrl+I)" aria-label="Miring"><i>I</i></button>
                  <button type="button" class="ribbon-btn-icon" data-cmd="underline" title="Garis Bawah (Ctrl+U)" aria-label="Garis Bawah"><u>U</u></button>
                  <button type="button" class="ribbon-btn-icon" data-cmd="strikeThrough" title="Coret Teks (Strikethrough)" aria-label="Coret"><s>S</s></button>
                  <button type="button" class="ribbon-btn-icon" data-cmd="subscript" title="Subskrip (x₂)" aria-label="Subskrip">x<sub>2</sub></button>
                  <button type="button" class="ribbon-btn-icon" data-cmd="superscript" title="Superskrip (x²)" aria-label="Superskrip">x<sup>2</sup></button>
                  <div class="ribbon-divider"></div>
                  <label class="ribbon-btn-icon ribbon-btn-color-wrap" title="Warna Sorotan Stabilo" aria-label="Warna Sorotan">
                    <span style="background:#fef08a; padding: 0 4px; border-radius:3px; font-weight:700; font-size:11px;">ab</span>
                    <input type="color" id="smart-highlight-color" class="ribbon-color-picker-input" value="#fef08a">
                  </label>
                  <label class="ribbon-btn-icon ribbon-btn-color-wrap" title="Warna Teks" aria-label="Warna Teks">
                    <span style="border-bottom: 2.5px solid #dc2626; font-weight:700; font-size:12px;">A</span>
                    <input type="color" id="smart-text-color" class="ribbon-color-picker-input" value="#dc2626">
                  </label>
                </div>
              </div>
              <div class="ribbon-label">Font</div>
            </div>

            <!-- Paragraf -->
            <div class="ribbon-group">
              <div class="ribbon-rows-wrapper">
                <div class="ribbon-row">
                  <button type="button" class="ribbon-btn-icon" data-cmd="insertUnorderedList" title="Daftar Poin (Bullet)" aria-label="Bullet List">${ICON_LIST_BULLET}</button>
                  <button type="button" class="ribbon-btn-icon" data-cmd="insertOrderedList" title="Daftar Bernomor (1, 2, 3)" aria-label="Numbered List">${ICON_LIST_NUMBER}</button>
                  <select class="ribbon-select" id="smart-list-style-select" title="Jenis Penomoran Daftar" aria-label="Jenis Penomoran" style="width: 72px;">
                    <option value="">Nomor...</option>
                    <option value="decimal">1, 2, 3</option>
                    <option value="lower-alpha">a, b, c</option>
                    <option value="upper-alpha">A, B, C</option>
                    <option value="lower-roman">i, ii, iii</option>
                    <option value="upper-roman">I, II, III</option>
                    <option value="bullet">Bullet</option>
                  </select>
                  <button type="button" class="ribbon-btn-icon" data-cmd="outdent" title="Kurangi Indentasi" aria-label="Decrease Indent">${ICON_OUTDENT}</button>
                  <button type="button" class="ribbon-btn-icon" data-cmd="indent" title="Tambah Indentasi" aria-label="Increase Indent">${ICON_INDENT}</button>
                  <select class="ribbon-select" id="smart-line-spacing" title="Spasi Baris" aria-label="Spasi Baris" style="width: 54px;">
                    <option value="1.0" ${String(lineSpacing) === '1.0' ? 'selected' : ''}>1,0</option>
                    <option value="1.15" ${String(lineSpacing) === '1.15' ? 'selected' : ''}>1,15</option>
                    <option value="1.5" ${String(lineSpacing) === '1.5' ? 'selected' : ''}>1,5</option>
                    <option value="2.0" ${String(lineSpacing) === '2.0' ? 'selected' : ''}>2,0</option>
                  </select>
                </div>
                <div class="ribbon-row">
                  <button type="button" class="ribbon-btn-icon" data-cmd="justifyLeft" title="Rata Kiri (Ctrl+L)" aria-label="Rata Kiri">${ICON_ALIGN_LEFT}</button>
                  <button type="button" class="ribbon-btn-icon" data-cmd="justifyCenter" title="Rata Tengah (Ctrl+E)" aria-label="Rata Tengah">${ICON_ALIGN_CENTER}</button>
                  <button type="button" class="ribbon-btn-icon" data-cmd="justifyRight" title="Rata Kanan (Ctrl+R)" aria-label="Rata Kanan">${ICON_ALIGN_RIGHT}</button>
                  <button type="button" class="ribbon-btn-icon" data-cmd="justifyFull" title="Rata Kiri-Kanan (Ctrl+J)" aria-label="Rata Kiri-Kanan">${ICON_ALIGN_JUSTIFY}</button>
                  <div class="ribbon-divider"></div>
                  <div class="smart-popover-wrap">
                    <button type="button" class="ribbon-btn-icon" id="smart-btn-para-format" title="Inden &amp; Spasi Paragraf" aria-label="Spasi Paragraf">${ICON_LINE_SPACING}</button>
                    <div class="smart-popover-menu hidden" id="smart-para-format-popover" style="min-width: 245px;">
                      <div style="font-size:11px;font-weight:700;color:#1e293b;padding:2px 6px;">Inden Baris Pertama (Paragraf Aktif)</div>
                      <button class="smart-popover-item" data-first-indent="0">Tanpa Inden (Rata) <span>0 cm</span></button>
                      <button class="smart-popover-item" data-first-indent="1">Inden Baris Pertama <span>1,0 cm</span></button>
                      <button class="smart-popover-item" data-first-indent="1.25">Inden Standar Word <span>1,25 cm</span></button>
                      <hr style="border:none;border-top:1px solid #e2e8f0;margin:4px 0;">
                      <div style="font-size:11px;font-weight:700;color:#1e293b;padding:2px 6px;">Inden Kiri Paragraf Aktif</div>
                      <button class="smart-popover-item" data-left-indent="0">Reset Inden Kiri <span>0 cm</span></button>
                      <button class="smart-popover-item" data-left-indent="0.75">Geser Masuk Kiri <span>0,75 cm</span></button>
                      <button class="smart-popover-item" data-left-indent="1.5">Geser Masuk Kiri <span>1,5 cm</span></button>
                      <hr style="border:none;border-top:1px solid #e2e8f0;margin:4px 0;">
                      <div style="font-size:11px;font-weight:700;color:#1e293b;padding:2px 6px;">Jarak Antar Paragraf (Global)</div>
                      <button class="smart-popover-item" data-para-spacing="0">Rapat (Tanpa Jarak) <span>0 pt</span></button>
                      <button class="smart-popover-item" data-para-spacing="6">Standar Word <span>6 pt</span></button>
                      <button class="smart-popover-item" data-para-spacing="10">Lega (After 10 pt) <span>10 pt</span></button>
                    </div>
                  </div>
                  <button type="button" class="ribbon-btn-icon" id="smart-btn-para-borders" title="Bingkai / Garis Tepi Paragraf" aria-label="Bingkai Paragraf">${ICON_BORDERS}</button>
                  <button type="button" class="ribbon-btn-icon" id="smart-btn-shading" title="Latar Paragraf Lembut" aria-label="Latar Paragraf">${ICON_SHADING}</button>
                  <button type="button" class="ribbon-btn-icon" id="smart-btn-pilcrow" title="Tampilkan / Sembunyikan Tanda Paragraf" aria-label="Tanda Paragraf">${ICON_PILCROW}</button>
                </div>
              </div>
              <div class="ribbon-label">Paragraf</div>
            </div>

            <!-- Gaya (Styles Gallery — persis referensi) -->
            <div class="ribbon-group">
              <div class="ws-style-gallery" role="group" aria-label="Gaya Paragraf">
                <button type="button" class="ws-style-card is-active" data-style-val="p" title="Paragraf Normal">
                  <span class="ws-style-sample">AaBbCc</span>
                  <span class="ws-style-name">Normal</span>
                </button>
                <button type="button" class="ws-style-card" data-style-val="h1" title="Judul Utama (Heading 1)">
                  <span class="ws-style-sample">AaBbCc</span>
                  <span class="ws-style-name">Judul 1</span>
                </button>
                <button type="button" class="ws-style-card" data-style-val="h2" title="Subjudul (Heading 2)">
                  <span class="ws-style-sample">AaBbCc</span>
                  <span class="ws-style-name">Judul 2</span>
                </button>
                <button type="button" class="ws-style-card" data-style-val="h3" title="Sub-bagian (Heading 3)">
                  <span class="ws-style-sample">AaBbCc</span>
                  <span class="ws-style-name">Subjudul</span>
                </button>
              </div>
              <select class="hidden" id="smart-block-style" aria-hidden="true" tabindex="-1">
                <option value="p">Normal</option>
                <option value="h1">Judul 1</option>
                <option value="h2">Judul 2</option>
                <option value="h3">Subjudul</option>
              </select>
              <div class="ribbon-label">Gaya</div>
            </div>

            <!-- Sisipkan Cepat (Quick Insert persis sisi kanan Beranda di referensi) -->
            <div class="ribbon-group">
              <div class="ribbon-hybrid-row">
                <button type="button" class="ribbon-tile" data-proxy-click="#smart-btn-insert-table" title="Sisipkan Tabel Grid / SPPD / Data">
                  ${ICON_TABLE}
                  <span>Tabel</span>
                </button>
                <button type="button" class="ribbon-tile" data-proxy-click="#smart-btn-insert-image" title="Sisipkan Gambar / Foto / Screenshot">
                  ${ICON_IMAGE}
                  <span>Gambar</span>
                </button>
                <button type="button" class="ribbon-tile" data-proxy-click="#smart-btn-insert-callout" title="Sisipkan Kotak Bentuk / Catatan">
                  ${ICON_SHAPES}
                  <span>Bentuk</span>
                </button>
                <button type="button" class="ribbon-tile" data-proxy-click="#smart-btn-insert-link" title="Sisipkan Tautan Hyperlink">
                  ${ICON_LINK}
                  <span>Tautan</span>
                </button>
                <button type="button" class="ribbon-tile" data-proxy-click="#smart-btn-save-vault" title="Simpan ke Gudang Surat (Ctrl+S)">
                  ${ICON_SAVE}
                  <span>Simpan</span>
                </button>
              </div>
              <div class="ribbon-label">Sisipkan</div>
            </div>
          </div>

          <!-- TAB 2: SISIPKAN (LENGKAP) -->
          <div class="ws-ribbon-panel" data-ribbon-panel="insert">
            <div class="ribbon-group">
              <div class="ribbon-hybrid-row">
                <button type="button" class="ribbon-tile" id="smart-btn-insert-table" title="Sisipkan Tabel Grid / SPPD / Data">${ICON_TABLE}<span>Tabel</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-insert-rincian" title="Sisipkan Tabel Rincian Identitas Tanpa Garis (Nama : ...)">${ICON_LIST_NUMBER}<span>Rincian</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-insert-2col" title="Sisipkan Tata Letak 2 Kolom Tanpa Garis">${ICON_COLUMNS}<span>2 Kolom</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-insert-image" title="Sisipkan Gambar / Foto (atau Ctrl+V)">${ICON_IMAGE}<span>Gambar</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-insert-callout" title="Sisipkan Kotak Catatan / Bentuk">${ICON_SHAPES}<span>Bentuk</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-insert-link" title="Sisipkan Tautan Hyperlink">${ICON_LINK}<span>Tautan</span></button>
              </div>
              <div class="ribbon-label">Ilustrasi &amp; Tabel</div>
            </div>

            <div class="ribbon-group">
              <div class="ribbon-hybrid-row">
                <button type="button" class="ribbon-tile" id="smart-btn-insert-divider" title="Sisipkan Garis Pembatas Horizontal">${ICON_MINUS}<span>Garis</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-add-page" title="Sisipkan Pindah Halaman (Ctrl+Enter)">${ICON_PAGE_BREAK}<span>Page Break</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-insert-header-footer" title="Atur Header, Footer &amp; Nomor Halaman">${ICON_HEADER_FOOTER}<span>Header/Footer</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-insert-pagenum" title="Atur Penomoran Halaman Otomatis">${ICON_HASH}<span>No. Halaman</span></button>
              </div>
              <div class="ribbon-label">Halaman</div>
            </div>

            <div class="ribbon-group">
              <div class="ribbon-hybrid-row">
                <button type="button" class="ribbon-tile" id="smart-btn-kop-gallery" title="Pilih / Kelola Kop Surat Resmi">${ICON_GALLERY}<span>Kop Surat</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-quick-upload-kop" title="Unggah Berkas Gambar Kop Baru (PNG/JPG/SVG)">${ICON_UPLOAD}<span>Unggah Kop</span></button>
                <button type="button" class="ribbon-tile ${showKop ? 'active' : ''}" id="smart-btn-toggle-kop" title="Tampilkan / Sembunyikan Kop Surat">${showKop ? ICON_EYE : ICON_EYE_OFF}<span>Tampil Kop</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-insert-sig" title="Sisipkan Blok Tanda Tangan Resmi">${ICON_PENCIL_NOTE}<span>Blok TTD</span></button>
                <button type="button" class="ribbon-tile hidden" id="smart-btn-toggle-qr-canvas" title="Tampilkan / Sembunyikan Barcode QR di Kanvas">${ICON_QR}<span data-qr-btn-label="1">QR Code</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-template-sppd" title="Terapkan Template Resmi 3 Halaman: Surat Tugas + SPPD + Keterangan">${ICON_TARGET}<span>ST + SPPD</span></button>
              </div>
              <div class="ribbon-label">Persuratan Dinas</div>
            </div>
          </div>

          <!-- TAB 3: TATA LETAK (PAGE LAYOUT) -->
          <div class="ws-ribbon-panel" data-ribbon-panel="layout">
            <div class="ribbon-group">
              <div class="ribbon-rows-wrapper">
                <div class="ribbon-row">
                  <select class="ribbon-select" id="smart-paper-select" title="Ukuran Kertas" aria-label="Ukuran Kertas">
                    <option value="a4" ${paperSize === 'a4' ? 'selected' : ''}>A4 (21 x 29,7 cm)</option>
                    <option value="f4" ${paperSize === 'f4' ? 'selected' : ''}>F4 / Folio (21,5 x 33 cm)</option>
                    <option value="letter" ${paperSize === 'letter' ? 'selected' : ''}>Letter</option>
                    <option value="legal" ${paperSize === 'legal' ? 'selected' : ''}>Legal</option>
                  </select>
                  <div class="ribbon-select-icon-wrap" title="Orientasi Kertas">
                    ${ICON_PORTRAIT}
                    <select class="ribbon-select" id="smart-orientation-select" aria-label="Orientasi Kertas">
                      <option value="portrait" ${orientation === 'portrait' ? 'selected' : ''}>Potret</option>
                      <option value="landscape" ${orientation === 'landscape' ? 'selected' : ''}>Lanskap</option>
                    </select>
                  </div>
                </div>
                <div class="ribbon-row">
                  <div class="smart-popover-wrap">
                    <button type="button" class="ribbon-btn-compact" id="smart-btn-margin-menu" title="Pilih Preset atau Atur Margin Kertas">
                      ${ICON_RULER} <span>Margin</span>
                    </button>
                    <div class="smart-popover-menu hidden" id="smart-margin-popover" style="width: 280px; padding: 10px;">
                      <div style="font-size:11.5px;font-weight:700;color:#111827;padding:2px 4px 6px;">Pengaturan Margin Kertas</div>
                      <button type="button" class="smart-popover-item" data-margin="2,2,2,2.5">Standar Dinas <span>2 / 2,5 cm</span></button>
                      <button type="button" class="smart-popover-item" data-margin="2.54,2.54,2.54,2.54">Normal Word <span>2,54 cm</span></button>
                      <button type="button" class="smart-popover-item" data-margin="1.27,1.27,1.27,1.27">Sempit (Narrow) <span>1,27 cm</span></button>
                      <button type="button" class="smart-popover-item" data-margin="3,3,3,3">Lebar (Wide) <span>3,0 cm</span></button>
                      <hr style="border:none;border-top:1px solid #DDE2E8;margin:7px 0;">
                      <div style="font-size:11px;font-weight:600;color:#475569;padding:0 2px;">Margin Kustom (cm)</div>
                      <div class="smart-margin-custom-grid">
                        <label class="smart-margin-custom-field">Kiri<input type="number" step="0.1" min="0.5" max="8" id="smart-m-left" value="${customMargins.left}"></label>
                        <label class="smart-margin-custom-field">Kanan<input type="number" step="0.1" min="0.5" max="8" id="smart-m-right" value="${customMargins.right}"></label>
                        <label class="smart-margin-custom-field">Atas<input type="number" step="0.1" min="0.5" max="8" id="smart-m-top" value="${customMargins.top}"></label>
                        <label class="smart-margin-custom-field">Bawah<input type="number" step="0.1" min="0.5" max="8" id="smart-m-bottom" value="${customMargins.bottom}"></label>
                      </div>
                      <button type="button" id="smart-btn-apply-custom-margin" class="btn btn-sm btn-primary" style="margin-top:8px;width:100%;">Terapkan Margin</button>
                    </div>
                  </div>
                  <button type="button" class="ribbon-btn-compact" id="smart-btn-format-modal" title="Pengaturan Lengkap Kertas, Margin, Tipografi &amp; Nomor Halaman">
                    ${ICON_SETTINGS} <span>Page Setup</span>
                  </button>
                </div>
              </div>
              <div class="ribbon-label">Penataan Halaman</div>
            </div>

            <div class="ribbon-group">
              <div class="ribbon-rows-wrapper">
                <div class="ribbon-row">
                  <span style="display:inline-flex;align-items:center;gap:4px;font-size:11.5px;color:#475569;">${ICON_PALETTE} Latar Pratinjau:</span>
                  <select class="ribbon-select" id="smart-page-bg-select" title="Warna latar pratinjau layar (hasil cetak tetap putih bersih)">
                    <option value="#FFFFFF">Putih Bersih</option>
                    <option value="#FFFDF7">Krem Nyaman Baca</option>
                    <option value="#F8FAFC">Abu Sangat Lembut</option>
                  </select>
                </div>
              </div>
              <div class="ribbon-label">Latar Halaman</div>
            </div>
          </div>

          <!-- TAB 4: DOKUMEN (SIMPAN | EKSPOR | INTEGRASI) -->
          <div class="ws-ribbon-panel" data-ribbon-panel="document">
            <div class="ribbon-group">
              <div class="ribbon-hybrid-row">
                <button type="button" class="ribbon-tile is-primary-tile" id="smart-btn-save-vault" title="Simpan perubahan ke Gudang Surat (Ctrl+S)">${ICON_SAVE}<span>Simpan</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-save-as-vault" title="Save As dokumen baru di Gudang Surat (Ctrl+Shift+S)">${ICON_COPY_DOC}<span>Save As</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-version-history" title="Riwayat Versi Dokumen">${ICON_HISTORY}<span>Riwayat</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-find-replace" title="Cari &amp; Ganti Teks (Ctrl+F / Ctrl+H)">${ICON_SEARCH}<span>Cari</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-undo" title="Urungkan (Ctrl+Z)" aria-label="Urungkan">${ICON_UNDO}<span>Undo</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-redo" title="Ulangi (Ctrl+Y)" aria-label="Ulangi">${ICON_REDO}<span>Redo</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-refresh" title="Reset Kertas ke Lembar Baru" aria-label="Reset Kertas">${ICON_REFRESH}<span>Reset</span></button>
              </div>
              <div class="ribbon-label">Berkas &amp; Riwayat</div>
            </div>

            <div class="ribbon-group">
              <div class="ribbon-hybrid-row">
                <button type="button" class="ribbon-tile" id="smart-btn-import-docx" title="Impor Berkas Word (.docx)">${ICON_DOC_UPLOAD}<span>Impor</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-export-docx" title="Ekspor / Unduh Berkas Word (.docx)">${ICON_DOWNLOAD}<span>DOCX</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-export-pdf" title="Ekspor / Unduh Berkas PDF">${ICON_PDF}<span>PDF</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-preview-print" title="Pratinjau Cetak PDF Vektor 1:1 (Cek Hal 1..N Sebelum Print)">${ICON_EYE}<span>Pratinjau</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-print-doc" title="Cetak Dokumen (Ctrl+P)">${ICON_PRINTER}<span>Cetak</span></button>
              </div>
              <div class="ribbon-label">Impor &amp; Ekspor</div>
            </div>

            <div class="ribbon-group">
              <div class="ribbon-hybrid-row">
                <button type="button" class="ribbon-tile" id="smart-btn-to-mail-merge" title="Gunakan dokumen ini sebagai template Mail Merge massal">${ICON_SPREADSHEET}<span>Mail Merge</span></button>
                <button type="button" class="ribbon-tile" id="smart-btn-simdik-picker" title="Cari &amp; isi otomatis data live Siswa / Guru dari database SIMDIK">${ICON_GRADUATION}<span>SIMDIK</span></button>
              </div>
              <div class="ribbon-label">Integrasi</div>
            </div>
          </div>

          <input type="file" id="smart-docx-upload-input" accept=".docx" style="display:none" />
          <input type="file" id="smart-kop-upload-input" accept="image/png,image/jpeg,image/webp,image/svg+xml" style="display:none" />
          <input type="file" id="smart-body-img-input" accept="image/*" multiple style="display:none" />
        </div>
      </div>

      <!-- CONTEXT BAR ALAT TABEL WORD PENUH (MUNCUL OTOMATIS SAAT KURSOR DI DALAM TABEL) -->
      ${buildAdvancedTableContextBarHtml('sm')}

      <!-- 2. STAGE UTAMA 3-PANEL: NAVIGASI (KIRI) | KANVAS KERTAS (TENGAH) | AI COPILOT (KANAN) -->
      <div class="word-main-stage">
        <!-- Reopen Rail saat Navigasi Kiri ditutup -->
        <div class="ws-nav-reopen-rail ${navVisible ? 'hidden' : ''} no-print" id="smart-nav-reopen-rail">
          <button type="button" class="ws-icon-btn-sm" id="smart-nav-reopen-btn" title="Buka Panel Navigasi Dokumen" aria-label="Buka Navigasi">
            ${ICON_PANEL_LEFT}
          </button>
        </div>

        <!-- Document Navigation Panel (Kiri, Resizable & Collapsible) -->
        <aside class="ws-nav-panel ${navVisible ? '' : 'hidden'} no-print" id="smart-nav-panel" style="width:${panelPrefs.navWidth}px; flex-basis:${panelPrefs.navWidth}px;" aria-label="Navigasi Dokumen">
          <div class="ws-nav-header">
            <span class="ws-nav-title">${uiIcon('grid', 15)}<span>Navigasi</span></span>
            <button type="button" class="ws-icon-btn-sm" id="smart-nav-close" title="Sembunyikan Panel Navigasi" aria-label="Tutup Navigasi">
              ${uiIcon('x', 14)}
            </button>
          </div>
          <div class="ws-nav-tabs" role="tablist">
            <button type="button" role="tab" aria-selected="true" class="ws-nav-tab is-active" data-nav-tab="pages">${ICON_DOC}<span>Halaman</span></button>
            <button type="button" role="tab" aria-selected="false" class="ws-nav-tab" data-nav-tab="outline">${uiIcon('list', 14)}<span>Struktur</span></button>
          </div>
          <div class="ws-nav-search-wrap">
            <div class="ws-nav-search-box">
              ${ICON_SEARCH}
              <input type="search" id="smart-nav-search-input" class="ws-nav-search-input" placeholder="Cari isi dokumen..." aria-label="Cari di dokumen">
            </div>
          </div>
          <div class="ws-nav-body" id="smart-nav-body"></div>
          <div class="ws-nav-footer">
            <button type="button" class="ws-nav-foot-btn" id="smart-nav-add-page" title="Tambah Halaman Baru (Ctrl+Enter)" aria-label="Tambah Halaman">${ICON_PLUS}</button>
            <button type="button" class="ws-nav-foot-btn" id="smart-nav-dup-page" title="Duplikat Halaman Aktif" aria-label="Duplikat Halaman">${ICON_COPY_DOC}</button>
            <button type="button" class="ws-nav-foot-btn is-danger" id="smart-nav-del-page" title="Hapus Halaman Aktif" aria-label="Hapus Halaman">${ICON_TRASH}</button>
          </div>
        </aside>
        <div class="ws-resize-handle ${navVisible ? '' : 'hidden'} no-print" id="smart-nav-resizer" title="Seret untuk mengubah lebar panel Navigasi"></div>

        <!-- Kanvas Tengah (Independent Scroll) -->
        <div class="word-main-left">
          <div class="word-desk" id="smart-word-desk">
            <div class="ws-canvas-ruler-stage">

              <!-- BANNER FEEDBACK REVISI KEPALA SEKOLAH (AKTIF BILA DIBUKA DARI ANTREAN ACC DITOLAK) -->
              <div id="smart-kepsek-revision-banner" class="smart-kepsek-rev-banner hidden no-print" style="max-width: 820px; width: 100%; margin-bottom: 10px;"></div>

              <!-- BANNER BERKAS IMPOR .DOCX + SAKLAR ASLI WORD & AI POLISH (PORT DARI HALAMAN KERJA) -->
              <div id="smart-imported-docx-banner" class="hidden no-print" style="max-width: 820px; width: 100%; margin-bottom: 10px; background: #FFFFFF; border: 1px solid #DDE2E8; border-left: 4px solid #2563EB; border-radius: 8px; padding: 8px 12px; display: flex; justify-content: space-between; align-items: center; gap: 10px; flex-wrap: wrap; box-sizing: border-box;">
                <div style="display: flex; align-items: center; gap: 8px;">
                  ${ICON_DOC}
                  <div>
                    <div style="font-size: 12px; font-weight: 700; color: #0f172a;">
                      Berkas Word Impor: <span id="smart-imported-docx-name" style="color: #1d4ed8;">dokumen.docx</span>
                    </div>
                    <div style="font-size: 11px; color: #475569; margin-top: 1px;">
                      Bisa langsung diedit di Word Pro, dibandingkan dengan tampilan Word asli, atau dirapikan AI.
                    </div>
                  </div>
                </div>
                <div style="display: flex; gap: 6px; align-items: center; flex-wrap: wrap;">
                  <button type="button" id="smart-docx-ai-polish" class="btn btn-sm btn-secondary ribbon-btn-compact" title="Rapikan struktur &amp; ejaan berkas impor dengan AI">${ICON_WAND} <span>Rapihkan AI</span></button>
                  <div class="btn-group" style="display: inline-flex; border: 1px solid #DDE2E8; border-radius: 6px; overflow: hidden; background: #fff;">
                    <button type="button" id="smart-docx-mode-canvas" class="btn btn-sm btn-primary" style="font-size: 11px; border: none; padding: 3px 9px; cursor: pointer;">Editor Word Pro</button>
                    <button type="button" id="smart-docx-mode-native" class="btn btn-sm btn-secondary" style="font-size: 11px; border: none; padding: 3px 9px; cursor: pointer;">Asli Word</button>
                  </div>
                  <button type="button" id="smart-docx-save-vault" class="btn btn-sm btn-secondary ribbon-btn-compact" title="Simpan ke Gudang Surat">${ICON_SAVE} <span>Simpan</span></button>
                  <button type="button" id="smart-docx-outgoing" class="btn btn-sm btn-primary ribbon-btn-compact" title="Sahkan QR &amp; catat ke Surat Keluar">${ICON_SEND_OUT} <span>Surat Keluar</span></button>
                  <button type="button" id="smart-docx-close" class="btn btn-sm btn-secondary ribbon-btn-compact" title="Tutup banner impor">Tutup</button>
                </div>
              </div>

              <!-- BANNER KONFIRMASI PASCA-CETAK / UNDUH (CATAT KE SURAT KELUAR) -->
              <div id="smart-post-print-bar" class="hidden no-print" style="max-width: 820px; width: 100%; margin-bottom: 10px; background: #F0FDF4; border: 1px solid #BBF7D0; border-radius: 8px; padding: 8px 12px; display: flex; justify-content: space-between; align-items: center; gap: 10px; flex-wrap: wrap; box-sizing: border-box;">
                <div style="font-size: 12px; color: #166534;">
                  <strong>Dokumen siap dicetak / diunduh.</strong> Jika surat ini sudah final, catat ke <b>Surat Keluar</b> agar nomor tersusun &amp; arsip terkunci.
                </div>
                <div style="display: flex; gap: 6px; flex-shrink: 0;">
                  <button type="button" id="smart-post-print-record" class="btn btn-sm btn-success">Simpan ke Surat Keluar</button>
                  <button type="button" id="smart-post-print-close" class="btn btn-sm btn-secondary">Tutup</button>
                </div>
              </div>

              <!-- BAR CARI & GANTI CEPAT (CTRL+F / CTRL+H) -->
              <div id="smart-find-replace-bar" class="smart-find-replace-bar hidden no-print" style="max-width: 820px; width: 100%; margin-bottom: 10px;">
                <div class="smart-fr-row">
                  <div class="smart-fr-inputs">
                    <input type="text" id="smart-find-input" class="smart-fr-input" placeholder="Cari kata / tanggal / nama..." autocomplete="off" />
                    <input type="text" id="smart-replace-input" class="smart-fr-input" placeholder="Ganti dengan..." autocomplete="off" />
                    <label class="smart-fr-case-label" title="Cocokkan huruf besar/kecil (Case Sensitive)">
                      <input type="checkbox" id="smart-find-case" />
                      <span>Aa</span>
                    </label>
                  </div>
                  <div class="smart-fr-controls">
                    <span id="smart-find-count" class="smart-fr-count">0/0</span>
                    <button type="button" class="smart-tbl-btn" id="smart-find-prev" title="Hasil Sebelumnya (Shift+Enter)">▲</button>
                    <button type="button" class="smart-tbl-btn" id="smart-find-next" title="Hasil Berikutnya (Enter)">▼</button>
                    <button type="button" class="smart-tbl-btn" id="smart-replace-one" title="Ganti yang sedang disorot">Ganti</button>
                    <button type="button" class="smart-tbl-btn smart-tbl-btn-primary" id="smart-replace-all" title="Ganti semua kecocokan di semua halaman">Ganti Semua</button>
                    <button type="button" class="smart-tbl-btn" id="smart-find-close" title="Tutup Cari &amp; Ganti (Esc)">✕</button>
                  </div>
                </div>
              </div>

              <!-- PANEL COMPARE / URUNGKAN REVISI AI TERAKHIR -->
              <div id="smart-ai-compare-bar" class="smart-ai-compare-bar hidden no-print" style="max-width: 820px; width: 100%; margin-bottom: 10px;">
                <div class="smart-cmp-info">
                  <span id="smart-cmp-summary">Revisi AI diterapkan (tata letak &amp; tabel aman).</span>
                </div>
                <div class="smart-cmp-actions">
                  <button type="button" class="smart-tbl-btn smart-tbl-btn-primary" id="smart-btn-open-compare">Bandingkan Perubahan</button>
                  <button type="button" class="smart-tbl-btn smart-tbl-btn-danger" id="smart-btn-rollback-ai">Urungkan Revisi AI</button>
                  <button type="button" class="smart-tbl-btn" id="smart-btn-dismiss-compare" title="Tutup bar perbandingan">Tutup</button>
                </div>
              </div>

              <!-- PENGGARIS HORIZONTAL CM -->
              <div class="ws-hruler-row no-print">
                <div class="word-cm-ruler-wrap" id="smart-word-ruler-wrap">
                  <div class="word-cm-ruler" id="smart-word-ruler" title="Penggaris horizontal dokumen (cm) &amp; batas margin kiri-kanan"></div>
                </div>
              </div>

              <!-- PENGGARIS VERTIKAL CM + TUMPUKAN HALAMAN KERTAS -->
              <div class="ws-paper-with-vruler">
                <div class="ws-vruler-col no-print">
                  <div class="word-cm-vruler" id="smart-word-vruler" title="Penggaris vertikal dokumen (cm) &amp; margin atas-bawah"></div>
                </div>
                <div class="ws-paper-zoom-box" id="smart-paper-zoom-box">
                  <div id="smart-docx-native-preview-card" class="docx-native-preview-card hidden">
                    <div id="smart-docx-preview-mount" style="min-height: 297mm;"></div>
                  </div>
                  <div class="smart-pages-stack" id="smart-pages-stack" style="${marginStyles} transform: scale(${currentZoom});"></div>
                </div>
              </div>
            </div>
          </div>
        </div>

        <!-- Resize Handle & Panel AI Copilot Kanan -->
        <div class="ws-resize-handle ${copilotVisible ? '' : 'hidden'} no-print" id="smart-copilot-resizer" title="Seret untuk mengubah lebar panel AI Copilot"></div>
        <aside class="copilot-drawer ${copilotVisible ? '' : 'hidden'} no-print" id="smart-copilot-drawer" style="width:${panelPrefs.copilotWidth}px; flex-basis:${panelPrefs.copilotWidth}px;"></aside>
      </div>

      <!-- 3. BOTTOM STATUS BAR COMPACT (28px) -->
      <div class="word-status-bar no-print">
        <div class="status-left">
          <button type="button" class="status-item" id="smart-status-pages" title="Klik untuk membuka/tutup Panel Navigasi Halaman">Halaman 1 dari 1</button>
          <span class="status-sep">|</span>
          <span class="status-item status-word-count" id="smart-status-words">Kata: 0 | Karakter: 0</span>
          <span class="status-sep">|</span>
          <span class="status-item">${ICON_GLOBE} <span>Bahasa: Indonesia</span></span>
          <span class="status-sep">|</span>
          <button type="button" class="status-item status-spell-ok" id="smart-btn-spellcheck" title="Klik untuk aktifkan/matikan pemeriksa ejaan browser">
            ${uiIcon('checkCircle', 13)} <span id="smart-spellcheck-label">Pemeriksa Ejaan: Aktif</span>
          </button>
          <span class="status-sep">|</span>
          <span class="status-item status-vault-pill" id="smart-status-vault-badge">Draf Baru</span>
          <span class="status-sep">|</span>
          <span class="status-item" id="smart-status-save-state" title="Status penyimpanan otomatis lokal &amp; Gudang Surat">Tersimpan</span>
          <span class="status-sep">|</span>
          <button type="button" id="smart-btn-paste-mode-pill" class="status-item status-paste-pill" title="Ganti mode tempel (Paste Bersih vs Teks Polos)">Paste Bersih</button>
          <span class="status-sep">|</span>
          <button type="button" id="smart-btn-autorecover" class="status-item status-paste-pill" title="Buka AutoRecover &amp; Riwayat Versi IndexedDB (otomatis tiap 30 detik)">AutoRecover</button>
          <span class="status-sep">|</span>
          <button type="button" id="smart-btn-prosemirror" class="status-item status-paste-pill" title="Buka Editor Terpadu ProseMirror / Tiptap v3 (Undo 150 langkah)">ProseMirror</button>
        </div>
        <div class="status-right">
          <div class="ws-view-modes" role="group" aria-label="Mode Tampilan Dokumen">
            <button type="button" class="ws-status-icon-btn is-active" id="smart-view-print" title="Tata Letak Cetak 1 Halaman (Default)" aria-label="Tata Letak Cetak">${ICON_DOC}</button>
            <button type="button" class="ws-status-icon-btn" id="smart-btn-two-page-view" title="Tampilan 2 Halaman Berdampingan (Side-by-Side)" aria-label="2 Halaman Berdampingan">${ICON_COLUMNS}</button>
            <button type="button" class="ws-status-icon-btn" id="smart-btn-focus-mode" title="Mode Fokus (Sembunyikan panel &amp; ribbon)" aria-label="Mode Fokus">${ICON_FOCUS}</button>
            <button type="button" class="ws-status-icon-btn" id="smart-zoom-fit" title="Sesuaikan Lebar Layar (Fit to Width)" aria-label="Fit to Width">${ICON_FIT_WIDTH}</button>
            <button type="button" class="ws-status-icon-btn" id="smart-zoom-fit-page" title="Sesuaikan Satu Halaman Penuh (Fit to Page)" aria-label="Fit to Page">${ICON_FIT_PAGE}</button>
          </div>
          <div class="zoom-slider-wrap">
            <button type="button" class="zoom-btn" id="smart-zoom-out" title="Perkecil Tampilan" aria-label="Perkecil">−</button>
            <input type="range" id="smart-zoom-slider" min="30" max="200" value="${initialZoomPct}" step="5" aria-label="Skala Zoom Dokumen" />
            <button type="button" class="zoom-btn" id="smart-zoom-in" title="Perbesar Tampilan" aria-label="Perbesar">+</button>
          </div>
          <button type="button" class="status-zoom-pill" id="smart-zoom-label" title="Klik untuk reset zoom ke 100%">${initialZoomPct}%</button>
          <button type="button" class="ws-status-icon-btn" id="smart-btn-fullscreen" title="Mode Layar Penuh (F11)" aria-label="Layar Penuh">${ICON_MAXIMIZE}</button>
        </div>
      </div>

      <!-- CONTEXT MENU KLIK KANAN TABEL & GAMBAR -->
      <div id="smart-ctx-menu" class="ws-context-menu hidden no-print" role="menu"></div>

      <!-- MODAL AREA (SMART-SCOPED) -->
      <div id="smart-modal-root"></div>
      <div id="smart-pinch-zoom-hud" class="smart-pinch-zoom-hud hidden" aria-live="polite">100%</div>
    </div>
  `;

  // =========================================================================
  // LOGIKA RENDER HALAMAN, PAGINASI OTOMATIS & INTERAKSI WORD ASLI
  // =========================================================================

  const pagesStack = container.querySelector('#smart-pages-stack');
  const statusPagesEl = container.querySelector('#smart-status-pages');
  const statusWordsEl = container.querySelector('#smart-status-words');
  const statusSaveStateEl = container.querySelector('#smart-status-save-state');
  const pasteModePillEl = container.querySelector('#smart-btn-paste-mode-pill');
  const modalRoot = container.querySelector('#smart-modal-root');

  let reflowTimer = null;
  let saveTimer = null;
  let typingUndoTimer = null;
  let typingCounterTimer = null;
  let typingBurstCount = 0;
  let lastUndoDigest = '';
  let twoPageViewActive = false;
  let focusNextPageModalTarget = null;
  let pastePlainTextMode = false;
  let hasUnsavedVaultChanges = false;
  let lastLocalSavedTime = '';
  let lastAiCompareState = null;

  function computePagesDigest(pages) {
    if (!Array.isArray(pages)) return '';
    return pages.map((p) => `${p?.id || ''}:${p?.isManualBreak ? 1 : 0}:${(p?.html || '').length}:${p?.html || ''}`).join('\n§\n');
  }

  function replaceSelectionWithHtml(htmlFragment) {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return false;
    const range = sel.getRangeAt(0);
    range.deleteContents();
    const frag = range.createContextualFragment(String(htmlFragment || ''));
    const lastNode = frag.lastChild;
    range.insertNode(frag);
    if (lastNode) {
      const nextRange = document.createRange();
      nextRange.setStartAfter(lastNode);
      nextRange.collapse(true);
      sel.removeAllRanges();
      sel.addRange(nextRange);
      lastSavedRange = nextRange.cloneRange();
    }
    return true;
  }

  function replaceSelectionWithText(textVal) {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return false;
    const range = sel.getRangeAt(0);
    range.deleteContents();
    const txtNode = document.createTextNode(String(textVal ?? ''));
    range.insertNode(txtNode);
    const nextRange = document.createRange();
    nextRange.setStartAfter(txtNode);
    nextRange.collapse(true);
    sel.removeAllRanges();
    sel.addRange(nextRange);
    lastSavedRange = nextRange.cloneRange();
    return true;
  }

  function updateSmartSaveIndicator({ savedToVault = false } = {}) {
    if (!statusSaveStateEl) return;
    const activeEntry = store.getActiveVaultEntry('smart');
    if (savedToVault) {
      hasUnsavedVaultChanges = false;
    }
    const nowTime = new Date().toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' });
    const docTitle = activeEntry?.title || activeEntry?.name || smartDoc?.meta?.title || 'Dokumen Word Pro';
    if (activeEntry) {
      const verCount = Array.isArray(activeEntry.versionHistory) ? activeEntry.versionHistory.length : 1;
      if (hasUnsavedVaultChanges) {
        statusSaveStateEl.innerHTML = `<span class="save-dot is-pending"></span> Belum simpan Gudang${lastLocalSavedTime ? ` (${lastLocalSavedTime})` : ''}`;
        dispatchHeaderDocMeta({ title: docTitle, saveStatus: 'Belum disimpan ke Gudang', saveState: 'unsaved', editorKind: 'smart-canvas' });
      } else {
        statusSaveStateEl.innerHTML = `<span class="save-dot is-synced"></span> Tersimpan · v${verCount}`;
        dispatchHeaderDocMeta({ title: docTitle, saveStatus: 'Tersimpan otomatis', saveState: 'saved', editorKind: 'smart-canvas' });
      }
    } else {
      statusSaveStateEl.innerHTML = `<span class="save-dot is-local"></span> Draf lokal${lastLocalSavedTime ? ` (${lastLocalSavedTime})` : ''}`;
      dispatchHeaderDocMeta({ title: docTitle, saveStatus: 'Tersimpan otomatis', saveState: 'saved', editorKind: 'smart-canvas' });
    }
  }

  pasteModePillEl?.addEventListener('click', () => {
    pastePlainTextMode = !pastePlainTextMode;
    pasteModePillEl.textContent = pastePlainTextMode ? 'Paste Polos' : 'Paste Bersih';
    pasteModePillEl.classList.toggle('is-plain', pastePlainTextMode);
    showToast(
      pastePlainTextMode
        ? 'Mode Paste Polos aktif: teks ditempel tanpa gaya sumber.'
        : 'Mode Paste Bersih aktif: tebal/miring/tabel terjaga, gaya liar dibersihkan.',
      'info'
    );
  });

  // AutoRecover IndexedDB (simpan otomatis tiap 30 detik & pemulihan 1-klik)
  if (typeof window !== 'undefined') {
    window.__smartAutoRecoverCtrl?.dispose?.();
    const captureSmartSnapshot = () => {
      if (!pagesStack || !pagesStack.isConnected) return null;
      const pages = collectLivePagesData();
      const plainWords = pages
        .map(p => String(p?.html || '').replace(/<[^>]+>/g, ' '))
        .join(' ')
        .trim();
      return {
        title: store.getActiveVaultEntry('smart')?.title || store.getActiveVaultEntry('smart')?.name || smartDoc?.meta?.title || 'Dokumen Word Pro',
        wordCount: plainWords ? plainWords.split(/\s+/).length : 0,
        pageCount: Math.max(1, pages.length),
        pages,
        letterOptions: store.getLetterOptions?.() || {}
      };
    };
    const smartAutoRecoverCtrl = createAutoRecoverController({
      docKey: 'word-pro-active',
      intervalMs: 30000,
      captureSnapshot: captureSmartSnapshot
    });
    window.__smartAutoRecoverCtrl = smartAutoRecoverCtrl;

    container.querySelector('#smart-btn-autorecover')?.addEventListener('click', () => {
      openAutoRecoverModal({
        docKey: 'word-pro-active',
        docLabel: 'Word Pro',
        onCaptureNow: () => smartAutoRecoverCtrl.saveNow('manual', true),
        onRestore: (snap) => {
          if (Array.isArray(snap?.pages) && snap.pages.length > 0) {
            pushUndoSnapshot();
            smartDoc.pages = snap.pages;
            renderAllSmartPages(snap.pages);
            updateStatusCounters();
            schedulePersistSmartDoc();
          }
        }
      });
    });

    container.querySelector('#smart-btn-prosemirror')?.addEventListener('click', () => {
      const livePages = collectLivePagesData();
      const st = store.getState();
      const activeProfile = resolveDocumentSchoolProfile(smartDoc, st.schoolProfile, st.kopGallery || []);
      const liveModel = buildDocModelFromSmartPagesData({
        pages: livePages,
        schoolProfile: activeProfile,
        letterOptions: store.getLetterOptions?.() || {},
        meta: { ...(smartDoc?.meta || {}), title: smartDoc?.meta?.title || 'Dokumen Word Pro' }
      });
      smartAutoRecoverCtrl.saveNow('manual', false).catch(() => {});
      openProseMirrorWorkspaceModal({
        docModel: liveModel,
        title: `Word Pro (ProseMirror) — ${liveModel.meta?.title || 'Dokumen'}`,
        onApplyDocModel: (nextModel) => {
          pushUndoSnapshot();
          const rebuilt = docModelToSmartPages(nextModel, activeProfile);
          if (Array.isArray(rebuilt?.pages) && rebuilt.pages.length > 0) {
            smartDoc.pages = rebuilt.pages;
            renderAllSmartPages(rebuilt.pages);
            updateStatusCounters();
            schedulePersistSmartDoc();
          }
        }
      });
    });
  }

  function collectLivePagesData() {
    if (!pagesStack || !pagesStack.isConnected) {
      return store.getState().smartDocument?.pages || smartDoc.pages || [];
    }
    const pageEls = [...pagesStack.querySelectorAll('.smart-editable-page')];
    if (pageEls.length === 0) return smartDoc.pages || [];
    return pageEls.map((el, idx) => ({
      id: el.dataset.pageId || `spage-${Date.now()}-${idx + 1}`,
      html: el.innerHTML,
      isManualBreak: el.dataset.manualBreak === 'true'
    }));
  }

  activeLivePagesExtractor = collectLivePagesData;

  function pushUndoSnapshot() {
    clearTimeout(typingUndoTimer);
    typingBurstCount = 0;
    const pages = collectLivePagesData();
    const digest = computePagesDigest(pages);
    if (lastUndoDigest === digest) return;
    lastUndoDigest = digest;
    const snap = JSON.stringify(pages);
    if (smartUndoStack[smartUndoStack.length - 1] !== snap) {
      smartUndoStack.push(snap);
      if (smartUndoStack.length > 40) smartUndoStack.shift();
      smartRedoStack.length = 0;
    }
  }

  function scheduleTypingUndoSnapshot() {
    typingBurstCount += 1;
    clearTimeout(typingUndoTimer);
    const delay = typingBurstCount >= 18 ? 60 : 520;
    typingUndoTimer = setTimeout(() => {
      pushUndoSnapshot();
    }, delay);
  }

  function scheduleStatusCountersUpdate() {
    clearTimeout(typingCounterTimer);
    typingCounterTimer = setTimeout(() => {
      updateStatusCounters();
    }, 140);
  }

  function flushSmartDocNow({ syncCloud = false } = {}) {
    clearTimeout(saveTimer);
    if (!pagesStack || !pagesStack.isConnected) return;
    const livePages = collectLivePagesData();
    const latestState = store.getState().smartDocument || {};
    const latestVerif = latestState.verification;
    const latestQrPlacement = latestState.qrPlacement;
    const hasContent = hasSmartCanvasContent();
    smartDoc = {
      ...smartDoc,
      ...latestState,
      pages: livePages,
      isBlankDraft: !hasContent && Boolean(latestState.isBlankDraft ?? smartDoc?.isBlankDraft),
      updatedAt: new Date().toISOString(),
      ...(latestVerif ? { verification: latestVerif } : {}),
      ...(latestQrPlacement ? { qrPlacement: latestQrPlacement } : {})
    };
    store.setState({ smartDocument: smartDoc }, false);
    if (syncCloud) {
      store.queuePrivateWorkspaceSync(true);
    }
    lastLocalSavedTime = new Date().toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' });
    hasUnsavedVaultChanges = Boolean(store.getActiveVaultEntry('smart'));
    updateSmartSaveIndicator();
    updateStatusCounters();
  }

  function schedulePersistSmartDoc() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(() => {
      flushSmartDocNow({ syncCloud: false });
    }, 250);
  }

  if (typeof window !== 'undefined') {
    if (window.__smartDocUnloadFlushHandler) {
      window.removeEventListener('pagehide', window.__smartDocUnloadFlushHandler);
      window.removeEventListener('beforeunload', window.__smartDocUnloadFlushHandler);
    }
    const onSmartUnloadFlush = () => {
      if (!pagesStack || !pagesStack.isConnected) {
        window.removeEventListener('pagehide', onSmartUnloadFlush);
        window.removeEventListener('beforeunload', onSmartUnloadFlush);
        return;
      }
      flushSmartDocNow({ syncCloud: true });
    };
    window.__smartDocUnloadFlushHandler = onSmartUnloadFlush;
    window.addEventListener('pagehide', onSmartUnloadFlush);
    window.addEventListener('beforeunload', onSmartUnloadFlush);
  }

  function refreshSmartFloatingQrOverlay() {
    const latestState = store.getState().smartDocument || {};
    const verification = latestState.verification || null;
    const stages = [...pagesStack.querySelectorAll('.floating-qr-stage')];
    const toggleBtn = container.querySelector('#smart-btn-toggle-qr-canvas');
    const curOpts = store.getLetterOptions();
    const dims = computePrintableDimsMm(curOpts);
    pagesStack.style.setProperty('--printable-h-mm', `${dims.printableHeightMm}mm`);
    pagesStack.querySelectorAll('.smart-paper-sheet').forEach((sh) => {
      sh.style.setProperty('--printable-h-mm', `${dims.printableHeightMm}mm`);
    });

    const activeModel = getActiveSmartDocModel();
    const effectiveSchool = store.getEffectiveSchoolForDocument(activeModel) || store.getSchoolProfile();
    const mountedPlacement = mountInteractiveFloatingQr({
      stages,
      verification,
      rawPlacement: latestState.qrPlacement || null,
      docModel: activeModel,
      school: effectiveSchool,
      getZoomScale: () => currentZoom,
      onPlacementChange: (nextPlacement) => {
        store.setActiveQrPlacement(nextPlacement, 'smart');
        updateCanvasQrToggleButton(toggleBtn, {
          verification: store.getState().smartDocument?.verification,
          placement: nextPlacement
        });
      },
      onRefreshQr: async ({ placement: curPlace, verification: curVer }) => {
        const { entryBase, school: docSchool } = buildSmartEntryBase(curVer?.nomorSurat || '');
        const refreshed = await refreshActiveCanvasQr({
          entryBase,
          school: docSchool,
          existingVerification: curVer,
          existingPlacement: curPlace,
          syncActiveDocMode: 'smart'
        });
        if (refreshed) refreshSmartFloatingQrOverlay();
      },
      onRemoveQr: async ({ verification: curVer }) => {
        const removed = await removeActiveCanvasQr({
          existingVerification: curVer,
          syncActiveDocMode: 'smart'
        });
        if (removed) refreshSmartFloatingQrOverlay();
      }
    });

    const prevQp = latestState.qrPlacement;
    const shouldSyncCalibrated = mountedPlacement && verification?.isVerifiedSah && (
      !prevQp || (
        !prevQp.customPositioned && (
          mountedPlacement.pageIndex !== prevQp.pageIndex ||
          Math.abs(mountedPlacement.xPct - prevQp.xPct) > 0.5 ||
          Math.abs(mountedPlacement.yPct - prevQp.yPct) > 0.5 ||
          mountedPlacement.sizePx !== prevQp.sizePx
        )
      )
    );
    if (shouldSyncCalibrated) {
      store.setActiveQrPlacement(mountedPlacement, 'smart');
    }
    updateCanvasQrToggleButton(toggleBtn, {
      verification,
      placement: store.getState().smartDocument?.qrPlacement || mountedPlacement
    });
  }

  function getActiveFirstLineIndentCm() {
    const sel = window.getSelection();
    const anchor = sel?.anchorNode || lastSavedRange?.startContainer;
    const el = (anchor?.nodeType === 1 ? anchor : anchor?.parentElement)?.closest('p, div, h1, h2, h3, h4, li');
    if (el && pagesStack.contains(el)) {
      const ti = el.style?.textIndent || '';
      if (ti) return cssLenToCm(ti, 0);
    }
    return 0;
  }

  function applyActiveFirstLineIndentCm(indentCm) {
    const wrappers = [...pagesStack.querySelectorAll('.smart-page-wrapper')];
    const targetEditable = wrappers[activePageIndex]?.querySelector('.smart-editable-page')
      || wrappers[0]?.querySelector('.smart-editable-page');
    const anchor = window.getSelection()?.anchorNode || lastSavedRange?.startContainer;
    let block = (anchor?.nodeType === 1 ? anchor : anchor?.parentElement)?.closest('p, div, h1, h2, h3, h4, li');
    if (!block || !pagesStack.contains(block) || block.classList.contains('smart-editable-page')) {
      block = targetEditable?.querySelector('p, div') || null;
    }
    if (!block) return;
    pushUndoSnapshot();
    const cleanCm = Math.round(Number(indentCm || 0) * 10) / 10;
    block.style.textIndent = cleanCm !== 0 ? `${cleanCm}cm` : '';
    renderSmartRuler();
    schedulePersistSmartDoc();
    showToast(`Inden baris pertama diatur ke ${cleanCm.toFixed(1)} cm`, 'info');
  }

  function renderSmartRuler() {
    const rulerEl = container.querySelector('#smart-word-ruler');
    const vRulerEl = container.querySelector('#smart-word-vruler');
    const curOpts = store.getLetterOptions();
    renderHorizontalCmRuler(rulerEl, {
      paperSize: curOpts.paperSize || 'a4',
      orientation: curOpts.orientation || 'portrait',
      margins: curOpts.margins || { left: 2.5, right: 2.0 },
      firstLineIndentCm: getActiveFirstLineIndentCm(),
      zoom: currentZoom,
      guideHostEl: container.querySelector('#smart-paper-zoom-box') || pagesStack,
      onChangeMargins: ({ left, right }) => {
        const latest = store.getLetterOptions();
        store.updateLetterOptions({
          margins: {
            ...(latest.margins || {}),
            left,
            right
          }
        });
        syncGlobalPrintPageStyle(store.getLetterOptions());
        renderAllSmartPages(collectLivePagesData());
        schedulePersistSmartDoc();
        showToast(`Margin kiri ${left.toFixed(1)} cm · kanan ${right.toFixed(1)} cm diterapkan`, 'info');
      },
      onChangeFirstLineIndent: (indentCm) => {
        applyActiveFirstLineIndentCm(indentCm);
      }
    });
    renderVerticalCmRuler(vRulerEl, {
      paperSize: curOpts.paperSize || 'a4',
      orientation: curOpts.orientation || 'portrait',
      margins: curOpts.margins || { top: 2.0, bottom: 2.0 },
      zoom: currentZoom,
      guideHostEl: container.querySelector('#smart-paper-zoom-box') || pagesStack,
      onChangeVerticalMargins: ({ top, bottom }) => {
        const latest = store.getLetterOptions();
        store.updateLetterOptions({
          margins: {
            ...(latest.margins || {}),
            top,
            bottom
          }
        });
        syncGlobalPrintPageStyle(store.getLetterOptions());
        renderAllSmartPages(collectLivePagesData());
        schedulePersistSmartDoc();
        showToast(`Margin atas ${top.toFixed(1)} cm · bawah ${bottom.toFixed(1)} cm diterapkan`, 'info');
      }
    });
    syncZoomedPaperBox({
      zoomBoxEl: container.querySelector('#smart-paper-zoom-box'),
      stackEl: pagesStack,
      paperSize: curOpts.paperSize || 'a4',
      orientation: curOpts.orientation || 'portrait',
      zoom: currentZoom
    });
  }

  let navRenderTimer = null;
  function scheduleRenderSmartNavPanel() {
    clearTimeout(navRenderTimer);
    navRenderTimer = setTimeout(renderSmartNavPanel, 90);
  }

  function renderSmartNavPanel() {
    const navBodyEl = container.querySelector('#smart-nav-body');
    if (!navBodyEl) return;
    const wrappers = [...pagesStack.querySelectorAll('.smart-page-wrapper')];
    const query = navSearchQuery.trim().toLowerCase();

    if (activeNavTab === 'pages') {
      const curShowKop = store.getLetterOptions().showKop !== false;
      const curSchool = smartDoc?.schoolProfile || store.getSchoolProfile();
      const thumbKopUrl = curSchool?.kopImage || DEFAULT_KOP_DATA_URL;
      const filteredWrappers = wrappers.map((w, idx) => {
        const ed = w.querySelector('.smart-editable-page');
        const txt = (ed?.innerText || ed?.textContent || '').replace(/\s+/g, ' ').trim();
        return { w, idx, txt };
      }).filter(item => !query || item.txt.toLowerCase().includes(query) || String(item.idx + 1).includes(query));

      if (filteredWrappers.length === 0) {
        navBodyEl.innerHTML = `<div class="ws-outline-empty">Tidak ada halaman yang cocok dengan "${escapeHtmlText(navSearchQuery)}".</div>`;
        return;
      }

      navBodyEl.innerHTML = `
        <div class="ws-thumb-list">
          ${filteredWrappers.map(({ idx, txt }) => `
            <button type="button" class="ws-page-thumb-btn ${idx === activePageIndex ? 'is-active' : ''}" data-jump-page="${idx}" title="Buka Halaman ${idx + 1}">
              <div class="ws-page-thumb-card">
                ${idx === 0 && curShowKop ? `
                  <div class="ws-thumb-kop-bar">
                    <img src="${thumbKopUrl}" alt="" class="ws-thumb-kop-logo" />
                    <div class="ws-thumb-kop-lines"><span></span><span></span></div>
                  </div>
                ` : ''}
                ${txt
                  ? `<div class="ws-thumb-snippet">${escapeHtmlText(txt.slice(0, 260))}</div>`
                  : `<div class="ws-thumb-skeleton"><span style="width:72%"></span><span style="width:94%"></span><span style="width:86%"></span><span style="width:60%"></span></div>`}
              </div>
              <span class="ws-page-thumb-num">${idx + 1}</span>
            </button>
          `).join('')}
        </div>
      `;

      navBodyEl.querySelectorAll('[data-jump-page]').forEach(btn => {
        btn.onclick = () => {
          const idx = Number(btn.dataset.jumpPage || 0);
          const targetWrapper = wrappers[idx];
          if (targetWrapper) {
            activePageIndex = idx;
            targetWrapper.scrollIntoView({ behavior: 'smooth', block: 'start' });
            targetWrapper.querySelector('.smart-editable-page')?.focus({ preventScroll: true });
            updateStatusCounters();
          }
        };
      });
    } else {
      const outlineItems = extractDocumentOutline(pagesStack, { pageSelector: '.smart-editable-page' })
        .filter(it => !query || it.text.toLowerCase().includes(query));

      if (outlineItems.length === 0) {
        navBodyEl.innerHTML = `<div class="ws-outline-empty">${query ? `Tidak ada bagian yang cocok dengan "${escapeHtmlText(navSearchQuery)}".` : 'Belum ada heading atau judul bagian terdeteksi. Gunakan Gaya Judul 1/2 di Ribbon.'}</div>`;
        return;
      }

      navBodyEl.innerHTML = `
        <div class="ws-outline-list">
          ${outlineItems.map((it, idx) => `
            <button type="button" class="ws-outline-item lvl-${it.level}" data-outline-idx="${idx}" title="${escapeHtmlText(it.text)}">
              <span style="overflow:hidden;text-overflow:ellipsis;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;">${escapeHtmlText(it.text)}</span>
              <span class="ws-outline-pg">Hal ${it.pageIdx + 1}</span>
            </button>
          `).join('')}
        </div>
      `;

      navBodyEl.querySelectorAll('[data-outline-idx]').forEach(btn => {
        btn.onclick = () => {
          const item = outlineItems[Number(btn.dataset.outlineIdx)];
          if (item?.el && item.el.isConnected) {
            activePageIndex = item.pageIdx;
            item.el.scrollIntoView({ behavior: 'smooth', block: 'center' });
            updateStatusCounters();
          }
        };
      });
    }
  }

  function updateStatusCounters() {
    const pageEls = [...pagesStack.querySelectorAll('.smart-editable-page')];
    const totalPages = Math.max(1, pageEls.length);
    const curIdx = Math.min(Math.max(activePageIndex, 0), totalPages - 1);
    const plainCombined = pageEls
      .map(el => (el.innerText || el.textContent || '').trim())
      .join(' ');
    const totalWords = plainCombined
      .split(/\s+/)
      .filter(Boolean).length;
    const totalChars = plainCombined.replace(/\s+/g, '').length;

    if (statusPagesEl) {
      statusPagesEl.textContent = `Halaman ${curIdx + 1} dari ${totalPages}`;
    }
    if (statusWordsEl) {
      statusWordsEl.textContent = `Kata: ${totalWords} | Karakter: ${totalChars}`;
    }

    // Sinkronkan pill di atas setiap kertas
    const pills = pagesStack.querySelectorAll('.smart-page-pill');
    pills.forEach((pill, idx) => {
      pill.textContent = `Halaman ${idx + 1} dari ${totalPages}`;
    });
    renderSmartRuler();
    scheduleRenderSmartNavPanel();
  }

  function computeSmartResponsiveFitZoom(deskEl, stackEl) {
    if (typeof window !== 'undefined' && window.innerWidth <= 860) {
      const sheet = stackEl?.querySelector('.smart-paper-sheet');
      const deskW = deskEl?.clientWidth || window.innerWidth || 390;
      const sheetW = sheet?.offsetWidth || 794;
      const ratio = (deskW - 18) / Math.max(320, sheetW);
      return Math.max(0.32, Math.min(0.95, Number(ratio.toFixed(2))));
    }
    return Number((computeDefaultDesktopZoom() / 100).toFixed(2));
  }

  function applyZoom({ fromUser = false } = {}) {
    pagesStack.style.transform = `scale(${currentZoom})`;
    const pct = Math.round(currentZoom * 100);
    const lblEl = container.querySelector('#smart-zoom-label');
    const sliderEl = container.querySelector('#smart-zoom-slider');
    if (lblEl) lblEl.textContent = `${pct}%`;
    if (sliderEl) sliderEl.value = String(Math.max(30, Math.min(200, pct)));
    renderSmartRuler();
    store.setZoomLevel(Math.max(50, pct), { fromUser });
  }

  function applySheetHeaderFooterWatermark(sheet, pageIdx, curOpts = store.getLetterOptions()) {
    if (!sheet) return;
    const hf = normalizeHeaderFooter(curOpts.headerFooter);
    const wm = normalizeWatermark(curOpts.watermark);
    const suppressFirstHf = pageIdx === 0 && !hf.showOnFirstPage;

    // 1. Watermark Layer (di belakang konten)
    let wmEl = sheet.querySelector(':scope > .sheet-watermark-layer');
    if (wm.enabled && wm.text) {
      if (!wmEl) {
        wmEl = document.createElement('div');
        wmEl.className = 'sheet-watermark-layer no-edit';
        wmEl.setAttribute('aria-hidden', 'true');
        sheet.insertBefore(wmEl, sheet.firstChild);
      }
      wmEl.textContent = wm.text;
      wmEl.style.color = wm.color || '#94A3B8';
      wmEl.style.opacity = String(wm.opacity ?? 0.16);
      wmEl.style.display = 'flex';
    } else if (wmEl) {
      wmEl.remove();
    }

    // 2. Custom Header Text
    let hdrEl = sheet.querySelector(':scope > .sheet-custom-header');
    if (hf.headerText && !suppressFirstHf) {
      if (!hdrEl) {
        hdrEl = document.createElement('div');
        hdrEl.className = 'sheet-custom-header no-edit';
        hdrEl.setAttribute('aria-hidden', 'true');
        sheet.appendChild(hdrEl);
      }
      hdrEl.textContent = hf.headerText;
      hdrEl.style.textAlign = hf.headerAlign || 'right';
    } else if (hdrEl) {
      hdrEl.remove();
    }

    // 3. Custom Footer Text
    let ftrEl = sheet.querySelector(':scope > .sheet-custom-footer');
    if (hf.footerText && !suppressFirstHf) {
      if (!ftrEl) {
        ftrEl = document.createElement('div');
        ftrEl.className = 'sheet-custom-footer no-edit';
        ftrEl.setAttribute('aria-hidden', 'true');
        sheet.appendChild(ftrEl);
      }
      ftrEl.textContent = hf.footerText;
      ftrEl.style.textAlign = hf.footerAlign || 'left';
    } else if (ftrEl) {
      ftrEl.remove();
    }
  }

  function createPageDomElement(pageData, pageIdx) {
    const curOpts = store.getLetterOptions();
    const curSmartState = store.getState().smartDocument;
    const curSchool = curSmartState?.schoolProfile
      || store.getEffectiveSchoolForDocument(curSmartState || getActiveSmartDocModel())
      || store.getSchoolProfile();
    const pSize = curOpts.paperSize || 'a4';
    const orient = curOpts.orientation || 'portrait';
    const curShowKop = curOpts.showKop !== false;
    const curKopUrl = curSchool.kopImage || DEFAULT_KOP_DATA_URL;

    const wrapper = document.createElement('div');
    wrapper.className = 'smart-page-wrapper';

    const headerBar = document.createElement('div');
    headerBar.className = 'smart-page-header-bar no-print';
    headerBar.innerHTML = `
      <span class="smart-page-pill">Halaman ${pageIdx + 1}</span>
      <div class="smart-page-actions">
        ${pageIdx > 0 ? `<button type="button" class="smart-page-del-btn" data-action="delete-page">✕ Hapus Halaman</button>` : ''}
      </div>
    `;

    const curDims = computePrintableDimsMm(curOpts);
    const curPn = normalizePageNumbering(curOpts.pageNumbering);
    const sheet = document.createElement('div');
    sheet.className = `smart-paper-sheet paper-${pSize} ${orient === 'landscape' ? 'landscape' : ''}`;
    sheet.style.cssText = `
      --margin-top: ${curOpts.margins?.top ?? 2.0}cm;
      --margin-bottom: ${curOpts.margins?.bottom ?? 2.0}cm;
      --margin-left: ${curOpts.margins?.left ?? 2.5}cm;
      --margin-right: ${curOpts.margins?.right ?? 2.0}cm;
      --printable-h-mm: ${curDims.printableHeightMm}mm;
      --doc-font: '${curOpts.fontFamily || 'Times New Roman'}', serif;
      --doc-font-size: ${curOpts.fontSize || '12'}pt;
      --doc-line-height: ${curOpts.lineSpacing || '1.15'};
      --doc-para-after: ${curOpts.paragraphSpacing ?? '6'}pt;
    `;

    if (pageIdx === 0 && curShowKop) {
      const kopDiv = document.createElement('div');
      kopDiv.className = 'sheet-kop-container';
      kopDiv.id = 'smart-kop-container';
      const safeKopSrc = sanitizeSafeUrl(curKopUrl, 'src') || DEFAULT_KOP_DATA_URL;
      kopDiv.innerHTML = `<img src="${escapeHtmlText(safeKopSrc)}" alt="Kop Surat" class="sheet-kop-image" />`;
      kopDiv.title = 'Klik ganda untuk mengganti Kop Surat';
      kopDiv.addEventListener('dblclick', openKopGalleryModal);
      sheet.appendChild(kopDiv);
    }

    const editable = document.createElement('div');
    editable.className = 'smart-editable-page';
    editable.contentEditable = 'true';
    editable.spellcheck = spellcheckEnabled;
    editable.dataset.pageId = pageData.id || `spage-${Date.now()}-${pageIdx + 1}`;
    editable.dataset.pageIndex = String(pageIdx);
    editable.dataset.manualBreak = pageData.isManualBreak ? 'true' : 'false';
    editable.innerHTML = sanitizeDocumentHtml(pageData.html || '<p><br></p>') || '<p><br></p>';

    bindEditablePageEvents(editable);

    headerBar.querySelector('[data-action="delete-page"]')?.addEventListener('click', () => {
      const wrappers = [...pagesStack.querySelectorAll('.smart-page-wrapper')];
      if (wrappers.length <= 1) return;
      pushUndoSnapshot();
      const targetIdx = wrappers.indexOf(wrapper);
      const prevEditable = wrappers[targetIdx - 1]?.querySelector('.smart-editable-page');
      const curText = (editable.innerText || '').trim();
      if (curText && prevEditable) {
        while (editable.firstChild) {
          prevEditable.appendChild(editable.firstChild);
        }
      }
      wrapper.remove();
      reindexPageHeaders();
      scheduleReflowPagination();
      schedulePersistSmartDoc();
    });

    const pageNumSlot = document.createElement('div');
    pageNumSlot.className = `smart-page-number-slot no-edit ${curPn.enabled ? `is-${curPn.position}` : 'hidden'}`;
    pageNumSlot.setAttribute('aria-hidden', 'true');
    if (curPn.enabled) {
      pageNumSlot.textContent = formatPageNumberLabel((curPn.startAt || 1) + pageIdx, curPn.format);
    }

    const qrStage = document.createElement('div');
    qrStage.className = 'floating-qr-stage';
    qrStage.dataset.qrPage = String(pageIdx);

    sheet.appendChild(editable);
    sheet.appendChild(pageNumSlot);
    sheet.appendChild(qrStage);
    applySheetHeaderFooterWatermark(sheet, pageIdx, curOpts);
    wrapper.appendChild(headerBar);
    wrapper.appendChild(sheet);
    return wrapper;
  }

  function renderAllSmartPages(pagesList) {
    const latestOpts = normalizePageSetupOptions(store.getLetterOptions());
    const latestDims = computePrintableDimsMm(latestOpts);
    pagesStack.style.setProperty('--margin-top', `${latestOpts.margins.top}cm`);
    pagesStack.style.setProperty('--margin-bottom', `${latestOpts.margins.bottom}cm`);
    pagesStack.style.setProperty('--margin-left', `${latestOpts.margins.left}cm`);
    pagesStack.style.setProperty('--margin-right', `${latestOpts.margins.right}cm`);
    pagesStack.style.setProperty('--printable-h-mm', `${latestDims.printableHeightMm}mm`);
    pagesStack.style.setProperty('--doc-font', `'${latestOpts.fontFamily}', serif`);
    pagesStack.style.setProperty('--doc-font-size', `${latestOpts.fontSize}pt`);
    pagesStack.style.setProperty('--doc-line-height', `${latestOpts.lineSpacing}`);
    pagesStack.style.setProperty('--doc-para-after', `${latestOpts.paragraphSpacing}pt`);

    pagesStack.innerHTML = '';
    const list = (Array.isArray(pagesList) && pagesList.length > 0)
      ? pagesList
      : [{ id: `spage-${Date.now()}-1`, html: '<p><br></p>', isManualBreak: false }];

    const frag = document.createDocumentFragment();
    list.forEach((p, idx) => {
      frag.appendChild(createPageDomElement(p, idx));
    });
    pagesStack.appendChild(frag);

    reindexPageHeaders();
    updateStatusCounters();
    attachInteractiveImages(pagesStack, {
      onMutate: () => {
        pushUndoSnapshot();
        updateStatusCounters();
        scheduleReflowPagination();
        schedulePersistSmartDoc();
      }
    });
    attachInteractiveSignatureElements(pagesStack, {
      onMutate: () => {
        pushUndoSnapshot();
        schedulePersistSmartDoc();
      }
    });
    // Jalankan pasca-render check untuk auto-overflow bila teks panjang lalu sinkronkan QR mengambang
    requestAnimationFrame(() => {
      reflowPagination();
      refreshSmartFloatingQrOverlay();
      renderSmartRuler();
    });
  }

  function reindexPageHeaders() {
    const wrappers = [...pagesStack.querySelectorAll('.smart-page-wrapper')];
    const total = wrappers.length;
    const latestOpts = store.getLetterOptions();
    const pn = normalizePageNumbering(latestOpts.pageNumbering);
    wrappers.forEach((w, idx) => {
      const sheetEl = w.querySelector('.smart-paper-sheet');
      applySheetHeaderFooterWatermark(sheetEl, idx, latestOpts);
      const editable = w.querySelector('.smart-editable-page');
      if (editable) editable.dataset.pageIndex = String(idx);
      const qrStage = w.querySelector('.floating-qr-stage');
      if (qrStage) qrStage.dataset.qrPage = String(idx);
      const pill = w.querySelector('.smart-page-pill');
      if (pill) pill.textContent = `Halaman ${idx + 1} dari ${total}`;
      const numSlot = w.querySelector('.smart-page-number-slot');
      if (numSlot) {
        if (pn.enabled) {
          numSlot.className = `smart-page-number-slot no-edit is-${pn.position}`;
          numSlot.textContent = formatPageNumberLabel((pn.startAt || 1) + idx, pn.format);
        } else {
          numSlot.className = 'smart-page-number-slot no-edit hidden';
          numSlot.textContent = '';
        }
      }
    });
  }

  /**
   * Menyimpan posisi kursor relatif terhadap node tertentu sebelum node dipindahkan antar halaman.
   */
  function captureCaretInNode(targetNode) {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return null;
    const range = sel.getRangeAt(0);
    if (!targetNode.contains(range.startContainer)) return null;

    // Hitung offset karakter dari awal targetNode
    const preRange = document.createRange();
    preRange.selectNodeContents(targetNode);
    preRange.setEnd(range.startContainer, range.startOffset);
    return { charOffset: preRange.toString().length };
  }

  function restoreCaretInNode(targetNode, saved) {
    if (!saved || !targetNode) return;
    let remaining = saved.charOffset;
    const walker = document.createTreeWalker(targetNode, NodeFilter.SHOW_TEXT, null);
    let node;
    while ((node = walker.nextNode())) {
      const len = node.nodeValue.length;
      if (remaining <= len) {
        const sel = window.getSelection();
        const r = document.createRange();
        r.setStart(node, Math.max(0, remaining));
        r.collapse(true);
        sel.removeAllRanges();
        sel.addRange(r);
        targetNode.closest('.smart-editable-page')?.focus();
        targetNode.scrollIntoView?.({ block: 'nearest' });
        return;
      }
      remaining -= len;
    }
    const sel = window.getSelection();
    const r = document.createRange();
    if (!(targetNode.textContent || '').trim()) {
      r.setStart(targetNode, 0);
      r.collapse(true);
    } else {
      r.selectNodeContents(targetNode);
      r.collapse(false);
    }
    sel.removeAllRanges();
    sel.addRange(r);
    targetNode.closest('.smart-editable-page')?.focus();
    targetNode.scrollIntoView?.({ block: 'nearest' });
  }

  function placeCaretAtStart(el) {
    if (!el) return;
    const sel = window.getSelection();
    const range = document.createRange();
    range.selectNodeContents(el);
    range.collapse(true);
    sel.removeAllRanges();
    sel.addRange(range);
    el.focus();
  }

  function placeCaretAtEnd(el) {
    if (!el) return;
    const sel = window.getSelection();
    const range = document.createRange();
    range.selectNodeContents(el);
    range.collapse(false);
    sel.removeAllRanges();
    sel.addRange(range);
    el.focus();
  }

  /**
   * Mesin Paginasi Otomatis (Auto-Overflow & Underflow Pull ala Microsoft Word):
   * - Jika konten melebihi tinggi cetak kertas, elemen paling bawah dipindah otomatis ke halaman berikutnya.
   * - Jika ada halaman berikutnya dan ruang cukup (dan bukan manualBreak), tarik elemen teratas kembali.
   */
  function reflowPagination() {
    const initialPages = [...pagesStack.querySelectorAll('.smart-editable-page')];
    // Fast-path: hindari scan berat berulang jika tidak ada halaman overflow maupun peluang tarik ke atas
    let needsLayoutPass = false;
    for (let i = 0; i < initialPages.length; i++) {
      const p = initialPages[i];
      const maxH = p.clientHeight;
      if (maxH > 40 && p.scrollHeight > maxH + 3) {
        needsLayoutPass = true;
        break;
      }
      const nextP = initialPages[i + 1];
      if (nextP && nextP.dataset.manualBreak !== 'true' && nextP.firstElementChild) {
        needsLayoutPass = true;
        break;
      }
      if (i > 0 && !(p.innerText || '').trim() && !p.querySelector('table, img') && p.dataset.manualBreak !== 'true') {
        needsLayoutPass = true;
        break;
      }
    }
    if (!needsLayoutPass) return;

    let changed = false;
    let guard = 0;
    const maxGuard = Math.min(260, Math.max(40, initialPages.length * 3));

    while (guard < maxGuard) {
      guard++;
      let passMoved = false;
      const pageEls = [...pagesStack.querySelectorAll('.smart-editable-page')];

      for (let i = 0; i < pageEls.length; i++) {
        const curEl = pageEls[i];
        const maxH = curEl.clientHeight;
        if (!maxH || maxH < 40) continue;

        // A. OVERFLOW CHECK: apakah scrollHeight melebihi ruang kertas?
        if (curEl.scrollHeight > maxH + 3) {
          // Pastikan ada halaman i+1
          let nextEl = pageEls[i + 1];
          if (!nextEl) {
            const newWrapper = createPageDomElement(
              { id: `spage-${Date.now()}-${i + 2}`, html: '', isManualBreak: false },
              i + 1
            );
            pagesStack.appendChild(newWrapper);
            nextEl = newWrapper.querySelector('.smart-editable-page');
            // Bersihkan placeholder <p><br></p> awal di halaman baru
            if (nextEl.children.length === 1 && nextEl.firstElementChild?.tagName === 'P' && nextEl.firstElementChild.innerHTML === '<br>') {
              nextEl.innerHTML = '';
            }
          }

          if (curEl.children.length > 1) {
            const movingNode = curEl.lastElementChild;
            if ((movingNode?.tagName === 'TABLE' || movingNode?.tagName === 'UL' || movingNode?.tagName === 'OL') &&
                splitStructuredBlockTail(movingNode, curEl, nextEl)) {
              changed = true;
              passMoved = true;
              break;
            }
            const savedCaret = captureCaretInNode(movingNode);
            nextEl.insertBefore(movingNode, nextEl.firstChild);
            if (savedCaret) {
              restoreCaretInNode(movingNode, savedCaret);
            }
            changed = true;
            passMoved = true;
            break;
          } else if (curEl.firstElementChild) {
            // Kasus 1 elemen besar tunggal (misal 1 paragraf sangat panjang / 1 tabel banyak baris / list panjang)
            const splitOk = splitOversizedSingleBlock(curEl, nextEl, maxH);
            if (splitOk) {
              changed = true;
              passMoved = true;
              break;
            }
          }
        }

        // B. UNDERFLOW CHECK: tarik elemen pertama dari halaman i+1 bila bukan manualBreak
        const nextEl = pageEls[i + 1];
        if (nextEl && nextEl.dataset.manualBreak !== 'true' && nextEl.firstElementChild) {
          const candidate = nextEl.firstElementChild;
          const curSaved = captureCaretInNode(candidate);
          curEl.appendChild(candidate);
          if (curEl.scrollHeight <= maxH + 2) {
            if (curSaved) restoreCaretInNode(candidate, curSaved);
            changed = true;
            passMoved = true;
            // Jika halaman i+1 jadi kosong, hapus lembar halaman tersebut
            if (!(nextEl.innerText || '').trim() && !nextEl.querySelector('table, img')) {
              nextEl.closest('.smart-page-wrapper')?.remove();
            }
            break;
          } else {
            // Tidak muat -> kembalikan
            nextEl.insertBefore(candidate, nextEl.firstChild);
          }
        }
      }

      if (!passMoved) break;
    }

    // Hapus halaman kosong berlebih di paling belakang (kecuali sengaja ditambah via + Halaman)
    const finalPages = [...pagesStack.querySelectorAll('.smart-editable-page')];
    for (let i = finalPages.length - 1; i >= 1; i--) {
      const pEl = finalPages[i];
      const hasContent = Boolean((pEl.innerText || '').trim() || pEl.querySelector('table, img'));
      if (!hasContent && pEl.dataset.manualBreak !== 'true') {
        pEl.closest('.smart-page-wrapper')?.remove();
        changed = true;
      } else {
        break;
      }
    }

    if (changed) {
      reindexPageHeaders();
      updateStatusCounters();
      schedulePersistSmartDoc();
      refreshSmartFloatingQrOverlay();
    }
  }

  function splitStructuredBlockTail(blockEl, curEl, nextEl) {
    if (!blockEl) return false;
    if (blockEl.tagName === 'UL' || blockEl.tagName === 'OL') {
      if (blockEl.children.length <= 1) return false;
      const tag = blockEl.tagName.toLowerCase();
      let destList = nextEl.firstElementChild;
      if (!destList || destList.tagName !== blockEl.tagName || destList.dataset.splitGroup !== (blockEl.dataset.splitGroup || '')) {
        const groupId = blockEl.dataset.splitGroup || `slist-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
        blockEl.dataset.splitGroup = groupId;
        destList = document.createElement(tag);
        destList.dataset.splitGroup = groupId;
        nextEl.insertBefore(destList, nextEl.firstChild);
      }
      const lastLi = blockEl.lastElementChild;
      const caret = captureCaretInNode(lastLi);
      destList.insertBefore(lastLi, destList.firstChild);
      if (caret) restoreCaretInNode(lastLi, caret);
      return true;
    }

    if (blockEl.tagName === 'TABLE' && !blockEl.classList.contains('smart-sig-table')) {
      if (blockEl.querySelector('[rowspan]') || blockEl.classList.contains('smart-table-none')) {
        return false;
      }
      const tbody = blockEl.querySelector('tbody') || blockEl;
      const rows = [...tbody.querySelectorAll('tr')];
      if (rows.length <= 1) return false;
      const firstRowBottom = rows[0].getBoundingClientRect().top - curEl.getBoundingClientRect().top + rows[0].offsetHeight;
      if (curEl.children.length > 1 && firstRowBottom > curEl.clientHeight) {
        return false;
      }
      const groupId = blockEl.dataset.splitGroup || `stbl-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
      blockEl.dataset.splitGroup = groupId;
      let destTable = nextEl.firstElementChild;
      if (!destTable || destTable.tagName !== 'TABLE' || destTable.dataset.splitGroup !== groupId) {
        destTable = document.createElement('table');
        destTable.className = blockEl.className;
        destTable.dataset.splitGroup = groupId;
        const destBody = document.createElement('tbody');
        destTable.appendChild(destBody);
        nextEl.insertBefore(destTable, nextEl.firstChild);
      }
      const destBody = destTable.querySelector('tbody') || destTable;
      const movingRow = rows[rows.length - 1];
      const caret = captureCaretInNode(movingRow);
      destBody.insertBefore(movingRow, destBody.firstChild);
      if (caret) restoreCaretInNode(movingRow, caret);
      return true;
    }
    return false;
  }

  function splitOversizedSingleBlock(curEl, nextEl, maxH) {
    const child = curEl.firstElementChild;
    if (!child) return false;

    if (splitStructuredBlockTail(child, curEl, nextEl)) {
      return true;
    }

    if (child.tagName === 'P' || child.tagName === 'DIV') {
      const text = child.innerText || child.textContent || '';
      const words = text.split(/\s+/).filter(Boolean);
      if (words.length < 16) return false;
      const splitAt = Math.ceil(words.length * 0.65);
      const keepText = words.slice(0, splitAt).join(' ');
      const moveText = words.slice(splitAt).join(' ');
      child.textContent = keepText;
      const overflowP = document.createElement('p');
      overflowP.textContent = moveText;
      nextEl.insertBefore(overflowP, nextEl.firstChild);
      if (curEl.scrollHeight <= maxH + 2) return true;
      return true;
    }

    return false;
  }

  function scheduleReflowPagination(editableHint = null) {
    clearTimeout(reflowTimer);
    const pageCount = pagesStack.querySelectorAll('.smart-editable-page').length;
    const isOverflowing = editableHint && editableHint.clientHeight > 40 && editableHint.scrollHeight > editableHint.clientHeight + 3;
    const delay = isOverflowing ? 75 : (pageCount >= 4 ? 180 : 110);
    reflowTimer = setTimeout(() => {
      reflowPagination();
    }, delay);
  }

  function bindEditablePageEvents(editable) {
    editable.addEventListener('focus', () => {
      activePageIndex = Number(editable.dataset.pageIndex || 0);
      scheduleStatusCountersUpdate();
    });

    editable.addEventListener('keyup', () => {
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0 && editable.contains(sel.anchorNode)) {
        lastSavedRange = sel.getRangeAt(0).cloneRange();
      }
    });

    editable.addEventListener('mouseup', () => {
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0 && editable.contains(sel.anchorNode)) {
        lastSavedRange = sel.getRangeAt(0).cloneRange();
        renderSmartRuler();
      }
    });

    editable.addEventListener('input', () => {
      scheduleTypingUndoSnapshot();
      scheduleStatusCountersUpdate();
      scheduleReflowPagination(editable);
      schedulePersistSmartDoc();
    });

    editable.addEventListener('blur', () => {
      flushSmartDocNow({ syncCloud: false });
    });

    async function insertProcessedImagesIntoSmartPage(files = []) {
      const validFiles = [...files].filter(f => String(f?.type || '').startsWith('image/'));
      if (validFiles.length === 0) return false;
      pushUndoSnapshot();
      const targetEditable = editable;
      targetEditable.focus();
      const sel = window.getSelection();
      if (lastSavedRange && targetEditable.contains(lastSavedRange.startContainer)) {
        sel?.removeAllRanges();
        sel?.addRange(lastSavedRange);
      }
      for (const f of validFiles.slice(0, 4)) {
        const processed = await processEmbeddedImageSource(f, { maxDimensionPx: 1400 });
        const figHtml = `${buildDocImageFigureHtml({
          src: processed.src,
          widthCm: processed.widthCm,
          heightCm: processed.heightCm,
          alignment: 'center'
        })}<p><br></p>`;
        replaceSelectionWithHtml(figHtml);
      }
      updateStatusCounters();
      scheduleReflowPagination();
      schedulePersistSmartDoc();
      showToast('🖼️ Gambar disisipkan! Klik gambar untuk ubah ukuran, posisi & keterangan.', 'success');
      return true;
    }

    editable.addEventListener('dragover', (e) => {
      if (e.dataTransfer?.types?.includes('Files')) {
        e.preventDefault();
      }
    });

    editable.addEventListener('drop', async (e) => {
      const files = [...(e.dataTransfer?.files || [])].filter(f => String(f.type || '').startsWith('image/'));
      if (files.length > 0) {
        e.preventDefault();
        await insertProcessedImagesIntoSmartPage(files);
      }
    });

    editable.addEventListener('paste', async (e) => {
      const pastedImages = extractClipboardImageFiles(e.clipboardData);
      const html = e.clipboardData?.getData('text/html');
      const plain = e.clipboardData?.getData('text/plain');

      if (pastedImages.length > 0 && !(plain && plain.trim() && !html)) {
        e.preventDefault();
        try {
          await insertProcessedImagesIntoSmartPage(pastedImages);
        } catch (err) {
          showToast(`Gagal menempel gambar: ${err.message}`, 'error');
        }
        return;
      }
      if ((pastePlainTextMode || e.shiftKey) && plain) {
        e.preventDefault();
        pushUndoSnapshot();
        const paragraphs = plain
          .split(/\r?\n\s*\r?\n/)
          .map(p => `<p>${escapeHtmlText(p.trim()).replace(/\r?\n/g, '<br>')}</p>`)
          .join('');
        replaceSelectionWithHtml(paragraphs);
        scheduleReflowPagination();
        schedulePersistSmartDoc();
        return;
      }
      if (html) {
        e.preventDefault();
        pushUndoSnapshot();
        const sanitized = sanitizePastedWordHtml(html);
        replaceSelectionWithHtml(sanitized);
        scheduleReflowPagination();
        schedulePersistSmartDoc();
        showToast('✨ Format tempelan dirapikan otomatis ke gaya standar surat.', 'info');
      } else if (plain) {
        e.preventDefault();
        pushUndoSnapshot();
        const paragraphs = plain
          .split(/\r?\n\s*\r?\n/)
          .map(p => `<p>${escapeHtmlText(p.trim()).replace(/\r?\n/g, '<br>')}</p>`)
          .join('');
        replaceSelectionWithHtml(paragraphs);
        scheduleReflowPagination();
        schedulePersistSmartDoc();
      }
    });

    editable.addEventListener('keydown', (e) => {
      // Ctrl+Enter -> Tambah Halaman Baru (Page Break seperti MS Word)
      if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
        e.preventDefault();
        insertManualPageBreakAtSelection(editable);
        return;
      }

      // Tab di dalam tabel / paragraf
      if (e.key === 'Tab') {
        const sel = window.getSelection();
        const td = sel?.anchorNode?.parentElement?.closest('td, th');
        if (td) {
          const table = td.closest('table');
          const allCells = table ? [...table.querySelectorAll('td, th')] : [];
          const curIdx = allCells.indexOf(td);
          if (curIdx >= 0) {
            e.preventDefault();
            const targetCell = e.shiftKey ? allCells[curIdx - 1] : allCells[curIdx + 1];
            if (targetCell) {
              placeCaretAtEnd(targetCell);
            } else if (!e.shiftKey && table && !table.classList.contains('smart-sig-table')) {
              const lastTr = td.closest('tr');
              const addedRow = insertRowRelative?.(table, lastTr, 'below');
              const firstNewCell = addedRow?.querySelector('td, th');
              if (firstNewCell) placeCaretAtStart(firstNewCell);
            }
          }
          return;
        }
        e.preventDefault();
        if (e.shiftKey) {
          const anchor = window.getSelection()?.anchorNode;
          const blk = (anchor?.nodeType === 1 ? anchor : anchor?.parentElement)?.closest('p, div, li');
          if (blk && pagesStack.contains(blk)) {
            const curInd = cssLenToCm(blk.style?.textIndent || '0', 0);
            const nextInd = Math.max(0, Number((curInd - 0.5).toFixed(1)));
            blk.style.textIndent = nextInd > 0 ? `${nextInd}cm` : '';
          }
        } else {
          replaceSelectionWithText('\u00A0\u00A0\u00A0\u00A0');
        }
        schedulePersistSmartDoc();
        return;
      }

      // Backspace di awal halaman > 0 -> gabungkan kembali dengan halaman sebelumnya
      if (e.key === 'Backspace') {
        const curIdx = Number(editable.dataset.pageIndex || 0);
        if (curIdx > 0 && isCaretAtStartOfElement(editable)) {
          e.preventDefault();
          const wrappers = [...pagesStack.querySelectorAll('.smart-page-wrapper')];
          const prevEditable = wrappers[curIdx - 1]?.querySelector('.smart-editable-page');
          if (prevEditable) {
            pushUndoSnapshot();
            editable.dataset.manualBreak = 'false';
            const isEmpty = !(editable.innerText || '').trim() && !editable.querySelector('table, img');
            if (isEmpty) {
              editable.closest('.smart-page-wrapper')?.remove();
              placeCaretAtEnd(prevEditable);
            } else {
              const prevEnd = prevEditable.lastElementChild || prevEditable;
              while (editable.firstChild) {
                prevEditable.appendChild(editable.firstChild);
              }
              editable.closest('.smart-page-wrapper')?.remove();
              placeCaretAtEnd(prevEnd);
            }
            reindexPageHeaders();
            scheduleReflowPagination();
            schedulePersistSmartDoc();
          }
        }
      }
    });
  }

  function isCaretAtStartOfElement(containerEl) {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || !sel.isCollapsed) return false;
    const range = sel.getRangeAt(0);
    if (!containerEl.contains(range.startContainer)) return false;
    const pre = document.createRange();
    pre.selectNodeContents(containerEl);
    pre.setEnd(range.startContainer, range.startOffset);
    return pre.toString().length === 0;
  }

  /**
   * Memecah halaman aktif tepat pada posisi kursor (atau menambah halaman baru kosong di belakang).
   */
  function insertManualPageBreakAtSelection(targetEditable = null) {
    pushUndoSnapshot();
    const wrappers = [...pagesStack.querySelectorAll('.smart-page-wrapper')];
    const activeEditable =
      targetEditable ||
      wrappers[activePageIndex]?.querySelector('.smart-editable-page') ||
      wrappers[wrappers.length - 1]?.querySelector('.smart-editable-page');

    if (!activeEditable) return;
    const curWrapper = activeEditable.closest('.smart-page-wrapper');
    const curIdx = wrappers.indexOf(curWrapper);

    let trailingHtml = '<p><br></p>';
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0 && activeEditable.contains(sel.anchorNode)) {
      const range = sel.getRangeAt(0);
      const afterRange = document.createRange();
      afterRange.setStart(range.endContainer, range.endOffset);
      const endTarget = activeEditable.lastChild || activeEditable;
      if (endTarget.nodeType === 3) {
        afterRange.setEnd(endTarget, endTarget.nodeValue.length);
      } else {
        afterRange.setEndAfter(endTarget);
      }
      const frag = afterRange.extractContents();
      const tmp = document.createElement('div');
      tmp.appendChild(frag);
      const extractedHtml = tmp.innerHTML.trim();
      if (extractedHtml) {
        trailingHtml = extractedHtml;
      }
    }

    const newPageData = {
      id: `spage-${Date.now()}-${curIdx + 2}`,
      html: trailingHtml,
      isManualBreak: true
    };
    const newWrapper = createPageDomElement(newPageData, curIdx + 1);
    curWrapper.after(newWrapper);
    reindexPageHeaders();
    updateStatusCounters();
    schedulePersistSmartDoc();

    const newEditable = newWrapper.querySelector('.smart-editable-page');
    if (newEditable) {
      placeCaretAtStart(newEditable);
      newWrapper.scrollIntoView({ behavior: 'smooth', block: 'start' });
    }
    showToast(`Halaman ${curIdx + 2} ditambahkan.`, 'info');
  }

  function sanitizePastedWordHtml(rawHtml = '') {
    const preCleaned = sanitizePastedHtml(rawHtml);
    if (typeof DOMParser === 'undefined') return preCleaned;
    const doc = new DOMParser().parseFromString(preCleaned, 'text/html');
    const allowedTags = new Set([
      'p', 'div', 'br', 'hr', 'h1', 'h2', 'h3', 'h4', 'blockquote', 'figure', 'figcaption', 'img',
      'b', 'strong', 'i', 'em', 'u', 's', 'strike', 'del', 'mark', 'sub', 'sup', 'a',
      'ul', 'ol', 'li', 'table', 'colgroup', 'col', 'thead', 'tbody', 'tr', 'th', 'td', 'span'
    ]);

    const cleanNode = (node) => {
      if (node.nodeType === 3) return document.createTextNode(node.nodeValue);
      if (node.nodeType !== 1) return document.createTextNode('');
      const tag = node.tagName.toLowerCase();
      if (['script', 'style', 'meta', 'link', 'xml', 'o:p', 'iframe', 'object', 'embed', 'svg', 'math'].includes(tag)) {
        return document.createTextNode('');
      }
      if (!allowedTags.has(tag)) {
        const frag = document.createDocumentFragment();
        [...node.childNodes].forEach(c => frag.appendChild(cleanNode(c)));
        return frag;
      }
      if (tag === 'img') {
        const src = sanitizeSafeUrl(node.getAttribute('src') || '', 'src');
        if (!src) return document.createTextNode('');
        const wrap = document.createElement('div');
        wrap.innerHTML = buildDocImageFigureHtml({
          src,
          widthCm: parseFloat(node.getAttribute('data-width-cm') || '9') || 9.0,
          alignment: 'center'
        });
        return wrap.firstElementChild || document.createTextNode('');
      }
      if (tag === 'hr') {
        const hrEl = document.createElement('hr');
        hrEl.className = 'doc-divider-line';
        return hrEl;
      }
      if (tag === 'span') {
        const keepStyle = [];
        if (node.style?.color) keepStyle.push(`color: ${node.style.color}`);
        if (node.style?.backgroundColor && node.style.backgroundColor !== 'transparent') {
          keepStyle.push(`background-color: ${node.style.backgroundColor}`);
        }
        if (node.style?.fontWeight && /^(bold|[789]00)$/i.test(node.style.fontWeight)) {
          keepStyle.push(`font-weight: bold`);
        }
        if (node.style?.fontStyle === 'italic') {
          keepStyle.push(`font-style: italic`);
        }
        if (keepStyle.length === 0) {
          const frag = document.createDocumentFragment();
          [...node.childNodes].forEach(c => frag.appendChild(cleanNode(c)));
          return frag;
        }
        const spanEl = document.createElement('span');
        spanEl.setAttribute('style', keepStyle.join('; '));
        [...node.childNodes].forEach(c => spanEl.appendChild(cleanNode(c)));
        return spanEl;
      }
      if (tag === 'div') {
        const hasBlockKids = [...node.childNodes].some(
          c => c.nodeType === 1 && /^(p|div|table|ul|ol|h[1-6]|figure|blockquote|hr)$/i.test(c.tagName)
        );
        if (hasBlockKids) {
          const frag = document.createDocumentFragment();
          [...node.childNodes].forEach(c => frag.appendChild(cleanNode(c)));
          return frag;
        }
      }
      const el = document.createElement(tag === 'div' ? 'p' : tag);
      const align = node.style?.textAlign;
      if (align && ['left', 'center', 'right', 'justify'].includes(align)) {
        el.style.textAlign = align;
      }
      if (tag === 'blockquote') {
        el.className = 'doc-callout-box';
      }
      if (tag === 'td' || tag === 'th') {
        const cs = parseInt(node.getAttribute('colspan') || '1', 10);
        const rs = parseInt(node.getAttribute('rowspan') || '1', 10);
        if (cs > 1) el.setAttribute('colspan', String(cs));
        if (rs > 1) el.setAttribute('rowspan', String(rs));
        const va = node.style?.verticalAlign;
        if (va && ['top', 'middle', 'bottom'].includes(va)) {
          el.style.verticalAlign = va;
        }
      }
      if (tag === 'col' && node.style?.width) {
        el.style.width = node.style.width;
      }
      if (tag === 'table') el.className = 'smart-word-table';
      [...node.childNodes].forEach(c => el.appendChild(cleanNode(c)));
      return el;
    };

    const out = document.createElement('div');
    [...doc.body.childNodes].forEach(c => out.appendChild(cleanNode(c)));
    return sanitizeDocumentHtml(out.innerHTML, { mode: 'document' });
  }

  // Render halaman awal
  renderAllSmartPages(smartDoc.pages);
  if (typeof window !== 'undefined' && window.innerWidth <= 860 && !store.getState().zoomUserAdjusted) {
    requestAnimationFrame(() => {
      const deskInitEl = container.querySelector('#smart-word-desk');
      if (!deskInitEl?.isConnected) return;
      const fitZoom = computeSmartResponsiveFitZoom(deskInitEl, pagesStack);
      if (Math.abs(currentZoom - fitZoom) >= 0.01) {
        currentZoom = fitZoom;
        applyZoom({ fromUser: false });
      }
    });
  }

  // =========================================================================
  // TOOLBAR FORMATTING, RIBBON & MODALS HANDLERS
  // =========================================================================

  const tableCtxBar = container.querySelector('#sm-table-context-bar');
  const smartTableTools = attachAdvancedTableController({
    container,
    scopeEl: pagesStack,
    barEl: tableCtxBar,
    prefix: 'sm',
    editorMode: 'smart',
    tableSelector: '.smart-editable-page table',
    excludeTableSelector: '.smart-sig-table',
    getTableUnitEl: (tbl) => tbl,
    onBeforeMutate: () => pushUndoSnapshot(),
    onAfterMutate: () => {
      updateStatusCounters();
      scheduleReflowPagination();
      schedulePersistSmartDoc();
    },
    onDeleteTable: (tbl) => {
      tbl.remove();
    }
  });
  const clearTableCellSelection = () => smartTableTools.clearSelection();
  const updateTableContextBar = (cellEl) => smartTableTools.updateForCell(cellEl);

  // Hubungkan Move Handle (panah 4-arah pojok kiri atas), Resize Cursor (col/row), & Drag Boundary MS Word
  const smartDeskEl = container.querySelector('#smart-word-desk');
  const smartTableInteraction = attachInteractiveTables({
    deskEl: smartDeskEl,
    tableSelector: '.smart-editable-page table',
    excludeTableSelector: '.smart-sig-table',
    getMoveUnitEl: (tbl) => tbl,
    getDropTargets: (draggedTbl) =>
      [...pagesStack.querySelectorAll('.smart-editable-page > *')].filter(
        el => el !== draggedTbl && !draggedTbl.contains(el)
      ),
    performMove: (unitEl, targetEl, position) => {
      unitEl.removeAttribute('data-split-group');
      targetEl.insertAdjacentElement(position === 'before' ? 'beforebegin' : 'afterend', unitEl);
    },
    onSelectWholeTable: (tbl) => {
      const firstCell = tbl.querySelector('th, td');
      if (firstCell) updateTableContextBar(firstCell);
      showToast('Seluruh isi tabel dipilih — klik & seret ikon panah 4-arah untuk memindahkan, Ctrl+C salin, atau Delete hapus.', 'info');
    },
    onBeforeMutate: () => pushUndoSnapshot(),
    onMutate: (kind) => {
      if (kind === 'move' || kind === 'delete-table') clearTableCellSelection();
      if (kind === 'delete-table') updateTableContextBar(null);
      updateStatusCounters();
      scheduleReflowPagination();
      schedulePersistSmartDoc();
    }
  });

  function getSelectedBlocksInEditable(editableEl, range) {
    const out = [];
    if (!editableEl || !range) return out;
    const candidates = [...editableEl.querySelectorAll('p, div, h1, h2, h3, h4, li, blockquote')];
    for (const node of candidates) {
      if (node.classList?.contains('smart-editable-page')) continue;
      if (node.contains(range.commonAncestorContainer) || range.intersectsNode(node)) {
        if (!out.some(existing => existing.contains(node) || node.contains(existing))) {
          out.push(node);
        }
      }
    }
    if (out.length === 0) {
      const nearest = (range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement)
        ?.closest('p, div, h1, h2, h3, h4, li, blockquote');
      if (nearest && nearest !== editableEl && editableEl.contains(nearest)) {
        out.push(nearest);
      }
    }
    return out;
  }

  function applyModernSmartCommand(cmd, value, targetEditable) {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return false;
    const range = sel.getRangeAt(0);

    if (cmd === 'insertHTML') {
      return replaceSelectionWithHtml(value);
    }
    if (cmd === 'insertText') {
      return replaceSelectionWithText(value);
    }

    const alignMap = {
      justifyLeft: 'left',
      justifyCenter: 'center',
      justifyRight: 'right',
      justifyFull: 'justify'
    };
    if (alignMap[cmd]) {
      const blocks = getSelectedBlocksInEditable(targetEditable, range);
      if (blocks.length > 0) {
        blocks.forEach(b => { b.style.textAlign = alignMap[cmd]; });
        return true;
      }
    }

    if (cmd === 'indent' || cmd === 'outdent') {
      const blocks = getSelectedBlocksInEditable(targetEditable, range);
      if (blocks.length > 0) {
        blocks.forEach((b) => {
          const curCm = cssLenToCm(b.style.marginLeft || '0', 0);
          const nextCm = Math.max(0, Math.min(8, Number((curCm + (cmd === 'indent' ? 0.5 : -0.5)).toFixed(2))));
          b.style.marginLeft = nextCm > 0 ? `${nextCm}cm` : '';
        });
        return true;
      }
    }

    if (cmd === 'formatBlock' && value) {
      const tag = String(value).replace(/[<>]/g, '').toLowerCase();
      if (['p', 'h1', 'h2', 'h3', 'h4', 'blockquote'].includes(tag)) {
        const blocks = getSelectedBlocksInEditable(targetEditable, range);
        if (blocks.length > 0) {
          blocks.forEach((b) => {
            if (b.tagName.toLowerCase() === tag) return;
            const rep = document.createElement(tag);
            if (tag === 'blockquote') rep.className = 'doc-callout-box';
            if (b.style?.cssText) rep.style.cssText = b.style.cssText;
            while (b.firstChild) rep.appendChild(b.firstChild);
            b.replaceWith(rep);
          });
          return true;
        }
      }
    }

    if (!sel.isCollapsed) {
      const styleMap = {
        bold: ['fontWeight', 'bold', '<strong>'],
        italic: ['fontStyle', 'italic', '<em>'],
        underline: ['textDecoration', 'underline', '<u>'],
        strikeThrough: ['textDecoration', 'line-through', '<s>'],
        foreColor: ['color', value, ''],
        hiliteColor: ['backgroundColor', value, ''],
        backColor: ['backgroundColor', value, ''],
        fontName: ['fontFamily', value, '']
      };
      if (cmd === 'createLink' && value) {
        const a = document.createElement('a');
        a.href = String(value);
        a.target = '_blank';
        a.rel = 'noopener noreferrer';
        a.appendChild(range.extractContents());
        range.insertNode(a);
        const nr = document.createRange();
        nr.selectNodeContents(a);
        sel.removeAllRanges();
        sel.addRange(nr);
        lastSavedRange = nr.cloneRange();
        return true;
      }
      if (cmd === 'removeFormat') {
        const frag = range.extractContents();
        frag.querySelectorAll?.('b, strong, i, em, u, s, strike, span, font').forEach((el) => {
          const parent = el.parentNode;
          while (el.firstChild) parent.insertBefore(el.firstChild, el);
          parent.removeChild(el);
        });
        range.insertNode(frag);
        return true;
      }
      if (styleMap[cmd]) {
        const [cssProp, cssVal] = styleMap[cmd];
        if (!cssVal) return false;
        const ancestorEl = (range.commonAncestorContainer.nodeType === 1
          ? range.commonAncestorContainer
          : range.commonAncestorContainer.parentElement)?.closest('span, strong, b, em, i, u, s');
        if (ancestorEl && targetEditable?.contains(ancestorEl) && ancestorEl.textContent === sel.toString()) {
          const curVal = ancestorEl.style?.[cssProp] || '';
          const shouldToggleOff =
            (cmd === 'bold' && (curVal === 'bold' || curVal === '700' || /^(B|STRONG)$/.test(ancestorEl.tagName))) ||
            (cmd === 'italic' && (curVal === 'italic' || /^(I|EM)$/.test(ancestorEl.tagName))) ||
            (cmd === 'underline' && (curVal.includes('underline') || ancestorEl.tagName === 'U')) ||
            (cmd === 'strikeThrough' && (curVal.includes('line-through') || /^(S|STRIKE)$/.test(ancestorEl.tagName)));
          if (shouldToggleOff) {
            if (ancestorEl.tagName === 'SPAN') {
              ancestorEl.style[cssProp] = '';
              return true;
            }
          }
        }
        const span = document.createElement('span');
        span.style[cssProp] = cssVal;
        span.appendChild(range.extractContents());
        range.insertNode(span);
        const nr = document.createRange();
        nr.selectNodeContents(span);
        sel.removeAllRanges();
        sel.addRange(nr);
        lastSavedRange = nr.cloneRange();
        return true;
      }
    }
    return false;
  }

  function execSmartCommand(cmd, value = null) {
    const wrappers = [...pagesStack.querySelectorAll('.smart-page-wrapper')];
    const targetEditable = wrappers[activePageIndex]?.querySelector('.smart-editable-page')
      || wrappers[0]?.querySelector('.smart-editable-page');
    if (targetEditable && lastSavedRange && targetEditable.contains(lastSavedRange.startContainer)) {
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(lastSavedRange);
    } else if (targetEditable) {
      targetEditable.focus();
    }

    pushUndoSnapshot();
    const handled = applyModernSmartCommand(cmd, value, targetEditable);
    if (!handled && typeof document.execCommand === 'function') {
      document.execCommand(cmd, false, value);
    }
    updateStatusCounters();
    scheduleReflowPagination(targetEditable);
    schedulePersistSmartDoc();
  }

  container.querySelectorAll('[data-cmd]').forEach((btn) => {
    btn.addEventListener('mousedown', (e) => e.preventDefault());
    btn.addEventListener('click', () => {
      const cmd = btn.dataset.cmd;
      execSmartCommand(cmd);
    });
  });

  function syncSmartRibbonFromOptions(nextOpts = {}) {
    const o = normalizePageSetupOptions(nextOpts, store.getLetterOptions());
    const pSel = container.querySelector('#smart-paper-select');
    if (pSel) pSel.value = o.paperSize;
    const oSel = container.querySelector('#smart-orientation-select');
    if (oSel) oSel.value = o.orientation;
    const fSel = container.querySelector('#smart-font-family');
    if (fSel) {
      if (![...fSel.options].some(opt => opt.value === o.fontFamily)) {
        const optEl = document.createElement('option');
        optEl.value = o.fontFamily;
        optEl.textContent = o.fontFamily;
        fSel.appendChild(optEl);
      }
      fSel.value = o.fontFamily;
    }
    const szSel = container.querySelector('#smart-font-size');
    if (szSel) {
      if (![...szSel.options].some(opt => opt.value === String(o.fontSize))) {
        const optEl = document.createElement('option');
        optEl.value = String(o.fontSize);
        optEl.textContent = String(o.fontSize);
        szSel.appendChild(optEl);
      }
      szSel.value = String(o.fontSize);
    }
    const lsSel = container.querySelector('#smart-line-spacing');
    if (lsSel) lsSel.value = String(o.lineSpacing);
    renderWordHeaderToggleButton(o.showKop !== false);
  }

  // Block Style (Normal / H1 / H2 / H3)
  container.querySelector('#smart-block-style')?.addEventListener('change', (e) => {
    execSmartCommand('formatBlock', `<${e.target.value}>`);
  });

  // Jenis Penomoran Daftar Lengkap Word (1,2,3 / a,b,c / A,B,C / i,ii,iii / I,II,III / Bullet)
  container.querySelector('#smart-list-style-select')?.addEventListener('change', (e) => {
    const val = e.target.value;
    if (!val) return;
    const spec = getListStyleSpec(val, true);
    const wrappers = [...pagesStack.querySelectorAll('.smart-page-wrapper')];
    const targetEditable = wrappers[activePageIndex]?.querySelector('.smart-editable-page')
      || wrappers[0]?.querySelector('.smart-editable-page');
    if (targetEditable && lastSavedRange && targetEditable.contains(lastSavedRange.startContainer)) {
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(lastSavedRange);
    } else if (targetEditable) {
      targetEditable.focus();
    }

    pushUndoSnapshot();
    const sel = window.getSelection();
    let listEl = (sel?.anchorNode?.nodeType === 1 ? sel.anchorNode : sel?.anchorNode?.parentElement)?.closest('ol, ul');
    if (!listEl || !pagesStack.contains(listEl)) {
      document.execCommand(spec.htmlTag === 'ul' ? 'insertUnorderedList' : 'insertOrderedList', false, null);
      const afterSel = window.getSelection();
      listEl = (afterSel?.anchorNode?.nodeType === 1 ? afterSel.anchorNode : afterSel?.anchorNode?.parentElement)?.closest('ol, ul');
    }
    if (listEl && pagesStack.contains(listEl)) {
      if (listEl.tagName.toLowerCase() !== spec.htmlTag) {
        const replacement = document.createElement(spec.htmlTag);
        while (listEl.firstChild) replacement.appendChild(listEl.firstChild);
        listEl.replaceWith(replacement);
        listEl = replacement;
      }
      listEl.setAttribute('data-list-style', spec.key);
      listEl.style.listStyleType = spec.cssType;
      if (spec.htmlType) listEl.setAttribute('type', spec.htmlType);
      else listEl.removeAttribute('type');
    }
    e.target.value = '';
    updateStatusCounters();
    scheduleReflowPagination();
    schedulePersistSmartDoc();
  });

  // Font & Typography Options
  container.querySelector('#smart-paper-select')?.addEventListener('change', (e) => {
    store.updateLetterOptions({ paperSize: e.target.value });
    syncGlobalPrintPageStyle(store.getLetterOptions());
    renderAllSmartPages(collectLivePagesData());
    showToast(`Ukuran kertas diatur ke ${PAPER_LABELS[e.target.value] || e.target.value.toUpperCase()}`, 'info');
  });

  container.querySelector('#smart-orientation-select')?.addEventListener('change', (e) => {
    store.updateLetterOptions({ orientation: e.target.value });
    syncGlobalPrintPageStyle(store.getLetterOptions());
    renderAllSmartPages(collectLivePagesData());
  });

  container.querySelector('#smart-font-family')?.addEventListener('change', (e) => {
    store.updateLetterOptions({ fontFamily: e.target.value });
    renderAllSmartPages(collectLivePagesData());
  });

  container.querySelector('#smart-font-size')?.addEventListener('change', (e) => {
    store.updateLetterOptions({ fontSize: e.target.value });
    renderAllSmartPages(collectLivePagesData());
  });

  container.querySelector('#smart-line-spacing')?.addEventListener('change', (e) => {
    store.updateLetterOptions({ lineSpacing: e.target.value });
    renderAllSmartPages(collectLivePagesData());
  });

  container.querySelector('#smart-btn-font-up')?.addEventListener('click', () => {
    const sel = container.querySelector('#smart-font-size');
    const nextIdx = Math.min(sel.selectedIndex + 1, sel.options.length - 1);
    sel.selectedIndex = nextIdx;
    store.updateLetterOptions({ fontSize: sel.value });
    renderAllSmartPages(collectLivePagesData());
  });

  container.querySelector('#smart-btn-font-down')?.addEventListener('click', () => {
    const sel = container.querySelector('#smart-font-size');
    const prevIdx = Math.max(sel.selectedIndex - 1, 0);
    sel.selectedIndex = prevIdx;
    store.updateLetterOptions({ fontSize: sel.value });
    renderAllSmartPages(collectLivePagesData());
  });

  // Change Case siklus: UPPER -> lower -> Title Case
  let caseStep = 0;
  container.querySelector('#smart-btn-change-case')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#smart-btn-change-case')?.addEventListener('click', () => {
    const sel = window.getSelection();
    if (!sel || sel.isCollapsed) {
      showToast('Sorot terlebih dahulu kata atau kalimat yang ingin diubah huruf kapitalnya.', 'info');
      return;
    }
    const text = sel.toString();
    caseStep = (caseStep + 1) % 3;
    let replaced = text;
    if (caseStep === 1) replaced = text.toUpperCase();
    else if (caseStep === 2) replaced = text.toLowerCase();
    else replaced = text.replace(/\w\S*/g, w => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase());
    pushUndoSnapshot();
    replaceSelectionWithText(replaced);
    updateStatusCounters();
    schedulePersistSmartDoc();
  });

  let copiedFormatStyle = null;
  const painterBtn = container.querySelector('#smart-btn-format-painter');
  painterBtn?.addEventListener('mousedown', e => e.preventDefault());
  painterBtn?.addEventListener('click', () => {
    if (copiedFormatStyle) {
      copiedFormatStyle = null;
      painterBtn.classList.remove('active');
      pagesStack.classList.remove('is-format-painter-cursor');
      showToast('Mode Sapu Format dimatikan.', 'info');
      return;
    }
    const sel = window.getSelection();
    const anchorEl = sel?.anchorNode?.nodeType === 1 ? sel.anchorNode : sel?.anchorNode?.parentElement;
    if (!anchorEl || !pagesStack.contains(anchorEl)) {
      showToast('Klik atau blok dulu teks sumber yang ingin disalin formatnya.', 'warning');
      return;
    }
    const cs = window.getComputedStyle(anchorEl);
    copiedFormatStyle = {
      bold: Number(cs.fontWeight) >= 600 || cs.fontWeight === 'bold',
      italic: cs.fontStyle === 'italic',
      underline: cs.textDecorationLine?.includes('underline'),
      color: cs.color,
      fontSize: cs.fontSize,
      fontFamily: cs.fontFamily
    };
    painterBtn.classList.add('active');
    pagesStack.classList.add('is-format-painter-cursor');
    showToast('🖌️ Format teks disalin! Sekarang blok/sorot teks tujuan.', 'info');
  });

  pagesStack.addEventListener('mouseup', () => {
    if (!copiedFormatStyle) return;
    const sel = window.getSelection();
    if (!sel || sel.isCollapsed || !pagesStack.contains(sel.anchorNode)) return;
    pushUndoSnapshot();
    const span = document.createElement('span');
    span.style.fontWeight = copiedFormatStyle.bold ? 'bold' : 'normal';
    span.style.fontStyle = copiedFormatStyle.italic ? 'italic' : 'normal';
    if (copiedFormatStyle.underline) span.style.textDecoration = 'underline';
    if (copiedFormatStyle.color) span.style.color = copiedFormatStyle.color;
    if (copiedFormatStyle.fontSize) span.style.fontSize = copiedFormatStyle.fontSize;
    if (copiedFormatStyle.fontFamily) span.style.fontFamily = copiedFormatStyle.fontFamily;
    try {
      const range = sel.getRangeAt(0);
      const frag = range.extractContents();
      span.appendChild(frag);
      range.insertNode(span);
      sel.removeAllRanges();
    } catch {
      replaceSelectionWithHtml(`<span style="font-family:${escapeHtmlText(copiedFormatStyle.fontFamily || 'Times New Roman')}">${escapeHtmlText(sel.toString())}</span>`);
    }
    copiedFormatStyle = null;
    painterBtn?.classList.remove('active');
    pagesStack.classList.remove('is-format-painter-cursor');
    scheduleReflowPagination();
    schedulePersistSmartDoc();
    showToast('✓ Format berhasil disapukan ke teks tujuan!', 'success');
  });

  container.querySelector('#smart-btn-clear-fmt')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#smart-btn-clear-fmt')?.addEventListener('click', () => execSmartCommand('removeFormat'));

  container.querySelector('#smart-highlight-color')?.addEventListener('input', (e) => {
    execSmartCommand('hiliteColor', e.target.value);
  });

  container.querySelector('#smart-text-color')?.addEventListener('input', (e) => {
    execSmartCommand('foreColor', e.target.value);
  });

  container.querySelector('#smart-btn-pilcrow')?.addEventListener('click', (e) => {
    showFormattingMarks = !showFormattingMarks;
    pagesStack.classList.toggle('smart-show-marks', showFormattingMarks);
    e.currentTarget.classList.toggle('active', showFormattingMarks);
  });

  container.querySelector('#smart-btn-shading')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#smart-btn-shading')?.addEventListener('click', () => {
    execSmartCommand('hiliteColor', '#f1f5f9');
  });

  // Inden Paragraf & Spasi Antar Paragraf Popover (Fixed-position portal di depan kanvas)
  const paraFmtBtn = container.querySelector('#smart-btn-para-format');
  const paraFmtPop = container.querySelector('#smart-para-format-popover');
  paraFmtBtn?.addEventListener('mousedown', e => e.preventDefault());
  paraFmtBtn?.addEventListener('click', (e) => {
    e.stopPropagation();
    if (paraFmtPop) toggleFixedRibbonPopover(paraFmtBtn, paraFmtPop);
  });
  const getActiveSmartParagraphEl = () => {
    const sel = window.getSelection();
    const anchor = (lastSavedRange && pagesStack.contains(lastSavedRange.startContainer))
      ? lastSavedRange.startContainer
      : sel?.anchorNode;
    const el = anchor?.nodeType === 1 ? anchor : anchor?.parentElement;
    return el?.closest?.('.smart-editable-page p, .smart-editable-page div, .smart-editable-page li') || null;
  };
  paraFmtPop?.querySelectorAll('[data-first-indent]').forEach((item) => {
    item.addEventListener('mousedown', e => e.preventDefault());
    item.addEventListener('click', () => {
      const pEl = getActiveSmartParagraphEl();
      const cm = Number(item.dataset.firstIndent || 0);
      if (!pEl) {
        showToast('Klik dulu paragraf yang ingin diberi inden baris pertama.', 'info');
      } else {
        pushUndoSnapshot();
        pEl.style.textIndent = cm > 0 ? `${cm}cm` : '0cm';
        scheduleReflowPagination();
        schedulePersistSmartDoc();
      }
      closeFixedRibbonPopover(paraFmtPop);
    });
  });
  paraFmtPop?.querySelectorAll('[data-left-indent]').forEach((item) => {
    item.addEventListener('mousedown', e => e.preventDefault());
    item.addEventListener('click', () => {
      const pEl = getActiveSmartParagraphEl();
      const cm = Number(item.dataset.leftIndent || 0);
      if (!pEl) {
        showToast('Klik dulu paragraf yang ingin digeser inden kirinya.', 'info');
      } else {
        pushUndoSnapshot();
        pEl.style.paddingLeft = cm > 0 ? `${cm}cm` : '0cm';
        scheduleReflowPagination();
        schedulePersistSmartDoc();
      }
      closeFixedRibbonPopover(paraFmtPop);
    });
  });
  paraFmtPop?.querySelectorAll('[data-para-spacing]').forEach((item) => {
    item.addEventListener('click', () => {
      const pt = item.dataset.paraSpacing || '6';
      store.updateLetterOptions({ paragraphSpacing: pt });
      closeFixedRibbonPopover(paraFmtPop);
      renderAllSmartPages(collectLivePagesData());
      showToast(`Jarak antar paragraf diatur ke ${pt} pt.`, 'success');
    });
  });

  // Margin Popover (Fixed-position portal agar tampil penuh di depan kanvas & bisa diklik)
  const marginBtn = container.querySelector('#smart-btn-margin-menu');
  const marginPop = container.querySelector('#smart-margin-popover');
  const syncSmartMarginInputs = () => {
    if (!marginPop) return;
    const m = store.getLetterOptions().margins || { top: 2.0, right: 2.0, bottom: 2.0, left: 2.5 };
    const setVal = (sel, v) => { const el = marginPop.querySelector(sel); if (el) el.value = String(v); };
    setVal('#smart-m-top', m.top);
    setVal('#smart-m-right', m.right);
    setVal('#smart-m-bottom', m.bottom);
    setVal('#smart-m-left', m.left);
  };
  marginBtn?.addEventListener('click', (e) => {
    e.stopPropagation();
    if (!marginPop) return;
    syncSmartMarginInputs();
    toggleFixedRibbonPopover(marginBtn, marginPop);
  });
  marginPop?.querySelectorAll('[data-margin]').forEach((item) => {
    item.addEventListener('click', (e) => {
      e.stopPropagation();
      const [top, right, bottom, left] = item.dataset.margin.split(',').map(Number);
      store.updateLetterOptions({ margins: { top, right, bottom, left } });
      syncGlobalPrintPageStyle(store.getLetterOptions());
      closeFixedRibbonPopover(marginPop);
      renderAllSmartPages(collectLivePagesData());
      showToast(`Margin halaman diterapkan (Kiri ${left} cm, Atas/Kanan/Bawah ${top}/${right}/${bottom} cm).`, 'success');
    });
  });
  marginPop?.querySelector('#smart-btn-apply-custom-margin')?.addEventListener('click', (e) => {
    e.stopPropagation();
    const readNum = (sel, fb) => {
      const n = parseFloat(marginPop.querySelector(sel)?.value);
      return Number.isFinite(n) && n >= 0.3 && n <= 10 ? n : fb;
    };
    const top = readNum('#smart-m-top', 2.0);
    const right = readNum('#smart-m-right', 2.0);
    const bottom = readNum('#smart-m-bottom', 2.0);
    const left = readNum('#smart-m-left', 2.5);
    store.updateLetterOptions({ margins: { top, right, bottom, left } });
    syncGlobalPrintPageStyle(store.getLetterOptions());
    closeFixedRibbonPopover(marginPop);
    renderAllSmartPages(collectLivePagesData());
    showToast(`Margin kustom diterapkan (Kiri ${left}, Kanan ${right}, Atas ${top}, Bawah ${bottom} cm).`, 'success');
  });

  // + Halaman (Page Break)
  container.querySelector('#smart-btn-add-page')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#smart-btn-add-page')?.addEventListener('click', () => insertManualPageBreakAtSelection());

  // Toggle Tampil / Sembunyi Barcode QR Mengambang di Kanvas
  container.querySelector('#smart-btn-toggle-qr-canvas')?.addEventListener('click', () => {
    const latestSmart = store.getState().smartDocument || {};
    const stages = [...pagesStack.querySelectorAll('.floating-qr-stage')];
    const current = latestSmart.qrPlacement
      ? normalizeQrPlacement(latestSmart.qrPlacement, Math.max(1, stages.length))
      : findPreferredSignatureQrPlacement(getActiveSmartDocModel(), Math.max(1, stages.length));
    const next = { ...current, visibleOnCanvas: !(current.visibleOnCanvas !== false) };
    store.setActiveQrPlacement(next, 'smart');
    refreshSmartFloatingQrOverlay();
    showToast(
      next.visibleOnCanvas
        ? '▣ Barcode QR ditampilkan di kanvas — Anda bebas menggeser posisi, mengubah ukuran, atau memilih Depan/Belakang Teks.'
        : '👁️ Barcode QR disembunyikan di kanvas (tetap otomatis muncul saat Cetak/PDF & Surat Keluar).',
      'info'
    );
  });

  const syncSmartOutgoingChipLabel = () => {
    const btn = container.querySelector('#smart-btn-record-outgoing');
    if (!btn) return;
    const v = store.getState().smartDocument?.verification;
    const labelSpan = btn.querySelector('span');
    if (v?.isVerifiedSah && !v?.outgoingId) {
      if (labelSpan) labelSpan.textContent = 'Simpan ke Surat Keluar';
      btn.title = 'Barcode QR SAH sudah aktif di kanvas. Klik untuk mengunci & menyimpan ke Surat Keluar atau Gudang Surat.';
    } else if (v?.isVerifiedSah && v?.outgoingId) {
      if (labelSpan) labelSpan.textContent = 'Update Surat Keluar';
      btn.title = 'Surat Keluar ini masih terbuka di Word Pro. Klik untuk Update Surat Keluar setelah merapikan isi/posisi QR, atau simpan ke Gudang Surat.';
    } else {
      if (labelSpan) labelSpan.textContent = 'Sahkan Dokumen';
      btn.title = 'Sahkan Dokumen (Buat QR Dulu, Simpan Surat Keluar, atau Langsung Keduanya)';
    }
  };

  const onSmartVerificationSync = () => {
    if (!pagesStack.isConnected) {
      window.removeEventListener('docbuilder:verification-updated', onSmartVerificationSync);
      return;
    }
    syncSmartOutgoingChipLabel();
    refreshSmartFloatingQrOverlay();
  };
  window.addEventListener('docbuilder:verification-updated', onSmartVerificationSync);
  syncSmartOutgoingChipLabel();

  // Toggle Kop Surat
  container.querySelector('#smart-btn-toggle-kop')?.addEventListener('click', () => {
    const cur = store.getLetterOptions().showKop !== false;
    store.updateLetterOptions({ showKop: !cur });
    renderWordHeaderToggleButton(!cur);
    renderAllSmartPages(collectLivePagesData());
  });

  function renderWordHeaderToggleButton(isShown) {
    const btn = container.querySelector('#smart-btn-toggle-kop');
    if (!btn) return;
    btn.classList.toggle('active', isShown);
    btn.innerHTML = `${isShown ? ICON_EYE : ICON_EYE_OFF}<span>Tampil Kop</span>`;
  }

  // Insert Signature
  container.querySelector('#smart-btn-insert-sig')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#smart-btn-insert-sig')?.addEventListener('click', () => {
    const sigHtml = renderSignatureTableHtml({}, store.getSchoolProfile()) + '<p><br></p>';
    execSmartCommand('insertHTML', sigHtml);
    showToast('Blok tanda tangan resmi berhasil disisipkan.', 'success');
  });

  // Undo & Redo
  container.querySelector('#smart-btn-undo')?.addEventListener('click', () => {
    if (smartUndoStack.length > 0) {
      smartRedoStack.push(JSON.stringify(collectLivePagesData()));
      const prev = JSON.parse(smartUndoStack.pop());
      renderAllSmartPages(prev);
      schedulePersistSmartDoc();
    } else {
      document.execCommand('undo');
    }
  });

  container.querySelector('#smart-btn-redo')?.addEventListener('click', () => {
    if (smartRedoStack.length > 0) {
      smartUndoStack.push(JSON.stringify(collectLivePagesData()));
      const next = JSON.parse(smartRedoStack.pop());
      renderAllSmartPages(next);
      schedulePersistSmartDoc();
    } else {
      document.execCommand('redo');
    }
  });

  // Impor .docx ke Kanvas Word Pro (disertai banner & pratinjau Asli Word + AI Polish)
  const docxInput = container.querySelector('#smart-docx-upload-input');
  const importedBannerEl = container.querySelector('#smart-imported-docx-banner');
  const importedNameEl = container.querySelector('#smart-imported-docx-name');
  const docxNativeCardEl = container.querySelector('#smart-docx-native-preview-card');
  const docxPreviewMountEl = container.querySelector('#smart-docx-preview-mount');
  const btnDocxModeCanvas = container.querySelector('#smart-docx-mode-canvas');
  const btnDocxModeNative = container.querySelector('#smart-docx-mode-native');

  const syncSmartImportedDocxUi = () => {
    const stDocx = store.getState();
    const activeDocx = stDocx.activeUploadedDocx;
    const isNativePreview = Boolean(activeDocx && stDocx.docxViewMode === 'native_preview');
    if (importedBannerEl) {
      importedBannerEl.classList.toggle('hidden', !activeDocx);
      if (importedNameEl && activeDocx?.fileName) importedNameEl.textContent = activeDocx.fileName;
    }
    if (btnDocxModeCanvas && btnDocxModeNative) {
      btnDocxModeCanvas.className = `btn btn-sm ${!isNativePreview ? 'btn-primary' : 'btn-secondary'}`;
      btnDocxModeNative.className = `btn btn-sm ${isNativePreview ? 'btn-primary' : 'btn-secondary'}`;
    }
    if (docxNativeCardEl) docxNativeCardEl.classList.toggle('hidden', !isNativePreview);
    pagesStack?.classList.toggle('hidden', isNativePreview);
    if (isNativePreview && docxPreviewMountEl && typeof window !== 'undefined' && window.docx?.renderAsync && activeDocx?.rawBytes) {
      docxPreviewMountEl.innerHTML = '<div style="padding:24px;color:#64748b;font-size:13px;">Memuat pratinjau asli Word (.docx)...</div>';
      window.docx.renderAsync(activeDocx.rawBytes, docxPreviewMountEl, null, {
        className: 'docx-preview-wrapper',
        inWrapper: true,
        ignoreWidth: false,
        ignoreHeight: false,
        breakPages: true,
        useBase64URL: true
      }).catch(err => {
        docxPreviewMountEl.innerHTML = `<div style="padding: 20px; color: #dc2626; font-size: 13px;">Gagal merender pratinjau asli: ${escapeHtmlText(err.message)}</div>`;
      });
    }
  };
  syncSmartImportedDocxUi();

  btnDocxModeCanvas?.addEventListener('click', () => {
    store.setState({ docxViewMode: 'canvas' }, false);
    syncSmartImportedDocxUi();
  });
  btnDocxModeNative?.addEventListener('click', () => {
    store.setState({ docxViewMode: 'native_preview' }, false);
    syncSmartImportedDocxUi();
  });
  container.querySelector('#smart-docx-save-vault')?.addEventListener('click', () => {
    openSmartSaveVaultModal({ mode: 'save-as', clearAfterSave: false });
  });
  container.querySelector('#smart-docx-outgoing')?.addEventListener('click', () => {
    openSmartRecordOutgoingModal({ clearAfterSave: false });
  });
  container.querySelector('#smart-docx-close')?.addEventListener('click', () => {
    store.clearActiveUploadedDocx();
    store.setState({ docxViewMode: 'canvas' }, false);
    syncSmartImportedDocxUi();
  });
  container.querySelector('#smart-docx-ai-polish')?.addEventListener('click', async () => {
    const activeDocx = store.getState().activeUploadedDocx;
    const rawParas = activeDocx?.paragraphs?.map(p => p.currentText || p.originalText).filter(Boolean).join('\n\n')
      || collectLivePagesData().map(p => String(p.html || '').replace(/<[^>]+>/g, ' ').trim()).filter(Boolean).join('\n\n');
    if (!rawParas || rawParas.trim().length < 10) {
      showToast('Dokumen masih terlalu pendek untuk dirapikan AI.', 'warning');
      return;
    }
    showToast('✨ AI sedang menyusun ulang dokumen impor ke format dinas baku...', 'info');
    try {
      const targetSchool = store.getEffectiveSchoolForDocument(smartDoc) || store.getSchoolProfile();
      const polishedDoc = await polishMessyDocumentWithAi(rawParas, {
        schoolProfile: targetSchool,
        paperSize: store.getLetterOptions().paperSize,
        margins: store.getLetterOptions().margins,
        preferredApiId: store.getState().activeApiId
      });
      pushUndoSnapshot();
      const converted = docModelToSmartPages(polishedDoc, targetSchool);
      smartDoc = {
        pages: converted.pages,
        meta: converted.meta,
        targetUnitId: targetSchool.unitId,
        schoolProfile: targetSchool
      };
      store.clearActiveUploadedDocx();
      store.setState({ docxViewMode: 'canvas', smartDocument: smartDoc, document: polishedDoc }, false);
      renderAllSmartPages(smartDoc.pages);
      syncSmartImportedDocxUi();
      showToast('✓ Berhasil! Dokumen impor dirapikan AI ke format resmi Word Pro.', 'success');
    } catch (err) {
      showToast(`❌ Gagal merapikan dengan AI: ${err.message}`, 'error');
    }
  });

  const postPrintBarEl = container.querySelector('#smart-post-print-bar');
  activeSmartPostPrintHandler = () => {
    const verif = store.getState().smartDocument?.verification;
    if (verif?.outgoingId) return;
    postPrintBarEl?.classList.remove('hidden');
  };
  container.querySelector('#smart-post-print-record')?.addEventListener('click', () => {
    postPrintBarEl?.classList.add('hidden');
    openSmartRecordOutgoingModal({ clearAfterSave: false });
  });
  container.querySelector('#smart-post-print-close')?.addEventListener('click', () => {
    postPrintBarEl?.classList.add('hidden');
  });

  container.querySelector('#smart-btn-import-docx')?.addEventListener('click', () => docxInput.click());
  docxInput?.addEventListener('change', async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      showToast(`Mengonversi berkas "${file.name}" ke Word Pro...`, 'info');
      const buffer = await file.arrayBuffer();
      const parsedDocx = await parseDocxForEditing(buffer);
      const uploadedData = {
        rawBytes: new Uint8Array(buffer),
        fileName: file.name,
        parsedMeta: parsedDocx.meta,
        structured: parsedDocx.structured,
        paragraphs: parsedDocx.editableParagraphs
      };
      const model = convertDocxToDocumentModel(parsedDocx, store.getSchoolProfile(), store.getLetterOptions());
      pushUndoSnapshot();
      const converted = docModelToSmartPages(model, store.getSchoolProfile());
      smartDoc = { pages: converted.pages, meta: { ...converted.meta, title: file.name.replace(/\.docx$/i, '') } };
      store.setState({ activeUploadedDocx: uploadedData, docxViewMode: 'canvas', smartDocument: smartDoc }, false);
      store.setActiveVaultId(null, 'smart');
      renderAllSmartPages(smartDoc.pages);
      syncSmartImportedDocxUi();
      updateSmartVaultBadge?.();
      showToast(`Berkas "${file.name}" siap diedit di Word Pro (juga bisa dicek mode Asli Word)!`, 'success');
    } catch (err) {
      showToast('Gagal mengimpor .docx: ' + err.message, 'error');
    } finally {
      docxInput.value = '';
    }
  });

  // =========================================================================
  // ENTERPRISE SHELL: RIBBON TABS, COLLAPSE, NAV PANEL, RESIZERS, VIEW MODES
  // =========================================================================
  const workspaceRootEl = container.querySelector('#smart-workspace-root');
  const ribbonShellEl = container.querySelector('#smart-ribbon-shell');
  const collapseRibbonBtn = container.querySelector('#smart-btn-collapse-ribbon');
  const navPanelEl = container.querySelector('#smart-nav-panel');
  const navResizerEl = container.querySelector('#smart-nav-resizer');
  const navReopenRailEl = container.querySelector('#smart-nav-reopen-rail');
  const toggleNavBtn = container.querySelector('#smart-btn-toggle-nav');
  const copilotDrawer = container.querySelector('#smart-copilot-drawer');
  const copilotResizerEl = container.querySelector('#smart-copilot-resizer');
  const toggleCopilotBtn = container.querySelector('#smart-btn-toggle-copilot');

  // Contextual Ribbon Tab Switch
  container.querySelectorAll('[data-ribbon-tab]').forEach(tabBtn => {
    tabBtn.addEventListener('click', () => {
      closeAllFixedRibbonPopovers();
      activeRibbonTab = tabBtn.dataset.ribbonTab || 'home';
      container.querySelectorAll('[data-ribbon-tab]').forEach(b => {
        const active = b.dataset.ribbonTab === activeRibbonTab;
        b.classList.toggle('is-active', active);
        b.setAttribute('aria-selected', active ? 'true' : 'false');
      });
      container.querySelectorAll('[data-ribbon-panel]').forEach(p => {
        p.classList.toggle('is-active', p.dataset.ribbonPanel === activeRibbonTab);
      });
      if (ribbonCollapsed) {
        ribbonCollapsed = false;
        ribbonShellEl?.classList.remove('is-collapsed');
        saveRibbonCollapsed(false);
        if (collapseRibbonBtn) collapseRibbonBtn.innerHTML = ICON_CHEVRON_UP;
      }
    });
  });

  // Quick proxy insert buttons on Beranda tab
  container.querySelectorAll('[data-proxy-click]').forEach(btn => {
    btn.addEventListener('mousedown', e => e.preventDefault());
    btn.addEventListener('click', () => {
      const target = container.querySelector(btn.dataset.proxyClick);
      target?.click();
    });
  });

  // Collapse / Expand Ribbon
  collapseRibbonBtn?.addEventListener('click', () => {
    ribbonCollapsed = !ribbonCollapsed;
    ribbonShellEl?.classList.toggle('is-collapsed', ribbonCollapsed);
    saveRibbonCollapsed(ribbonCollapsed);
    collapseRibbonBtn.innerHTML = ribbonCollapsed ? ICON_CHEVRON_DOWN : ICON_CHEVRON_UP;
    collapseRibbonBtn.title = ribbonCollapsed ? 'Perluas Ribbon Toolbar' : 'Sembunyikan Ribbon Toolbar';
  });

  // Clipboard Paste button
  container.querySelector('#smart-btn-paste')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#smart-btn-paste')?.addEventListener('click', async () => {
    try {
      const text = await navigator.clipboard.readText();
      if (text) {
        execSmartCommand('insertText', text);
        return;
      }
    } catch {}
    showToast('Gunakan Ctrl+V pada area dokumen untuk menempel isi clipboard.', 'info');
  });

  // Paragraph Borders toggle
  container.querySelector('#smart-btn-para-borders')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#smart-btn-para-borders')?.addEventListener('click', () => {
    const pEl = getActiveSmartParagraphEl();
    if (!pEl) {
      showToast('Klik dulu paragraf yang ingin diberi atau dihapus garis tepinya.', 'info');
      return;
    }
    pushUndoSnapshot();
    const hasBorder = Boolean(pEl.style.border && pEl.style.border !== 'none');
    if (hasBorder) {
      pEl.style.border = '';
      pEl.style.padding = '';
    } else {
      pEl.style.border = '1px solid #334155';
      pEl.style.padding = '6px 10px';
    }
    scheduleReflowPagination();
    schedulePersistSmartDoc();
  });

  // Styles Gallery ("Gaya")
  container.querySelectorAll('.ws-style-card').forEach(card => {
    card.addEventListener('mousedown', e => e.preventDefault());
    card.addEventListener('click', () => {
      const tagVal = card.dataset.styleVal || 'p';
      container.querySelectorAll('.ws-style-card').forEach(c => c.classList.toggle('is-active', c === card));
      const hiddenSel = container.querySelector('#smart-block-style');
      if (hiddenSel) hiddenSel.value = tagVal;
      execSmartCommand('formatBlock', `<${tagVal}>`);
      scheduleRenderSmartNavPanel();
    });
  });

  // Insert Link
  container.querySelector('#smart-btn-insert-link')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#smart-btn-insert-link')?.addEventListener('click', () => {
    const url = prompt('Masukkan alamat tautan (URL), misalnya https://sekolah.sch.id:');
    if (!url || !url.trim()) return;
    const safeUrl = /^https?:\/\//i.test(url.trim()) ? url.trim() : `https://${url.trim()}`;
    const sel = window.getSelection();
    if (sel && !sel.isCollapsed) {
      execSmartCommand('createLink', safeUrl);
    } else {
      pushUndoSnapshot();
      replaceSelectionWithHtml(`<a href="${escapeHtmlText(safeUrl)}" target="_blank" rel="noopener noreferrer">${escapeHtmlText(safeUrl)}</a>`);
      updateStatusCounters();
      scheduleReflowPagination();
      schedulePersistSmartDoc();
    }
  });

  // Header/Footer, Watermark & Page Number quick access
  container.querySelector('#smart-btn-insert-header-footer')?.addEventListener('click', () => {
    focusNextPageModalTarget = '#sm-hf-header-text';
    container.querySelector('#smart-btn-format-modal')?.click();
  });
  container.querySelector('#smart-btn-insert-pagenum')?.addEventListener('click', () => {
    focusNextPageModalTarget = '#sm-pn-enabled';
    container.querySelector('#smart-btn-format-modal')?.click();
  });

  // Page Background tint (screen preview only; print stays pure white)
  container.querySelector('#smart-page-bg-select')?.addEventListener('change', (e) => {
    const color = e.target.value || '#FFFFFF';
    pagesStack.querySelectorAll('.smart-paper-sheet').forEach(sh => {
      sh.style.backgroundColor = color;
    });
  });

  // Document tab Export DOCX, Pratinjau PDF Vektor 1:1 & Print direct triggers
  container.querySelector('#smart-btn-export-docx')?.addEventListener('click', () => {
    triggerSmartCanvasDownloadWithChoice();
  });
  container.querySelector('#smart-btn-preview-print')?.addEventListener('click', () => {
    triggerSmartCanvasPrintPreview();
  });
  container.querySelector('#smart-btn-print-doc')?.addEventListener('click', () => {
    triggerSmartCanvasPrintWithChoice();
  });

  // Left Document Navigation Panel show/hide & resize
  function setNavVisible(show) {
    navVisible = Boolean(show);
    navPanelEl?.classList.toggle('hidden', !navVisible);
    navResizerEl?.classList.toggle('hidden', !navVisible);
    navReopenRailEl?.classList.toggle('hidden', navVisible);
    toggleNavBtn?.classList.toggle('is-active', navVisible);
    saveNavCollapsed(!navVisible);
    if (navVisible) scheduleRenderSmartNavPanel();
  }

  toggleNavBtn?.addEventListener('click', () => setNavVisible(!navVisible));
  container.querySelector('#smart-nav-close')?.addEventListener('click', () => setNavVisible(false));
  container.querySelector('#smart-nav-reopen-btn')?.addEventListener('click', () => setNavVisible(true));
  statusPagesEl?.addEventListener('click', () => setNavVisible(!navVisible));

  container.querySelectorAll('[data-nav-tab]').forEach(btn => {
    btn.addEventListener('click', () => {
      activeNavTab = btn.dataset.navTab || 'pages';
      container.querySelectorAll('[data-nav-tab]').forEach(b => {
        const active = b.dataset.navTab === activeNavTab;
        b.classList.toggle('is-active', active);
        b.setAttribute('aria-selected', active ? 'true' : 'false');
      });
      renderSmartNavPanel();
    });
  });

  let navSearchTimer = null;
  container.querySelector('#smart-nav-search-input')?.addEventListener('input', (e) => {
    navSearchQuery = e.target.value || '';
    clearTimeout(navSearchTimer);
    navSearchTimer = setTimeout(renderSmartNavPanel, 120);
  });

  // Nav Footer: Add, Duplicate, Delete Page
  container.querySelector('#smart-nav-add-page')?.addEventListener('click', () => {
    insertManualPageBreakAtSelection();
    scheduleRenderSmartNavPanel();
  });
  container.querySelector('#smart-nav-dup-page')?.addEventListener('click', () => {
    const live = collectLivePagesData();
    if (live.length === 0) return;
    const idx = Math.min(Math.max(activePageIndex, 0), live.length - 1);
    pushUndoSnapshot();
    const cloned = {
      id: `spage-${Date.now()}-dup`,
      html: live[idx].html || '<p><br></p>',
      isManualBreak: true
    };
    live.splice(idx + 1, 0, cloned);
    activePageIndex = idx + 1;
    renderAllSmartPages(live);
    schedulePersistSmartDoc();
    showToast(`Halaman ${idx + 1} diduplikasi menjadi Halaman ${idx + 2}.`, 'success');
  });
  container.querySelector('#smart-nav-del-page')?.addEventListener('click', () => {
    const wrappers = [...pagesStack.querySelectorAll('.smart-page-wrapper')];
    if (wrappers.length <= 1) {
      showToast('Dokumen harus memiliki minimal 1 halaman.', 'info');
      return;
    }
    const idx = Math.min(Math.max(activePageIndex, 0), wrappers.length - 1);
    if (!confirm(`Hapus Halaman ${idx + 1} dari dokumen ini?`)) return;
    pushUndoSnapshot();
    const live = collectLivePagesData();
    live.splice(idx, 1);
    activePageIndex = Math.max(0, idx - 1);
    renderAllSmartPages(live);
    schedulePersistSmartDoc();
    showToast(`Halaman ${idx + 1} dihapus.`, 'info');
  });

  // Attach Drag-to-Resize Handles (Left Nav & Right Copilot)
  attachPanelResizer({
    handleEl: navResizerEl,
    panelEl: navPanelEl,
    side: 'left',
    minWidth: 168,
    maxWidth: 300,
    storageKey: STORAGE_KEYS.navWidth
  });

  attachPanelResizer({
    handleEl: copilotResizerEl,
    panelEl: copilotDrawer,
    side: 'right',
    minWidth: 310,
    maxWidth: 540,
    storageKey: STORAGE_KEYS.copilotWidth
  });

  // Toggle Copilot Drawer
  function setCopilotVisible(show) {
    copilotVisible = Boolean(show);
    copilotDrawer?.classList.toggle('hidden', !copilotVisible);
    copilotResizerEl?.classList.toggle('hidden', !copilotVisible);
    toggleCopilotBtn?.classList.toggle('is-active', copilotVisible);
  }
  toggleCopilotBtn?.addEventListener('click', () => setCopilotVisible(!copilotVisible));

  // Status bar: Spellcheck toggle, Focus Mode, Fit Width, Fit Page, Fullscreen
  container.querySelector('#smart-btn-spellcheck')?.addEventListener('click', () => {
    spellcheckEnabled = !spellcheckEnabled;
    pagesStack.querySelectorAll('.smart-editable-page').forEach(ed => {
      ed.spellcheck = spellcheckEnabled;
    });
    const lbl = container.querySelector('#smart-spellcheck-label');
    if (lbl) lbl.textContent = spellcheckEnabled ? 'Pemeriksa Ejaan: Aktif' : 'Pemeriksa Ejaan: Nonaktif';
    container.querySelector('#smart-btn-spellcheck')?.classList.toggle('status-spell-ok', spellcheckEnabled);
  });

  const viewPrintBtn = container.querySelector('#smart-view-print');
  const twoPageViewBtn = container.querySelector('#smart-btn-two-page-view');
  const focusModeBtn = container.querySelector('#smart-btn-focus-mode');
  function setTwoPageView(active) {
    twoPageViewActive = Boolean(active);
    pagesStack.classList.toggle('is-two-page-view', twoPageViewActive);
    twoPageViewBtn?.classList.toggle('is-active', twoPageViewActive);
    viewPrintBtn?.classList.toggle('is-active', !twoPageViewActive && !focusModeActive);
    if (twoPageViewActive) {
      const desk = container.querySelector('#smart-word-desk');
      const sheet = pagesStack.querySelector('.smart-paper-sheet');
      if (desk && sheet && sheet.offsetWidth > 0) {
        const twoPageRatio = (desk.clientWidth - 88) / (sheet.offsetWidth * 2 + 32);
        if (twoPageRatio > 0.4 && currentZoom > twoPageRatio) {
          currentZoom = Math.max(0.5, Math.min(0.85, Number(twoPageRatio.toFixed(2))));
        }
      }
      applyZoom({ fromUser: true });
      showToast('Mode 2 Halaman Berdampingan aktif.', 'info');
    } else {
      if (currentZoom < 0.85) {
        currentZoom = 1;
      }
      applyZoom({ fromUser: true });
    }
  }
  function setFocusMode(active) {
    focusModeActive = Boolean(active);
    workspaceRootEl?.classList.toggle('is-focus-mode', focusModeActive);
    focusModeBtn?.classList.toggle('is-active', focusModeActive);
    viewPrintBtn?.classList.toggle('is-active', !focusModeActive && !twoPageViewActive);
  }
  viewPrintBtn?.addEventListener('click', () => {
    setFocusMode(false);
    setTwoPageView(false);
  });
  twoPageViewBtn?.addEventListener('click', () => {
    setFocusMode(false);
    setTwoPageView(!twoPageViewActive);
  });
  focusModeBtn?.addEventListener('click', () => setFocusMode(!focusModeActive));

  container.querySelector('#smart-btn-fullscreen')?.addEventListener('click', async () => {
    const isFs = await toggleAppFullscreen();
    container.querySelector('#smart-btn-fullscreen')?.classList.toggle('is-active', isFs);
  });
  container.querySelector('#smart-btn-open-about')?.addEventListener('click', () => {
    document.querySelector('.nav-tab[data-tab="about"]')?.click();
  });

  // Zoom controls
  container.querySelector('#smart-zoom-out')?.addEventListener('click', () => {
    currentZoom = Math.max(0.3, Number((currentZoom - 0.1).toFixed(2)));
    applyZoom({ fromUser: true });
  });
  container.querySelector('#smart-zoom-in')?.addEventListener('click', () => {
    currentZoom = Math.min(2.0, Number((currentZoom + 0.1).toFixed(2)));
    applyZoom({ fromUser: true });
  });
  container.querySelector('#smart-zoom-slider')?.addEventListener('input', (e) => {
    currentZoom = Math.max(0.3, Math.min(2.0, Number(e.target.value) / 100));
    applyZoom({ fromUser: true });
  });
  container.querySelector('#smart-zoom-label')?.addEventListener('click', () => {
    const desk = container.querySelector('#smart-word-desk');
    if (typeof window !== 'undefined' && window.innerWidth <= 860 && desk) {
      const fitZoom = computeSmartResponsiveFitZoom(desk, pagesStack);
      currentZoom = Math.abs(currentZoom - fitZoom) < 0.05 ? 1 : fitZoom;
    } else {
      currentZoom = 1;
    }
    applyZoom({ fromUser: true });
  });
  container.querySelector('#smart-zoom-fit')?.addEventListener('click', () => {
    const desk = container.querySelector('#smart-word-desk');
    const sheet = pagesStack.querySelector('.smart-paper-sheet');
    if (desk && sheet) {
      const pad = (typeof window !== 'undefined' && window.innerWidth <= 860) ? 18 : 68;
      const ratio = (desk.clientWidth - pad) / sheet.offsetWidth;
      currentZoom = Math.max(0.3, Math.min(1.3, Number(ratio.toFixed(2))));
      applyZoom({ fromUser: true });
    }
  });
  container.querySelector('#smart-zoom-fit-page')?.addEventListener('click', () => {
    const desk = container.querySelector('#smart-word-desk');
    const sheet = pagesStack.querySelector('.smart-paper-sheet');
    if (desk && sheet) {
      const padW = (typeof window !== 'undefined' && window.innerWidth <= 860) ? 18 : 68;
      const ratioW = (desk.clientWidth - padW) / sheet.offsetWidth;
      const ratioH = (desk.clientHeight - 76) / sheet.offsetHeight;
      currentZoom = Math.max(0.3, Math.min(1.2, Number(Math.min(ratioW, ratioH).toFixed(2))));
      applyZoom({ fromUser: true });
    }
  });

  // Dukungan Cubit Zoom In / Out (Pinch-to-Zoom 2 Jari + Trackpad Pinch + Ctrl+Wheel ala MS Word)
  const smartDeskTouchEl = container.querySelector('#smart-word-desk');
  const pinchHudEl = container.querySelector('#smart-pinch-zoom-hud');
  if (smartDeskTouchEl) {
    attachCanvasPinchAndWheelZoom({
      deskEl: smartDeskTouchEl,
      hudEl: pinchHudEl,
      minZoom: 0.3,
      maxZoom: 2.0,
      getZoom: () => currentZoom,
      onZoomChange: (nextZoom) => {
        currentZoom = Number(Number(nextZoom).toFixed(2));
        pagesStack.style.transform = `scale(${currentZoom})`;
        const zoomBoxEl = container.querySelector('#smart-paper-zoom-box');
        if (zoomBoxEl) {
          syncZoomedPaperBox({
            zoomBoxEl,
            stackEl: pagesStack,
            isTwoPage: pagesStack.classList.contains('is-two-page-view'),
            zoom: currentZoom
          });
        }
        const lblEl = container.querySelector('#smart-zoom-label');
        const sliderEl = container.querySelector('#smart-zoom-slider');
        const pct = Math.round(currentZoom * 100);
        if (lblEl) lblEl.textContent = `${pct}%`;
        if (sliderEl) sliderEl.value = String(Math.max(30, Math.min(200, pct)));
      },
      onZoomCommit: (finalZoom) => {
        currentZoom = Number(Number(finalZoom).toFixed(2));
        applyZoom({ fromUser: true });
      }
    });
  }

  // Right-click Context Menu on Table & Image inside Word Pro
  const ctxMenuEl = container.querySelector('#smart-ctx-menu');
  const closeCtxMenu = () => {
    if (!ctxMenuEl || !ctxMenuEl.isConnected) {
      document.removeEventListener('click', closeCtxMenu);
      return;
    }
    ctxMenuEl.classList.add('hidden');
  };
  document.addEventListener('click', closeCtxMenu);

  pagesStack.addEventListener('contextmenu', (e) => {
    if (!ctxMenuEl) return;
    const td = e.target.closest('td, th');
    const imgWrap = e.target.closest('.doc-img-block, img');
    if (!td && !imgWrap) return;
    e.preventDefault();

    if (td && td.closest('table') && !td.closest('.smart-sig-table')) {
      updateTableContextBar(td);
      ctxMenuEl.innerHTML = `
        <button type="button" class="ws-ctx-item" data-ctx-tbl="row-above">${ICON_PLUS} Tambah Baris di Atas</button>
        <button type="button" class="ws-ctx-item" data-ctx-tbl="row-below">${ICON_PLUS} Tambah Baris di Bawah</button>
        <button type="button" class="ws-ctx-item" data-ctx-tbl="col-left">${ICON_COLUMNS} Tambah Kolom di Kiri</button>
        <button type="button" class="ws-ctx-item" data-ctx-tbl="col-right">${ICON_COLUMNS} Tambah Kolom di Kanan</button>
        <div class="ws-ctx-sep"></div>
        <button type="button" class="ws-ctx-item" data-ctx-tbl="merge-right">Gabung dengan Sel Kanan</button>
        <button type="button" class="ws-ctx-item" data-ctx-tbl="merge-down">Gabung dengan Sel Bawah</button>
        <button type="button" class="ws-ctx-item" data-ctx-tbl="unmerge">Lepas Gabungan (Unmerge)</button>
        <button type="button" class="ws-ctx-item" data-ctx-tbl="split-cols">Bagi Sel Jadi 2 Kolom</button>
        <button type="button" class="ws-ctx-item" data-ctx-tbl="split-rows">Bagi Sel Jadi 2 Baris</button>
        <div class="ws-ctx-sep"></div>
        <button type="button" class="ws-ctx-item" data-ctx-tbl="dist-cols">Bagi Rata Lebar Kolom</button>
        <button type="button" class="ws-ctx-item" data-ctx-tbl="dup-table">Duplikat Tabel</button>
        <div class="ws-ctx-sep"></div>
        <button type="button" class="ws-ctx-item is-danger" data-ctx-tbl="row-del">${ICON_TRASH} Hapus Baris</button>
        <button type="button" class="ws-ctx-item is-danger" data-ctx-tbl="col-del">${ICON_TRASH} Hapus Kolom</button>
        <button type="button" class="ws-ctx-item is-danger" data-ctx-tbl="del-table">${ICON_TRASH} Hapus Seluruh Tabel</button>
      `;
      ctxMenuEl.querySelectorAll('[data-ctx-tbl]').forEach(btn => {
        btn.onclick = () => {
          closeCtxMenu();
          const actName = btn.dataset.ctxTbl;
          const targetBtn = container.querySelector(`#sm-table-context-bar [data-tbl-act="${actName}"]`)
            || document.querySelector(`#sm-pop-split [data-tbl-act="${actName}"]`)
            || document.querySelector(`#sm-pop-layout [data-tbl-act="${actName}"]`);
          targetBtn?.click();
        };
      });
    } else if (imgWrap) {
      const targetFigure = imgWrap.closest('.doc-img-block') || imgWrap;
      ctxMenuEl.innerHTML = `
        <button type="button" class="ws-ctx-item" data-ctx-img="left">${ICON_ALIGN_LEFT} Rata Kiri</button>
        <button type="button" class="ws-ctx-item" data-ctx-img="center">${ICON_ALIGN_CENTER} Rata Tengah</button>
        <button type="button" class="ws-ctx-item" data-ctx-img="right">${ICON_ALIGN_RIGHT} Rata Kanan</button>
        <div class="ws-ctx-sep"></div>
        <button type="button" class="ws-ctx-item is-danger" data-ctx-img="remove">${ICON_TRASH} Hapus Gambar</button>
      `;
      ctxMenuEl.querySelectorAll('[data-ctx-img]').forEach(btn => {
        btn.onclick = () => {
          closeCtxMenu();
          pushUndoSnapshot();
          const act = btn.dataset.ctxImg;
          if (act === 'remove') {
            targetFigure.remove();
          } else {
            targetFigure.style.textAlign = act;
            targetFigure.style.marginLeft = act === 'left' ? '0' : 'auto';
            targetFigure.style.marginRight = act === 'right' ? '0' : 'auto';
          }
          scheduleReflowPagination();
          schedulePersistSmartDoc();
        };
      });
    } else {
      return;
    }

    ctxMenuEl.classList.remove('hidden');
    const menuW = 200;
    const menuH = ctxMenuEl.offsetHeight || 220;
    const left = Math.min(e.clientX, window.innerWidth - menuW - 10);
    const top = Math.min(e.clientY, window.innerHeight - menuH - 10);
    ctxMenuEl.style.left = `${Math.max(8, left)}px`;
    ctxMenuEl.style.top = `${Math.max(8, top)}px`;
  });

  let smartResizeRaf = null;
  const onSmartViewportResize = () => {
    if (!pagesStack.isConnected) {
      window.removeEventListener('resize', onSmartViewportResize);
      return;
    }
    if (store.getState().zoomUserAdjusted) return;
    if (smartResizeRaf) cancelAnimationFrame(smartResizeRaf);
    smartResizeRaf = requestAnimationFrame(() => {
      const deskEl = container.querySelector('#smart-word-desk');
      const nextZoom = computeSmartResponsiveFitZoom(deskEl, pagesStack);
      if (Math.abs(currentZoom - nextZoom) >= 0.01) {
        currentZoom = nextZoom;
        applyZoom({ fromUser: false });
      }
    });
  };
  window.addEventListener('resize', onSmartViewportResize);

  // =========================================================================
  // LOGIKA AI EDIT & AI COPILOT WORD PRO
  // =========================================================================

  container.querySelectorAll('.quick-ai-chip').forEach((chip) => {
    chip.addEventListener('click', () => {
      const inp = container.querySelector('#smart-quick-ai-input');
      if (!inp) return;
      inp.value = chip.dataset.prompt || '';
      inp.focus();
    });
  });

  const compareBarEl = container.querySelector('#smart-ai-compare-bar');
  const compareSummaryEl = container.querySelector('#smart-cmp-summary');

  function showAiCompareBar(stateObj) {
    lastAiCompareState = stateObj;
    if (!compareBarEl || !stateObj) return;
    if (compareSummaryEl) {
      compareSummaryEl.textContent = stateObj.summaryText || 'Revisi AI berhasil diterapkan (tata letak & tabel tetap aman).';
    }
    compareBarEl.classList.remove('hidden');
  }

  function hideAiCompareBar() {
    lastAiCompareState = null;
    compareBarEl?.classList.add('hidden');
  }

  function rollbackLastAiRevision() {
    if (!lastAiCompareState || !Array.isArray(lastAiCompareState.prevPages)) return;
    pushUndoSnapshot();
    const latestState = store.getState().smartDocument || {};
    smartDoc = {
      ...smartDoc,
      pages: JSON.parse(JSON.stringify(lastAiCompareState.prevPages)),
      meta: lastAiCompareState.prevMeta || smartDoc.meta,
      ...(latestState.verification ? { verification: latestState.verification } : {}),
      ...(latestState.qrPlacement ? { qrPlacement: latestState.qrPlacement } : {})
    };
    store.setState({ smartDocument: smartDoc }, false);
    renderAllSmartPages(smartDoc.pages);
    hideAiCompareBar();
    showToast('↶ Revisi AI dibatalkan. Dokumen dikembalikan ke kondisi persis sebelum diedit AI.', 'info');
  }

  function openAiCompareModal() {
    if (!lastAiCompareState) return;
    const changes = Array.isArray(lastAiCompareState.changes) ? lastAiCompareState.changes : [];
    const rowsHtml = changes.length === 0
      ? `<tr><td colspan="3" style="text-align:center; padding:14px; color:#64748b;">Perubahan diterapkan pada dokumen (${escapeHtmlText(lastAiCompareState.summaryText || 'Revisi AI')}).</td></tr>`
      : changes.map((c, idx) => `
        <tr>
          <td style="font-weight:700; color:#334155; font-size:12px;">${idx + 1}. ${escapeHtmlText(c.targetLabel || c.kind)}</td>
          <td style="background:#fef2f2; color:#991b1b; font-size:12px; white-space:pre-wrap;">${escapeHtmlText(c.before || '-')}</td>
          <td style="background:#ecfdf5; color:#14532d; font-size:12px; white-space:pre-wrap;">${escapeHtmlText(c.after || '-')}</td>
        </tr>
      `).join('');

    modalRoot.innerHTML = `
      <div class="modal-overlay">
        <div class="modal-card" style="max-width: 820px; width: 95%; max-height: 88vh; display: flex; flex-direction: column;">
          <div class="modal-header">
            <h3>Perbandingan Revisi AI (Sebelum vs Sesudah)</h3>
            <button type="button" class="modal-close" id="smart-modal-close">&times;</button>
          </div>
          <div class="modal-body" style="overflow-y: auto;">
            <p style="font-size:12.5px; color:#475569; margin:0 0 12px 0;">
              <strong>Ringkasan AI:</strong> ${escapeHtmlText(lastAiCompareState.summaryText || '-')}
            </p>
            <table class="smart-compare-table">
              <thead>
                <tr>
                  <th style="width: 24%;">Bagian Target</th>
                  <th style="width: 38%;">Sebelum Revisi</th>
                  <th style="width: 38%;">Sesudah Revisi AI</th>
                </tr>
              </thead>
              <tbody>${rowsHtml}</tbody>
            </table>
          </div>
          <div class="modal-footer" style="justify-content: space-between;">
            <button type="button" class="btn btn-danger" id="smart-cmp-modal-rollback">↶ Urungkan Semua Revisi AI Ini</button>
            <button type="button" class="btn btn-primary" id="smart-cmp-modal-keep">✓ Pertahankan Hasil</button>
          </div>
        </div>
      </div>
    `;
    modalRoot.querySelector('#smart-modal-close').onclick = closeSmartModal;
    modalRoot.querySelector('#smart-cmp-modal-keep').onclick = closeSmartModal;
    modalRoot.querySelector('#smart-cmp-modal-rollback').onclick = () => {
      closeSmartModal();
      rollbackLastAiRevision();
    };
  }

  container.querySelector('#smart-btn-open-compare')?.addEventListener('click', openAiCompareModal);
  container.querySelector('#smart-btn-rollback-ai')?.addEventListener('click', rollbackLastAiRevision);
  container.querySelector('#smart-btn-dismiss-compare')?.addEventListener('click', hideAiCompareBar);

  async function runSmartAiEdit(instruction) {
    const qStatus = container.querySelector('#smart-quick-ai-status');
    const cStatus = container.querySelector('#smart-copilot-status');
    const msg = 'AI sedang membaca peta dokumen & menambal bagian target tanpa mengubah tata letak...';
    [qStatus, cStatus].forEach((el) => {
      if (el) {
        el.textContent = msg;
        el.classList.remove('hidden', 'error');
      }
    });

    try {
      const livePages = collectLivePagesData();
      const prevPagesBackup = JSON.parse(JSON.stringify(livePages));
      const prevMetaBackup = smartDoc.meta ? JSON.parse(JSON.stringify(smartDoc.meta)) : null;
      const prevOptsBackup = normalizePageSetupOptions(store.getLetterOptions());
      const stateForSmart = store.getState();
      const baseSmartSchool = smartDoc?.schoolProfile || store.getEffectiveSchoolForDocument(smartDoc);
      const explicitSwitchUnit = detectTargetUnitFromText(instruction, null);
      const schoolProfile = explicitSwitchUnit
        ? resolveSchoolProfileForUnit(explicitSwitchUnit, stateForSmart.schoolProfile, stateForSmart.kopGallery || [])
        : baseSmartSchool;
      const allowLayoutRestructure = shouldAllowLayoutRestructure(instruction);
      const hasExistingContent = livePages.some((p) => {
        const txt = String(p?.html || '').replace(/<[^>]+>/g, '').trim();
        return txt.length > 10 || /<table/i.test(p?.html || '');
      });
      const indexObj = buildSurgicalIndexFromSmartPages(livePages, schoolProfile, { letterOptions: prevOptsBackup });
      const preferredApiId = container.querySelector('#smart-copilot-model-select')?.value || selectedApiId;
      const editedJson = await editDocumentWithAi(indexObj.snapshot, instruction, {
        schoolProfile,
        ...(explicitSwitchUnit ? { targetUnitId: explicitSwitchUnit } : {}),
        preferredApiId,
        allowLayoutRestructure
      });

      pushUndoSnapshot();
      const latestState = store.getState().smartDocument || {};
      const shouldFullRebuild =
        !hasExistingContent ||
        (allowLayoutRestructure &&
          editedJson?.editScope === 'restructure' &&
          Array.isArray(editedJson.blocks) &&
          editedJson.blocks.length > 0 &&
          (!Array.isArray(editedJson.patches) || editedJson.patches.length === 0));

      let summaryText = editedJson.summaryOfChanges || 'Revisi AI berhasil diterapkan ke Kanvas Word Pro.';
      let recordedChanges = [];

      if (shouldFullRebuild) {
        const docModel = aiJsonToSmartDocModel(editedJson, schoolProfile, prevOptsBackup);
        docModel.targetUnitId = schoolProfile.unitId;
        if (docModel.extractedPageSetup || docModel.pageSetup) {
          store.updateLetterOptions(docModel.extractedPageSetup || docModel.pageSetup);
          syncGlobalPrintPageStyle(store.getLetterOptions());
          syncSmartRibbonFromOptions(store.getLetterOptions());
        }
        const converted = docModelToSmartPages(docModel, schoolProfile);
        smartDoc = {
          pages: converted.pages,
          meta: converted.meta,
          targetUnitId: schoolProfile.unitId,
          schoolProfile,
          ...(latestState.verification ? { verification: latestState.verification } : {}),
          ...(latestState.qrPlacement ? { qrPlacement: latestState.qrPlacement } : {})
        };
        recordedChanges = [{ kind: 'rebuild', targetLabel: 'Seluruh Dokumen', before: 'Struktur sebelumnya', after: summaryText }];
      } else {
        const patchResult = applySurgicalPatchesToSmartPages(livePages, editedJson, {
          schoolProfile,
          allowLayoutRestructure,
          letterOptions: prevOptsBackup,
          renderBlocksToPageHtml: (aiBlocks = []) => {
            const miniDoc = { blocks: convertAiBlocksToDocumentBlocks(aiBlocks) };
            return docModelToSmartPages(miniDoc, schoolProfile).pages.map((mp) => mp.html).filter(Boolean).join('\n');
          }
        });
        if (patchResult.pageSetupUpdates) {
          store.updateLetterOptions(patchResult.pageSetupUpdates);
          syncGlobalPrintPageStyle(store.getLetterOptions());
          syncSmartRibbonFromOptions(store.getLetterOptions());
        }
        smartDoc = {
          ...smartDoc,
          pages: patchResult.pages,
          meta: patchResult.meta || smartDoc.meta,
          targetUnitId: schoolProfile.unitId,
          schoolProfile,
          ...(latestState.verification ? { verification: latestState.verification } : {}),
          ...(latestState.qrPlacement ? { qrPlacement: latestState.qrPlacement } : {})
        };
        recordedChanges = patchResult.changes || [];
        if (patchResult.appliedCount > 0) {
          summaryText = `${summaryText} (${patchResult.appliedCount} bagian diperbarui, tata letak & tabel tetap utuh)`;
        }
      }

      store.setState({ smartDocument: smartDoc }, false);
      hasUnsavedVaultChanges = Boolean(store.getActiveVaultEntry('smart'));
      lastLocalSavedTime = new Date().toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' });
      updateSmartSaveIndicator();
      renderAllSmartPages(smartDoc.pages);
      showAiCompareBar({
        prevPages: prevPagesBackup,
        prevMeta: prevMetaBackup,
        summaryText,
        changes: recordedChanges
      });

      [qStatus, cStatus].forEach((el) => {
        if (el) el.textContent = summaryText;
      });
      showToast(summaryText, 'success');
    } catch (err) {
      [qStatus, cStatus].forEach((el) => {
        if (el) {
          el.textContent = 'Gagal memproses AI Edit: ' + err.message;
          el.classList.add('error');
        }
      });
      showToast('Gagal memproses AI Edit: ' + err.message, 'error');
    }
  }

  container.querySelectorAll('[data-smart-switch-unit]').forEach((unitBtn) => {
    unitBtn.addEventListener('click', () => {
      const nextUnit = unitBtn.dataset.smartSwitchUnit === 'smp' ? 'smp' : 'smk';
      const st = store.getState();
      const targetSchool = resolveSchoolProfileForUnit(nextUnit, st.schoolProfile, st.kopGallery || []);
      const livePages = collectLivePagesData();
      const nextPages = livePages.map((p) => {
        if (typeof p?.html !== 'string') return p;
        let nextHtml = p.html.replace(/>([^<]+)</g, (_, txt) => `>${adaptTextForSchoolUnit(txt, nextUnit)}<`);
        if (targetSchool?.kopImage) {
          nextHtml = nextHtml.replace(
            /(<img\b[^>]*class=["'][^"']*sheet-kop-image[^"']*["'][^>]*\bsrc=["'])([^"']+)(["'])/i,
            `$1${targetSchool.kopImage}$3`
          );
        }
        return { ...p, html: nextHtml };
      });
      pushUndoSnapshot();
      smartDoc = {
        ...(smartDoc || {}),
        pages: nextPages,
        targetUnitId: nextUnit,
        schoolProfile: targetSchool
      };
      store.setState({ smartDocument: smartDoc }, false);
      container.querySelectorAll('[data-smart-switch-unit]').forEach((b) => {
        b.classList.toggle('is-active', b.dataset.smartSwitchUnit === nextUnit);
      });
      renderAllSmartPages(nextPages);
      schedulePersistSmartDoc();
      showToast(`Kop, nomor & Kepsek Word Pro diubah ke ${nextUnit === 'smp' ? 'SMP IT Al-Hawari - Cibiuk (Yangyang Budiman, S.Pd.)' : 'SMK IT Al-Hawari (Dian Nurhamdani, S.Pd.)'}.`, 'success');
    });
  });

  container.querySelector('#smart-btn-quick-ai-apply')?.addEventListener('click', () => {
    const val = container.querySelector('#smart-quick-ai-input')?.value?.trim() || '';
    if (!val) {
      showToast('Ketikkan instruksi perubahan atau klik salah satu contoh instruksi.', 'warning');
      return;
    }
    runSmartAiEdit(val);
  });

  container.querySelector('#smart-quick-ai-input')?.addEventListener('keydown', (e) => {
    if (e.isComposing) return;
    if (e.key === 'Enter') {
      e.preventDefault();
      e.stopPropagation();
      container.querySelector('#smart-btn-quick-ai-apply')?.click();
    }
  });

  const smartCopilotDrawerEl = container.querySelector('#smart-copilot-drawer');
  let smartCopilotCtrl = null;
  if (smartCopilotDrawerEl) {
    smartCopilotCtrl = mountCompactChatDrawer(smartCopilotDrawerEl, {
      editorKind: 'smart-canvas',
      title: 'AI Copilot',
      getSnapshot: () => {
        const livePages = collectLivePagesData();
        const hasExisting = livePages.some((p) => {
          const txt = String(p?.html || '').replace(/<[^>]+>/g, '').trim();
          return txt.length > 10 || /<table/i.test(p?.html || '');
        });
        if (!hasExisting) return null;
        return buildSurgicalIndexFromSmartPages(livePages, store.getEffectiveSchoolForDocument(smartDoc), {
          letterOptions: normalizePageSetupOptions(store.getLetterOptions())
        }).snapshot;
      },
      getActivePageSnapshot: () => {
        const livePages = collectLivePagesData();
        const page = livePages[Math.min(Math.max(activePageIndex, 0), Math.max(0, livePages.length - 1))];
        if (!page) return null;
        return buildSurgicalIndexFromSmartPages([page], store.getEffectiveSchoolForDocument(smartDoc), {
          letterOptions: normalizePageSetupOptions(store.getLetterOptions())
        }).snapshot;
      },
      getSelectedText: () => {
        const sel = window.getSelection();
        if (!sel || sel.isCollapsed) return '';
        return sel.toString().trim();
      },
      onApplyCreateDraft: (draft, unitCtx = {}) => {
        pushUndoSnapshot();
        const stateNow = store.getState();
        const prevSmart = JSON.parse(JSON.stringify(smartDoc));
        const prevOpts = normalizePageSetupOptions(store.getLetterOptions());
        const unitId = draft?._targetUnitId
          || unitCtx.targetUnitId
          || draft?.targetUnit
          || detectTargetUnitFromText(`${draft?.letterTitle || ''} ${draft?.nomorSurat || ''} ${draft?.signer?.name || ''}`, null)
          || store.getActiveUnitId();
        const targetSchool = draft?._targetSchoolProfile
          || unitCtx.schoolProfile
          || resolveSchoolProfileForUnit(unitId, stateNow.schoolProfile, stateNow.kopGallery || []);
        const docModel = aiJsonToSmartDocModel(draft, targetSchool, prevOpts);
        docModel.targetUnitId = targetSchool.unitId;
        if (docModel.extractedPageSetup || docModel.pageSetup) {
          store.updateLetterOptions(docModel.extractedPageSetup || docModel.pageSetup);
          syncGlobalPrintPageStyle(store.getLetterOptions());
          syncSmartRibbonFromOptions(store.getLetterOptions());
        }
        const converted = docModelToSmartPages(docModel, targetSchool);
        smartDoc = {
          pages: converted.pages,
          meta: converted.meta,
          targetUnitId: targetSchool.unitId,
          schoolProfile: targetSchool
        };
        store.setState({ smartDocument: smartDoc }, false);
        store.setActiveVaultId(null, 'smart');
        renderAllSmartPages(smartDoc.pages);
        updateSmartVaultBadge?.();
        return {
          appliedCount: 1,
          changes: [{ targetLabel: 'Surat Baru', before: '-', after: draft?.letterTitle || 'Draf diterapkan di Word Pro' }],
          warnings: [],
          undoBackup: { workspace: 'smart-canvas', prevSmartDocument: prevSmart, prevOpts }
        };
      },
      onApplySurgicalEdit: (editPlan, userInstruction, unitCtx = {}) => {
        const stateNow = store.getState();
        const livePages = collectLivePagesData();
        const prevSmart = JSON.parse(JSON.stringify(smartDoc));
        const prevOpts = normalizePageSetupOptions(store.getLetterOptions());
        const explicitUnit = detectTargetUnitFromText(userInstruction || '', null);
        const resolvedUnit = explicitUnit || unitCtx.targetUnitId || smartDoc?.targetUnitId || '';
        const schoolProfile = resolvedUnit
          ? resolveSchoolProfileForUnit(resolvedUnit, stateNow.schoolProfile, stateNow.kopGallery || [])
          : store.getEffectiveSchoolForDocument(smartDoc);
        const latestState = stateNow.smartDocument || {};
        const allowLayoutRestructure = shouldAllowLayoutRestructure(userInstruction || '');
        let recordedChanges = [];
        let recordedWarnings = [];
        let appliedCount = 0;

        if (allowLayoutRestructure && editPlan?.editScope === 'restructure' && Array.isArray(editPlan.blocks) && editPlan.blocks.length > 0 && (!Array.isArray(editPlan.patches) || editPlan.patches.length === 0)) {
          pushUndoSnapshot();
          const docModel = aiJsonToSmartDocModel(editPlan, schoolProfile, prevOpts);
          docModel.targetUnitId = schoolProfile.unitId;
          if (docModel.extractedPageSetup || docModel.pageSetup) {
            store.updateLetterOptions(docModel.extractedPageSetup || docModel.pageSetup);
            syncGlobalPrintPageStyle(store.getLetterOptions());
            syncSmartRibbonFromOptions(store.getLetterOptions());
          }
          const converted = docModelToSmartPages(docModel, schoolProfile);
          smartDoc = {
            pages: converted.pages,
            meta: converted.meta,
            targetUnitId: schoolProfile.unitId,
            schoolProfile,
            ...(latestState.verification ? { verification: latestState.verification } : {}),
            ...(latestState.qrPlacement ? { qrPlacement: latestState.qrPlacement } : {})
          };
          recordedChanges = [{ targetLabel: 'Dokumen Lengkap', before: 'Struktur lama', after: editPlan.summaryOfChanges || 'Diperbarui' }];
          appliedCount = 1;
        } else {
          const isExplicitDeleteCmd = /\b(hapus(?:kan)?|buang|hilangkan|kosongkan|bersihkan|delete|remove|singkirkan)\b/i.test(userInstruction || '');
          const patchResult = applySurgicalPatchesToSmartPages(livePages, editPlan, {
            schoolProfile,
            allowLayoutRestructure,
            allowTableDelete: isExplicitDeleteCmd,
            letterOptions: prevOpts,
            renderBlocksToPageHtml: (aiBlocks = []) => {
              const miniDoc = { blocks: convertAiBlocksToDocumentBlocks(aiBlocks) };
              return docModelToSmartPages(miniDoc, schoolProfile).pages.map((mp) => mp.html).filter(Boolean).join('\n');
            }
          });
          recordedWarnings = patchResult.warnings || [];
          appliedCount = patchResult.appliedCount || 0;
          if (appliedCount === 0 && !patchResult.pageSetupUpdates) {
            return {
              appliedCount: 0,
              changes: [],
              warnings: recordedWarnings,
              undoBackup: null
            };
          }
          pushUndoSnapshot();
          if (patchResult.pageSetupUpdates) {
            store.updateLetterOptions(patchResult.pageSetupUpdates);
            syncGlobalPrintPageStyle(store.getLetterOptions());
            syncSmartRibbonFromOptions(store.getLetterOptions());
          }
          const swappedPages = explicitUnit && schoolProfile?.kopImage
            ? (patchResult.pages || []).map((p, idx) => {
                if (idx !== 0 || typeof p?.html !== 'string') return p;
                const nextHtml = p.html.replace(
                  /(<img\b[^>]*class=["'][^"']*sheet-kop-image[^"']*["'][^>]*\bsrc=["'])([^"']+)(["'])/i,
                  `$1${schoolProfile.kopImage}$3`
                );
                return nextHtml === p.html ? p : { ...p, html: nextHtml };
              })
            : patchResult.pages;
          smartDoc = {
            ...smartDoc,
            pages: swappedPages,
            meta: patchResult.meta || smartDoc.meta,
            targetUnitId: schoolProfile.unitId,
            schoolProfile,
            ...(latestState.verification ? { verification: latestState.verification } : {}),
            ...(latestState.qrPlacement ? { qrPlacement: latestState.qrPlacement } : {})
          };
          recordedChanges = patchResult.changes || [];
        }

        store.setState({ smartDocument: smartDoc }, false);
        container.querySelectorAll('[data-smart-switch-unit]').forEach((b) => {
          b.classList.toggle('is-active', b.dataset.smartSwitchUnit === (smartDoc.targetUnitId === 'smp' ? 'smp' : 'smk'));
        });
        hasUnsavedVaultChanges = Boolean(store.getActiveVaultEntry('smart'));
        lastLocalSavedTime = new Date().toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' });
        updateSmartSaveIndicator();
        renderAllSmartPages(smartDoc.pages);
        return {
          appliedCount: appliedCount || recordedChanges.length || 1,
          changes: recordedChanges,
          warnings: recordedWarnings,
          undoBackup: { workspace: 'smart-canvas', prevSmartDocument: prevSmart, prevOpts }
        };
      },
      onUndoAction: (backup) => {
        if (backup?.prevOpts) {
          store.updateLetterOptions(backup.prevOpts);
          syncGlobalPrintPageStyle(store.getLetterOptions());
          syncSmartRibbonFromOptions(store.getLetterOptions());
        }
        if (backup?.prevSmartDocument) {
          smartDoc = backup.prevSmartDocument;
          store.setState({ smartDocument: smartDoc }, false);
          renderAllSmartPages(smartDoc.pages);
        }
      },
      onQuickAction: async (act) => {
        if (act === 'polish') {
          const rawText = collectLivePagesData()
            .map(p => (p.html || '').replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim())
            .join('\n\n')
            .trim();
          if (!rawText) return;
          showToast('AI sedang merapihkan naskah menjadi format surat dinas resmi...', 'info');
          try {
            const polishedModel = await polishMessyDocumentWithAi(rawText, {
              ...store.getLetterOptions(),
              schoolProfile: store.getSchoolProfile()
            });
            pushUndoSnapshot();
            if (polishedModel.pageSetup) {
              store.updateLetterOptions(polishedModel.pageSetup);
              syncGlobalPrintPageStyle(store.getLetterOptions());
              syncSmartRibbonFromOptions(store.getLetterOptions());
            }
            const converted = docModelToSmartPages(polishedModel, store.getSchoolProfile());
            smartDoc = { pages: converted.pages, meta: converted.meta };
            store.setState({ smartDocument: smartDoc }, false);
            renderAllSmartPages(smartDoc.pages);
            showToast('Naskah berhasil dirapihkan menjadi format surat resmi.', 'success');
          } catch (err) {
            showToast('Gagal merapihkan: ' + err.message, 'error');
          }
        } else if (act === 'puebi') {
          runSmartAiEdit('Perbaiki seluruh kata, imbuhan, tanda baca, dan kalimat surat ini ke standar resmi kedinasan PUEBI tanpa mengubah substansi maupun rincian tabel.');
        } else if (act === 'today') {
          const todayStr = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
          runSmartAiEdit(`Perbarui tanggal tanda tangan surat ini ke tanggal hari ini: ${todayStr}. Pertahankan isi lainnya.`);
        }
      },
      onClose: () => setCopilotVisible(false),
      onOpenVault: () => document.querySelector('.nav-tab[data-tab="vault"]')?.click()
    });
  }

  // Contextual Floating Selection Toolbar saat teks diseleksi di Word Pro
  attachFloatingSelectionToolbar({
    scopeEl: pagesStack,
    onCommand: (cmd, val) => execSmartCommand(cmd, val),
    onAskAiSelection: (selectedText) => {
      setCopilotVisible(true);
      smartCopilotCtrl?.focusWithSelection(selectedText);
    }
  });

  // =========================================================================
  // MODALS: FORMAT KERTAS, GALERI KOP, SISIPKAN TABEL, SIMPAN GUDANG, SURAT KELUAR
  // =========================================================================

  function closeSmartModal() {
    modalRoot.innerHTML = '';
  }

  container.querySelector('#smart-btn-format-modal')?.addEventListener('click', () => {
    const o = normalizePageSetupOptions(store.getLetterOptions());
    const m = o.margins || { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 };
    const pn = o.pageNumbering || PAGE_NUMBERING_DEFAULT;
    const hf = normalizeHeaderFooter(o.headerFooter || HEADER_FOOTER_DEFAULT);
    const wm = normalizeWatermark(o.watermark || WATERMARK_DEFAULT);
    modalRoot.innerHTML = `
      <div class="modal-overlay">
        <div class="modal-box" style="max-width: 620px;">
          <div class="modal-header">
            <h3>Pengaturan Halaman, Header/Footer &amp; Watermark</h3>
            <button class="btn-icon" id="smart-modal-close">✕</button>
          </div>
          <div class="modal-body" style="display:grid; gap:12px; max-height:70vh; overflow-y:auto;">
            <div style="display:grid; grid-template-columns:1fr 1fr; gap:10px;">
              <div>
                <label class="form-label">Ukuran Kertas</label>
                <select id="sm-paper" class="form-input">
                  <option value="a4" ${o.paperSize === 'a4' ? 'selected' : ''}>A4</option>
                  <option value="f4" ${o.paperSize === 'f4' ? 'selected' : ''}>F4 / Folio</option>
                  <option value="letter" ${o.paperSize === 'letter' ? 'selected' : ''}>Letter</option>
                  <option value="legal" ${o.paperSize === 'legal' ? 'selected' : ''}>Legal</option>
                </select>
              </div>
              <div>
                <label class="form-label">Orientasi</label>
                <select id="sm-orient" class="form-input">
                  <option value="portrait" ${o.orientation !== 'landscape' ? 'selected' : ''}>Potret</option>
                  <option value="landscape" ${o.orientation === 'landscape' ? 'selected' : ''}>Lanskap</option>
                </select>
              </div>
            </div>
            <div style="display:grid; grid-template-columns:repeat(4,1fr); gap:8px;">
              <div><label class="form-label">Atas (cm)</label><input type="number" step="0.1" id="sm-top" class="form-input" value="${m.top}"></div>
              <div><label class="form-label">Bawah (cm)</label><input type="number" step="0.1" id="sm-bottom" class="form-input" value="${m.bottom}"></div>
              <div><label class="form-label">Kiri (cm)</label><input type="number" step="0.1" id="sm-left" class="form-input" value="${m.left}"></div>
              <div><label class="form-label">Kanan (cm)</label><input type="number" step="0.1" id="sm-right" class="form-input" value="${m.right}"></div>
            </div>
            <div style="display:grid; grid-template-columns:2fr 1fr 1fr 1fr; gap:8px;">
              <div>
                <label class="form-label">Font Utama</label>
                <select id="sm-font-family" class="form-input">
                  ${SUPPORTED_FONT_FAMILIES.map(f =>
                    `<option value="${f}" ${o.fontFamily === f ? 'selected' : ''}>${f}</option>`
                  ).join('')}
                </select>
              </div>
              <div>
                <label class="form-label">Ukuran (pt)</label>
                <select id="sm-font-size" class="form-input">
                  ${['9', '10', '11', '12', '13', '14', '16', '18'].map(sz =>
                    `<option value="${sz}" ${String(o.fontSize) === sz ? 'selected' : ''}>${sz} pt</option>`
                  ).join('')}
                </select>
              </div>
              <div>
                <label class="form-label">Spasi Baris</label>
                <select id="sm-line-spacing" class="form-input">
                  <option value="1.0" ${String(o.lineSpacing) === '1.0' ? 'selected' : ''}>1,0</option>
                  <option value="1.15" ${String(o.lineSpacing) === '1.15' ? 'selected' : ''}>1,15</option>
                  <option value="1.5" ${String(o.lineSpacing) === '1.5' ? 'selected' : ''}>1,5</option>
                  <option value="2.0" ${String(o.lineSpacing) === '2.0' ? 'selected' : ''}>2,0</option>
                </select>
              </div>
              <div>
                <label class="form-label">Jarak Paragraf</label>
                <select id="sm-para-spacing" class="form-input">
                  ${['0', '3', '6', '8', '12'].map(pt =>
                    `<option value="${pt}" ${String(o.paragraphSpacing) === pt ? 'selected' : ''}>${pt} pt</option>`
                  ).join('')}
                </select>
              </div>
            </div>
            <div style="padding:10px;background:#f8fafc;border:1px solid #cbd5e1;border-radius:8px;display:grid;gap:8px;">
              <label style="display:flex;align-items:center;gap:8px;font-weight:600;font-size:12.5px;cursor:pointer;">
                <input type="checkbox" id="sm-pn-enabled" ${pn.enabled ? 'checked' : ''} style="width:16px;height:16px;">
                <span>Tampilkan Nomor Halaman Otomatis (Kanvas, Cetak &amp; .docx)</span>
              </label>
              <div style="display:grid;grid-template-columns:1.2fr 1.2fr 0.8fr;gap:8px;">
                <div>
                  <label class="form-label">Posisi</label>
                  <select id="sm-pn-pos" class="form-input">
                    <option value="bottom-center" ${pn.position === 'bottom-center' ? 'selected' : ''}>Bawah Tengah</option>
                    <option value="bottom-right" ${pn.position === 'bottom-right' ? 'selected' : ''}>Bawah Kanan</option>
                    <option value="top-right" ${pn.position === 'top-right' ? 'selected' : ''}>Atas Kanan</option>
                  </select>
                </div>
                <div>
                  <label class="form-label">Format Nomor</label>
                  <select id="sm-pn-fmt" class="form-input">
                    <option value="decimal" ${pn.format === 'decimal' ? 'selected' : ''}>1, 2, 3 (Angka)</option>
                    <option value="lowerRoman" ${pn.format === 'lowerRoman' ? 'selected' : ''}>i, ii, iii (Romawi Kecil)</option>
                    <option value="upperRoman" ${pn.format === 'upperRoman' ? 'selected' : ''}>I, II, III (Romawi Besar)</option>
                  </select>
                </div>
                <div>
                  <label class="form-label">Mulai Dari</label>
                  <input type="number" min="1" max="999" id="sm-pn-start" class="form-input" value="${pn.startAt || 1}">
                </div>
              </div>
            </div>
            <div style="padding:10px;background:#f8fafc;border:1px solid #cbd5e1;border-radius:8px;display:grid;gap:8px;">
              <div style="font-weight:700;font-size:12.5px;color:#0f172a;">Header &amp; Footer Teks Kustom (Berulang Tiap Halaman)</div>
              <div style="display:grid;grid-template-columns:2fr 1fr;gap:8px;">
                <div>
                  <label class="form-label">Teks Header Atas</label>
                  <input type="text" id="sm-hf-header-text" class="form-input" placeholder="Mis. Berkas Resmi SMK IT Al-Hawari" value="${escapeHtmlText(hf.headerText)}">
                </div>
                <div>
                  <label class="form-label">Rata Header</label>
                  <select id="sm-hf-header-align" class="form-input">
                    <option value="left" ${hf.headerAlign === 'left' ? 'selected' : ''}>Kiri</option>
                    <option value="center" ${hf.headerAlign === 'center' ? 'selected' : ''}>Tengah</option>
                    <option value="right" ${hf.headerAlign === 'right' ? 'selected' : ''}>Kanan</option>
                  </select>
                </div>
              </div>
              <div style="display:grid;grid-template-columns:2fr 1fr;gap:8px;">
                <div>
                  <label class="form-label">Teks Footer Bawah</label>
                  <input type="text" id="sm-hf-footer-text" class="form-input" placeholder="Mis. Arsip Tata Usaha · Hal." value="${escapeHtmlText(hf.footerText)}">
                </div>
                <div>
                  <label class="form-label">Rata Footer</label>
                  <select id="sm-hf-footer-align" class="form-input">
                    <option value="left" ${hf.footerAlign === 'left' ? 'selected' : ''}>Kiri</option>
                    <option value="center" ${hf.footerAlign === 'center' ? 'selected' : ''}>Tengah</option>
                    <option value="right" ${hf.footerAlign === 'right' ? 'selected' : ''}>Kanan</option>
                  </select>
                </div>
              </div>
              <label style="display:flex;align-items:center;gap:8px;font-size:12px;cursor:pointer;">
                <input type="checkbox" id="sm-hf-first-page" ${hf.showOnFirstPage ? 'checked' : ''} style="width:15px;height:15px;">
                <span>Tampilkan Header/Footer pada Halaman 1 (Surat berkop biasanya dimatikan untuk Hal 1)</span>
              </label>
            </div>
            <div style="padding:10px;background:#f8fafc;border:1px solid #cbd5e1;border-radius:8px;display:grid;gap:8px;">
              <label style="display:flex;align-items:center;gap:8px;font-weight:700;font-size:12.5px;cursor:pointer;color:#0f172a;">
                <input type="checkbox" id="sm-wm-enabled" ${wm.enabled ? 'checked' : ''} style="width:16px;height:16px;">
                <span>Tampilkan Watermark Diagonal Dokumen (Kanvas, PDF Vektor &amp; .docx)</span>
              </label>
              <div style="display:grid;grid-template-columns:1fr 1.2fr 0.7fr 0.7fr;gap:8px;">
                <div>
                  <label class="form-label">Preset Cepat</label>
                  <select id="sm-wm-preset" class="form-input">
                    <option value="">Kustom</option>
                    <option value="DRAFT" ${wm.text === 'DRAFT' ? 'selected' : ''}>DRAFT</option>
                    <option value="RAHASIA" ${wm.text === 'RAHASIA' ? 'selected' : ''}>RAHASIA</option>
                    <option value="SALINAN" ${wm.text === 'SALINAN' ? 'selected' : ''}>SALINAN</option>
                    <option value="ARSIP SEKOLAH" ${wm.text === 'ARSIP SEKOLAH' ? 'selected' : ''}>ARSIP SEKOLAH</option>
                  </select>
                </div>
                <div>
                  <label class="form-label">Teks Watermark</label>
                  <input type="text" id="sm-wm-text" class="form-input" value="${escapeHtmlText(wm.text || 'DRAFT')}">
                </div>
                <div>
                  <label class="form-label">Warna</label>
                  <input type="color" id="sm-wm-color" class="form-input" value="${wm.color || '#94A3B8'}" style="padding:2px;height:34px;">
                </div>
                <div>
                  <label class="form-label">Opasitas</label>
                  <select id="sm-wm-opacity" class="form-input">
                    <option value="0.1" ${Math.abs((wm.opacity || 0.16) - 0.1) < 0.03 ? 'selected' : ''}>Tipis (10%)</option>
                    <option value="0.16" ${Math.abs((wm.opacity || 0.16) - 0.16) < 0.03 ? 'selected' : ''}>Sedang (16%)</option>
                    <option value="0.25" ${Math.abs((wm.opacity || 0.16) - 0.25) < 0.03 ? 'selected' : ''}>Tebal (25%)</option>
                  </select>
                </div>
              </div>
            </div>
          </div>
          <div class="modal-footer">
            <button class="btn btn-secondary" id="smart-modal-cancel">Batal</button>
            <button class="btn btn-primary" id="smart-modal-apply">Terapkan Format</button>
          </div>
        </div>
      </div>`;
    const wmPresetSel = modalRoot.querySelector('#sm-wm-preset');
    const wmTextInp = modalRoot.querySelector('#sm-wm-text');
    const wmEnabledChk = modalRoot.querySelector('#sm-wm-enabled');
    wmPresetSel?.addEventListener('change', () => {
      if (wmPresetSel.value && wmTextInp) {
        wmTextInp.value = wmPresetSel.value;
        if (wmEnabledChk) wmEnabledChk.checked = true;
      }
    });
    if (focusNextPageModalTarget) {
      const targetFocus = modalRoot.querySelector(focusNextPageModalTarget);
      focusNextPageModalTarget = null;
      if (targetFocus) {
        requestAnimationFrame(() => {
          targetFocus.scrollIntoView?.({ block: 'center' });
          targetFocus.focus?.();
        });
      }
    }
    modalRoot.querySelector('#smart-modal-close').onclick = closeSmartModal;
    modalRoot.querySelector('#smart-modal-cancel').onclick = closeSmartModal;
    modalRoot.querySelector('#smart-modal-apply').onclick = () => {
      store.updateLetterOptions({
        paperSize: modalRoot.querySelector('#sm-paper').value,
        orientation: modalRoot.querySelector('#sm-orient').value,
        margins: {
          top: Number(modalRoot.querySelector('#sm-top').value) || 2.0,
          bottom: Number(modalRoot.querySelector('#sm-bottom').value) || 2.0,
          left: Number(modalRoot.querySelector('#sm-left').value) || 2.5,
          right: Number(modalRoot.querySelector('#sm-right').value) || 2.0
        },
        fontFamily: modalRoot.querySelector('#sm-font-family').value,
        fontSize: modalRoot.querySelector('#sm-font-size').value,
        lineSpacing: modalRoot.querySelector('#sm-line-spacing').value,
        paragraphSpacing: modalRoot.querySelector('#sm-para-spacing').value,
        pageNumbering: {
          enabled: Boolean(modalRoot.querySelector('#sm-pn-enabled').checked),
          position: modalRoot.querySelector('#sm-pn-pos').value,
          format: modalRoot.querySelector('#sm-pn-fmt').value,
          startAt: Math.max(1, parseInt(modalRoot.querySelector('#sm-pn-start').value || '1', 10) || 1)
        },
        headerFooter: {
          headerText: modalRoot.querySelector('#sm-hf-header-text')?.value || '',
          headerAlign: modalRoot.querySelector('#sm-hf-header-align')?.value || 'right',
          footerText: modalRoot.querySelector('#sm-hf-footer-text')?.value || '',
          footerAlign: modalRoot.querySelector('#sm-hf-footer-align')?.value || 'left',
          showOnFirstPage: Boolean(modalRoot.querySelector('#sm-hf-first-page')?.checked)
        },
        watermark: {
          enabled: Boolean(modalRoot.querySelector('#sm-wm-enabled')?.checked),
          text: modalRoot.querySelector('#sm-wm-text')?.value || 'DRAFT',
          color: modalRoot.querySelector('#sm-wm-color')?.value || '#94A3B8',
          opacity: Number(modalRoot.querySelector('#sm-wm-opacity')?.value || 0.16)
        }
      });
      syncGlobalPrintPageStyle(store.getLetterOptions());
      syncSmartRibbonFromOptions(store.getLetterOptions());
      closeSmartModal();
      renderAllSmartPages(collectLivePagesData());
      showToast('Pengaturan halaman, header/footer & watermark diterapkan.', 'success');
    };
  });

  function openKopGalleryModal() {
    const gallery = store.getKopGallery();
    const curSmart = store.getState().smartDocument;
    const curEffective = curSmart?.schoolProfile || store.getEffectiveSchoolForDocument(curSmart || getActiveSmartDocModel()) || store.getSchoolProfile();
    const curKop = curEffective.kopImage || DEFAULT_KOP_DATA_URL;
    modalRoot.innerHTML = `
      <div class="modal-overlay">
        <div class="modal-box" style="max-width: 680px;">
          <div class="modal-header">
            <h3>Galeri Kop Surat Sekolah (SMP &amp; SMK)</h3>
            <button class="btn-icon" id="smart-modal-close">✕</button>
          </div>
          <div class="modal-body" style="max-height:60vh; overflow-y:auto; display:grid; gap:10px;">
            <div style="display:flex; justify-content:space-between; align-items:center;">
              <span style="font-size:12px; color:#475569;">Pilih kop surat resmi SMP/SMK atau unggah gambar kop PNG/JPG kustom:</span>
              <button class="btn btn-sm btn-secondary" id="sm-kop-upload-btn">${ICON_UPLOAD} Unggah Kop</button>
            </div>
            ${gallery.map(item => `
              <div style="border:2px solid ${item.dataUrl === curKop ? '#15803d' : '#e2e8f0'}; border-radius:10px; padding:10px; background:#fff;">
                <img src="${item.dataUrl}" style="width:100%; max-height:110px; object-fit:contain; border-bottom:1px solid #f1f5f9; margin-bottom:6px;">
                <div style="display:flex; justify-content:space-between; align-items:center;">
                  <strong style="font-size:13px;">${escapeHtmlText(item.name)}</strong>
                  <button class="btn btn-sm ${item.dataUrl === curKop ? 'btn-primary' : 'btn-secondary'}" data-pick-kop="${item.id}">
                    ${item.dataUrl === curKop ? 'Sedang Aktif' : 'Gunakan Kop Ini'}
                  </button>
                </div>
              </div>`).join('')}
          </div>
        </div>
      </div>`;
    modalRoot.querySelector('#smart-modal-close').onclick = closeSmartModal;
    modalRoot.querySelector('#sm-kop-upload-btn').onclick = () => {
      container.querySelector('#smart-kop-upload-input').click();
    };
    modalRoot.querySelectorAll('[data-pick-kop]').forEach((btn) => {
      btn.onclick = () => {
        const picked = gallery.find(k => k.id === btn.dataset.pickKop);
        const pickedUnit = picked?.unitId === 'smp' || /\bsmp\b|kop-smp/i.test(`${picked?.id || ''} ${picked?.name || ''}`) ? 'smp' : 'smk';
        const targetSchool = {
          ...resolveSchoolProfileForUnit(pickedUnit, store.getState().schoolProfile, gallery),
          ...(picked?.dataUrl ? { kopImage: picked.dataUrl } : {})
        };
        const curSt = store.getState();
        store.applyKopFromGallery(btn.dataset.pickKop);
        if (curSt.smartDocument) {
          smartDoc = {
            ...smartDoc,
            ...curSt.smartDocument,
            targetUnitId: pickedUnit,
            schoolProfile: targetSchool
          };
          store.setState({ smartDocument: smartDoc }, false);
        }
        container.querySelectorAll('[data-smart-switch-unit]').forEach((b) => {
          b.classList.toggle('is-active', b.dataset.smartSwitchUnit === pickedUnit);
        });
        syncGlobalPrintPageStyle(store.getLetterOptions());
        closeSmartModal();
        renderAllSmartPages(collectLivePagesData());
        showToast(`Kop surat ${pickedUnit.toUpperCase()} berhasil diperbarui.`, 'success');
      };
    });
  }

  container.querySelector('#smart-btn-kop-gallery')?.addEventListener('click', openKopGalleryModal);
  container.querySelector('#smart-btn-quick-upload-kop')?.addEventListener('click', () => {
    container.querySelector('#smart-kop-upload-input')?.click();
  });
  container.querySelector('#smart-kop-upload-input')?.addEventListener('change', (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      const added = store.addKopGalleryEntry({
        name: file.name.replace(/\.[^.]+$/, ''),
        dataUrl: reader.result,
        category: 'Unggahan'
      });
      store.applyKopFromGallery(added.id);
      syncGlobalPrintPageStyle(store.getLetterOptions());
      closeSmartModal();
      renderAllSmartPages(collectLivePagesData());
      showToast('Kop surat berhasil diunggah dan diterapkan.', 'success');
    };
    reader.readAsDataURL(file);
    e.target.value = '';
  });

  // Shortcut 1-klik Tabel Rincian Identitas Tanpa Garis (Nama : ..., NIP/NIS : ..., Jabatan : ...)
  container.querySelector('#smart-btn-insert-rincian')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#smart-btn-insert-rincian')?.addEventListener('click', () => {
    pushUndoSnapshot();
    const html = `
<table class="smart-identity-table smart-word-table smart-table-none" data-border-style="none" data-header-shading="false" data-header-bold="false" data-col-widths="28,4,68" style="width:100%;border-collapse:collapse;border:none;margin:6pt 0 8pt 18pt;font-family:'Times New Roman',serif;font-size:12pt;">
  <colgroup><col style="width:28%;"><col style="width:4%;"><col style="width:68%;"></colgroup>
  <tbody>
    <tr><td style="border:none;padding:1.5pt 4pt 1.5pt 0;vertical-align:top;">Nama Lengkap</td><td style="border:none;padding:1.5pt 4pt;vertical-align:top;">:</td><td style="border:none;padding:1.5pt 0;vertical-align:top;"><strong>[Isi Nama Lengkap]</strong></td></tr>
    <tr><td style="border:none;padding:1.5pt 4pt 1.5pt 0;vertical-align:top;">NIP / NUPTK / NIS</td><td style="border:none;padding:1.5pt 4pt;vertical-align:top;">:</td><td style="border:none;padding:1.5pt 0;vertical-align:top;">[Isi Nomor Identitas]</td></tr>
    <tr><td style="border:none;padding:1.5pt 4pt 1.5pt 0;vertical-align:top;">Jabatan / Kelas</td><td style="border:none;padding:1.5pt 4pt;vertical-align:top;">:</td><td style="border:none;padding:1.5pt 0;vertical-align:top;">[Isi Jabatan atau Kelas]</td></tr>
    <tr><td style="border:none;padding:1.5pt 4pt 1.5pt 0;vertical-align:top;">Keterangan</td><td style="border:none;padding:1.5pt 4pt;vertical-align:top;">:</td><td style="border:none;padding:1.5pt 0;vertical-align:top;">[Isi Keperluan / Alamat]</td></tr>
  </tbody>
</table><p><br></p>`.trim();
    syncGlobalPrintPageStyle(store.getLetterOptions());
    execSmartCommand('insertHTML', html);
    scheduleReflowPagination();
    schedulePersistSmartDoc();
    showToast('Tabel rincian identitas (Nama : ...) berhasil disisipkan.', 'success');
  });

  // Shortcut 1-klik Tata Letak 2 Kolom Berdampingan (Tanpa Garis)
  container.querySelector('#smart-btn-insert-2col')?.addEventListener('click', () => {
    const html = `
<table class="smart-word-table smart-table-none" data-border-style="none" data-header-shading="false" data-header-bold="false" data-col-widths="50,50">
  <colgroup><col style="width: 50%;"><col style="width: 50%;"></colgroup>
  <tbody>
    <tr>
      <td><p><strong>Keterangan / Catatan Kiri:</strong></p><p>Isi teks kolom sebelah kiri...</p></td>
      <td style="text-align: center;"><p>Garut, ${escapeHtmlText(new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' }))}</p><p>${escapeHtmlText(store.getSchoolProfile().principalTitle || 'Kepala SMK IT Al-Hawari')}</p><p><br></p><p><br></p><p><strong><u>${escapeHtmlText(store.getSchoolProfile().principalName || 'Dian Nurhadian, S.Pd.')}</u></strong></p></td>
    </tr>
  </tbody>
</table><p><br></p>`.trim();
    syncGlobalPrintPageStyle(store.getLetterOptions());
    execSmartCommand('insertHTML', html);
    showToast('Tata letak 2 kolom berdampingan tanpa garis berhasil disisipkan.', 'success');
  });

  // Wizard Template Resmi Surat Tugas & SPPD (3 Halaman 1:1 Microsoft Word)
  function openSuratTugasSppdModal() {
    const activeDocModel = getActiveSmartDocModel();
    const initialSchool = store.getEffectiveSchoolForDocument(activeDocModel) || store.getSchoolProfile();
    const initialUnit = initialSchool?.unitId === 'smp' ? 'smp' : 'smk';
    const opts = store.getLetterOptions();
    const todayStr = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
    const nextNum = generateLetterNumber({
      typeCode: 'ST',
      schoolCode: initialUnit === 'smp' ? 'SMPITA' : 'SMKITA',
      sequence: store.getNextOutgoingSequence()
    });

    modalRoot.innerHTML = `
      <div class="modal-overlay">
        <div class="modal-box" style="max-width: 640px; max-height: 90vh; overflow-y: auto;">
          <div class="modal-header" style="background: #f0fdf4; border-bottom-color: #bbf7d0;">
            <h3 style="color: #14532d;">${ICON_TARGET} Template Resmi Surat Tugas &amp; SPPD (1:1 Word)</h3>
            <button class="btn-icon" id="smart-modal-close">✕</button>
          </div>
          <div class="modal-body" style="display:grid; gap:10px;">
            <div style="display:grid; grid-template-columns:1fr 1fr; gap:10px;">
              <div>
                <label class="form-label">Unit Sekolah / Kop / Kepsek</label>
                <select id="sppd-wiz-unit" class="form-input">
                  <option value="smk" ${initialUnit === 'smk' ? 'selected' : ''}>SMK IT Al-Hawari (Dian Nurhamdani, S.Pd.)</option>
                  <option value="smp" ${initialUnit === 'smp' ? 'selected' : ''}>SMP IT Al-Hawari - Cibiuk (Yangyang Budiman, S.Pd.)</option>
                </select>
              </div>
              <div>
                <label class="form-label">Paket Halaman Dokumen</label>
                <select id="sppd-wiz-pkg" class="form-input">
                  <option value="both" selected>Surat Tugas + SPPD Lengkap (3 Halaman)</option>
                  <option value="st">Surat Tugas Saja (1 Halaman)</option>
                  <option value="sppd">SPPD + Halaman Keterangan Saja (2 Halaman)</option>
                </select>
              </div>
            </div>
            <div style="display:grid; grid-template-columns:1fr 1fr; gap:10px;">
              <div>
                <label class="form-label">Ukuran Kertas Cetak</label>
                <select id="sppd-wiz-paper" class="form-input">
                  <option value="f4" ${(opts.paperSize || 'f4') === 'f4' ? 'selected' : ''}>F4 / Folio (21,5 x 33 cm)</option>
                  <option value="a4" ${opts.paperSize === 'a4' ? 'selected' : ''}>A4 (21 x 29,7 cm)</option>
                </select>
              </div>
              <div>
                <label class="form-label">Nomor Surat Tugas</label>
                <input id="sppd-wiz-nomor" class="form-input" value="${escapeHtmlText(nextNum)}" />
              </div>
            </div>
            <div>
              <label class="form-label">Daftar Pegawai / Guru yang Ditugaskan (1 baris per orang: Nama | Jabatan)</label>
              <div style="margin-bottom:6px; padding:8px; background:#f8fafc; border:1px solid #e2e8f0; border-radius:8px;">
                <div style="display:flex; justify-content:space-between; align-items:center; gap:8px; margin-bottom:6px;">
                  <span style="font-size:11.5px; font-weight:700; color:#156c3b;">Pilih Cepat dari Data Guru (${store.getStaffDirectory().length} Guru):</span>
                  <input id="sppd-wiz-staff-filter" type="search" class="form-input" placeholder="Cari guru..." style="height:26px; width:165px; font-size:11.5px; padding:2px 8px;" />
                </div>
                <div id="sppd-wiz-staff-chips" style="display:flex; flex-wrap:wrap; gap:5px; max-height:92px; overflow-y:auto;">
                  ${store.getStaffDirectory().map(t => `
                    <button type="button" class="btn btn-sm btn-secondary sppd-pick-teacher-chip" data-name="${escapeHtmlText(t.name)}" data-role="${escapeHtmlText(t.role || 'Guru')}" style="font-size:11px; padding:2px 8px; height:auto;">+ ${escapeHtmlText(t.name)}</button>
                  `).join('')}
                </div>
              </div>
              <textarea id="sppd-wiz-assignees" class="form-input" rows="3">Taufik Dwi Setyo Ramadhan, S.Pd. | Guru
Siti Laras Maemunah, S.Pd. | Guru</textarea>
            </div>
            <div style="display:grid; grid-template-columns:1fr 1fr; gap:10px;">
              <div>
                <label class="form-label">Maksud Tugas (di Surat Tugas)</label>
                <input id="sppd-wiz-maksud-st" class="form-input" value="Penjemputan Peserta Didik PKL" />
              </div>
              <div>
                <label class="form-label">Tujuan Lokasi / Instansi</label>
                <input id="sppd-wiz-lokasi" class="form-input" value="DRAGON MOTION PICTURE ASIA" />
              </div>
            </div>
            <div>
              <label class="form-label">Maksud Perjalanan Dinas (Poin 6 SPPD)</label>
              <input id="sppd-wiz-maksud-sppd" class="form-input" value="Penjemputan siswa kelas 12 Multimedia ke tempat PKL" />
            </div>
            <div style="display:grid; grid-template-columns:1fr 1fr 1fr; gap:10px;">
              <div>
                <label class="form-label">Kendaraan</label>
                <input id="sppd-wiz-kendaraan" class="form-input" value="Mobil" />
              </div>
              <div>
                <label class="form-label">Jenis Kendaraan (Hal 3)</label>
                <input id="sppd-wiz-jenis-kend" class="form-input" value="Roda 4" />
              </div>
              <div>
                <label class="form-label">Lama Perjalanan (Hari)</label>
                <input id="sppd-wiz-lama" class="form-input" value="1" />
              </div>
            </div>
            <div style="display:grid; grid-template-columns:1fr 1fr 1fr; gap:10px;">
              <div>
                <label class="form-label">Tanggal Surat</label>
                <input id="sppd-wiz-tgl-surat" class="form-input" value="${escapeHtmlText(todayStr)}" />
              </div>
              <div>
                <label class="form-label">Tanggal Berangkat</label>
                <input id="sppd-wiz-tgl-berangkat" class="form-input" value="${escapeHtmlText(todayStr)}" />
              </div>
              <div>
                <label class="form-label">Tanggal Kembali</label>
                <input id="sppd-wiz-tgl-kembali" class="form-input" value="${escapeHtmlText(todayStr)}" />
              </div>
            </div>
            <div style="display:grid; grid-template-columns:1fr 1fr; gap:10px;">
              <div>
                <label class="form-label">Tempat Tiba (Pojok Bawah Hal 1)</label>
                <input id="sppd-wiz-tiba" class="form-input" value="Dragon Motion Picture" />
              </div>
              <div>
                <label class="form-label">Pemberi Perintah / Penanda Tangan</label>
                <input id="sppd-wiz-pemberi" class="form-input" value="${escapeHtmlText(initialSchool.principalName || 'Dian Nurhamdani, S.Pd.')}" />
              </div>
            </div>
          </div>
          <div class="modal-footer">
            <button class="btn btn-secondary" id="smart-modal-cancel">Batal</button>
            <button class="btn btn-primary" id="sppd-wiz-apply">✨ Terapkan ke Kanvas Word Pro (1:1)</button>
          </div>
        </div>
      </div>`;
    modalRoot.querySelector('#smart-modal-close').onclick = closeSmartModal;
    modalRoot.querySelector('#smart-modal-cancel').onclick = closeSmartModal;
    const sppdUnitEl = modalRoot.querySelector('#sppd-wiz-unit');
    const sppdNomorEl = modalRoot.querySelector('#sppd-wiz-nomor');
    const sppdPemberiEl = modalRoot.querySelector('#sppd-wiz-pemberi');
    sppdUnitEl?.addEventListener('change', () => {
      const pickedUnit = sppdUnitEl.value === 'smp' ? 'smp' : 'smk';
      const st = store.getState();
      const unitSchool = resolveSchoolProfileForUnit(pickedUnit, st.schoolProfile, st.kopGallery || []);
      if (sppdPemberiEl) sppdPemberiEl.value = unitSchool.principalName || '';
      if (sppdNomorEl) {
        sppdNomorEl.value = generateLetterNumber({
          typeCode: 'ST',
          schoolCode: pickedUnit === 'smp' ? 'SMPITA' : 'SMKITA',
          sequence: store.getNextOutgoingSequence()
        });
      }
    });
    const sppdAssigneesEl = modalRoot.querySelector('#sppd-wiz-assignees');
    const sppdStaffFilterEl = modalRoot.querySelector('#sppd-wiz-staff-filter');
    sppdStaffFilterEl?.addEventListener('input', () => {
      const q = sppdStaffFilterEl.value.trim();
      modalRoot.querySelectorAll('.sppd-pick-teacher-chip').forEach(chip => {
        const label = `${chip.dataset.name || ''} ${chip.dataset.role || ''}`;
        chip.style.display = (!q || matchesSmartQuery(label, q) > 0) ? '' : 'none';
      });
    });
    modalRoot.querySelectorAll('.sppd-pick-teacher-chip').forEach(chip => {
      chip.addEventListener('click', () => {
        if (!sppdAssigneesEl) return;
        const name = chip.dataset.name || '';
        const role = chip.dataset.role || 'Guru';
        const line = `${name} | ${role}`;
        const lines = sppdAssigneesEl.value.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
        const already = lines.some(l => l.toLowerCase().startsWith(name.toLowerCase()));
        if (!already) {
          lines.push(line);
          sppdAssigneesEl.value = lines.join('\n');
        } else {
          sppdAssigneesEl.value = lines.filter(l => !l.toLowerCase().startsWith(name.toLowerCase())).join('\n');
        }
      });
    });
    modalRoot.querySelector('#sppd-wiz-apply').onclick = () => {
      const pkg = modalRoot.querySelector('#sppd-wiz-pkg').value;
      const paperSize = modalRoot.querySelector('#sppd-wiz-paper').value || 'f4';
      const curOpts = store.getLetterOptions();
      store.updateLetterOptions({ paperSize });
      const paperSelect = container.querySelector('#smart-paper-select');
      if (paperSelect) paperSelect.value = paperSize;

      const formData = {
        nomorSurat: modalRoot.querySelector('#sppd-wiz-nomor').value.trim(),
        assignees: modalRoot.querySelector('#sppd-wiz-assignees').value,
        maksudTugas: modalRoot.querySelector('#sppd-wiz-maksud-st').value.trim(),
        tujuanLokasi: modalRoot.querySelector('#sppd-wiz-lokasi').value.trim(),
        maksudSppd: modalRoot.querySelector('#sppd-wiz-maksud-sppd').value.trim(),
        kendaraan: modalRoot.querySelector('#sppd-wiz-kendaraan').value.trim() || 'Mobil',
        kendaraanSingkat: modalRoot.querySelector('#sppd-wiz-jenis-kend').value.trim() || 'Roda 4',
        lamaHari: modalRoot.querySelector('#sppd-wiz-lama').value.trim() || '1',
        tanggalSurat: modalRoot.querySelector('#sppd-wiz-tgl-surat').value.trim() || todayStr,
        tglBerangkat: modalRoot.querySelector('#sppd-wiz-tgl-berangkat').value.trim() || todayStr,
        tglKembali: modalRoot.querySelector('#sppd-wiz-tgl-kembali').value.trim() || todayStr,
        tempatTiba: modalRoot.querySelector('#sppd-wiz-tiba').value.trim() || 'Dragon Motion Picture',
        pemberiNama: modalRoot.querySelector('#sppd-wiz-pemberi').value.trim() || school.principalName
      };

      pushUndoSnapshot();
      const selectedUnit = modalRoot.querySelector('#sppd-wiz-unit')?.value === 'smp' ? 'smp' : 'smk';
      const stNow = store.getState();
      const unitSchool = resolveSchoolProfileForUnit(selectedUnit, stNow.schoolProfile, stNow.kopGallery || []);
      const docModel = buildSuratTugasSppdDocModel(formData, unitSchool, {
        includeSuratTugas: pkg !== 'sppd',
        includeSppd: pkg !== 'st',
        showKop: curOpts.showKop !== false,
        paperSize,
        orientation: 'portrait',
        margins: curOpts.margins
      });
      docModel.targetUnitId = unitSchool.unitId;
      const converted = docModelToSmartPages(docModel, unitSchool);
      smartDoc = {
        pages: converted.pages,
        meta: converted.meta,
        targetUnitId: unitSchool.unitId,
        schoolProfile: unitSchool
      };
      store.setState({ smartDocument: smartDoc }, false);
      store.setActiveVaultId(null, 'smart');
      syncGlobalPrintPageStyle(store.getLetterOptions());
      closeSmartModal();
      renderAllSmartPages(smartDoc.pages);
      updateSmartVaultBadge?.();
      showToast(`Template Surat Tugas & SPPD (${unitSchool.unitLabel || unitSchool.schoolName}) berhasil diterapkan 1:1 ke Word Pro!`, 'success');
    };
  }

  container.querySelector('#smart-btn-template-sppd')?.addEventListener('click', openSuratTugasSppdModal);

  // Sisipkan Gambar (Upload / Pilih Foto), Garis Pembatas, dan Kotak Sorotan ke Word Pro
  const bodyImgInputEl = container.querySelector('#smart-body-img-input');
  container.querySelector('#smart-btn-insert-image')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#smart-btn-insert-image')?.addEventListener('click', () => {
    bodyImgInputEl?.click();
  });
  bodyImgInputEl?.addEventListener('change', async (e) => {
    const files = [...(e.target.files || [])].filter(f => String(f.type || '').startsWith('image/'));
    if (files.length === 0) return;
    try {
      let htmlInserted = '';
      for (const f of files.slice(0, 4)) {
        const processed = await processEmbeddedImageSource(f, { maxDimensionPx: 1400 });
        htmlInserted += `${buildDocImageFigureHtml({
          src: processed.src,
          widthCm: processed.widthCm,
          heightCm: processed.heightCm,
          alignment: 'center'
        })}<p><br></p>`;
      }
      execSmartCommand('insertHTML', htmlInserted);
      showToast('🖼️ Gambar disisipkan! Klik gambar untuk atur ukuran, posisi & keterangan.', 'success');
    } catch (err) {
      showToast(`Gagal menyisipkan gambar: ${err.message}`, 'error');
    }
    bodyImgInputEl.value = '';
  });

  container.querySelector('#smart-btn-insert-divider')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#smart-btn-insert-divider')?.addEventListener('click', () => {
    execSmartCommand('insertHTML', '<hr class="doc-divider-line"><p><br></p>');
    showToast('➖ Garis pembatas disisipkan.', 'info');
  });

  container.querySelector('#smart-btn-insert-callout')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#smart-btn-insert-callout')?.addEventListener('click', () => {
    execSmartCommand('insertHTML', '<blockquote class="doc-callout-box"><strong>Catatan / Pengumuman Penting:</strong> Tulis isi keterangan penting di sini...</blockquote><p><br></p>');
    showToast('📌 Kotak pengumuman/catatan disisipkan.', 'info');
  });

  // Modal Sisipkan & Kustomisasi Tabel Combo (Gaya MS Word)
  container.querySelector('#smart-btn-insert-table')?.addEventListener('click', () => {
    openCustomTableBuilderModal({
      allowIdentity: true,
      onInsert: (model) => {
        let html = '';
        if (model.type === 'identityTable') {
          const rowsHtml = (model.rows || []).map(r =>
            `<tr><td style="width:30%;">${escapeHtmlText(r.label || '')}</td><td>${escapeHtmlText(r.value || ': ...')}</td></tr>`
          ).join('');
          html = `<table class="smart-identity-table" data-smart-role="identity-table"><tbody>${rowsHtml}</tbody></table><p><br></p>`;
        } else {
          html = `${renderTableBlockToHtml(model)}<p><br></p>`;
        }
        syncGlobalPrintPageStyle(store.getLetterOptions());
        execSmartCommand('insertHTML', html);
        showToast('Tabel kustom berhasil disisipkan. Klik sel mana pun untuk membuka Alat Tabel lengkap.', 'success');
      }
    });
  });

  function hasSmartCanvasContent() {
    const pageEls = [...pagesStack.querySelectorAll('.smart-editable-page')];
    if (pageEls.length > 1) return true;
    return pageEls.some((el) => {
      const txt = (el.innerText || el.textContent || '').replace(/\u00a0/g, ' ').trim();
      if (txt.length > 0) return true;
      return Boolean(el.querySelector('table, img, ul, ol, hr, blockquote, figure'));
    });
  }

  const statusVaultBadgeEl = container.querySelector('#smart-status-vault-badge');

  function updateSmartVaultBadge() {
    renderCanvasVaultBadge(statusVaultBadgeEl, store.getActiveVaultEntry('smart'));
    updateSmartSaveIndicator({ savedToVault: true });
  }
  updateSmartVaultBadge();

  function resetSmartCanvasToEmpty(notify = true) {
    pushUndoSnapshot();
    smartDoc = {
      ...createEmptySmartDocument(),
      isBlankDraft: true,
      updatedAt: new Date().toISOString()
    };
    store.setState({ smartDocument: smartDoc }, false);
    store.setActiveVaultId(null, 'smart');
    store.queuePrivateWorkspaceSync(true);
    hideAiCompareBar();
    renderAllSmartPages(smartDoc.pages);
    updateSmartVaultBadge();
    if (notify) {
      showToast('Lembar Word Pro berhasil dikosongkan ke kertas baru.', 'info');
    }
  }

  function buildCleanSmartPagesSnapshot(docModelRef = null) {
    const cleanPages = collectLivePagesData().map(p => ({
      ...p,
      html: cleanSmartPageHtmlForStorage(p?.html || '')
    }));
    const docSchool = store.getEffectiveSchoolForDocument(docModelRef || smartDoc) || store.getSchoolProfile() || {};
    const liveKopImg = pagesStack?.querySelector('#smart-kop-container .sheet-kop-image, .sheet-kop-image');
    const liveKopSrc = liveKopImg?.getAttribute?.('src') || liveKopImg?.src || '';
    return {
      pages: cleanPages,
      letterOptions: normalizePageSetupOptions(store.getLetterOptions()),
      kopImage: liveKopSrc || docSchool.kopImage || '',
      schoolProfile: {
        unitId: docModelRef?.targetUnitId || docSchool.unitId || store.getActiveUnitId(),
        schoolName: docSchool.schoolName || '',
        principalName: docSchool.principalName || '',
        principalTitle: docSchool.principalTitle || '',
        principalNip: docSchool.principalNip || '',
        city: docSchool.city || ''
      }
    };
  }

  function writeSmartUpdateToEntry(targetEntry, { unlock = false, clearAfterSave = false } = {}) {
    const cleanSnap = buildCleanSmartPagesSnapshot(smartDoc);
    const snap = extractSmartSnapshotFromPages(cleanSnap.pages, store.getSchoolProfile());
    const liveDocModel = getActiveSmartDocModel();
    const summaryText = (snap.blocks || [])
      .filter(b => b.type === 'paragraph' && b.text)
      .map(b => b.text)
      .join(' ')
      .slice(0, 160);

    const versionNote = unlock
      ? 'Buka kunci & simpan perubahan'
      : (lastAiCompareState ? 'Simpan pasca revisi AI' : 'Simpan perubahan (Ctrl+S)');

    store.updateLetterVaultEntry(targetEntry.id, {
      unitId: liveDocModel?.targetUnitId || targetEntry.unitId || store.getActiveUnitId(),
      nomorSurat: snap.nomorSurat || targetEntry.nomorSurat || '-',
      tanggalSurat: snap.signer?.date || targetEntry.tanggalSurat || new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' }),
      targetPerson: snap.tujuan || targetEntry.targetPerson || '-',
      perihal: snap.hal || targetEntry.perihal || targetEntry.title,
      summary: summaryText || targetEntry.summary || 'Dokumen persuratan dari Kanvas Word Pro.',
      preferSmartCanvas: true,
      smartPagesSnapshot: cleanSnap,
      document: liveDocModel,
      uploadedDocx: null,
      ...(unlock ? { isLockedTemplate: false, isMasterTemplate: false } : {})
    }, { versionNote });
    lastLocalSavedTime = new Date().toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' });
    syncGlobalPrintPageStyle(store.getLetterOptions());
    updateSmartVaultBadge();
    if (clearAfterSave) {
      resetSmartCanvasToEmpty(false);
      showToast(`✓ Perubahan disimpan ke "${targetEntry.title}" & kertas dikosongkan!`, 'success');
    } else if (unlock) {
      showToast(`🔓 Kunci dibuka & perubahan disimpan ke "${targetEntry.title}". Anda dapat mengunci Master ⭐ kembali di Gudang Surat.`, 'success');
    } else {
      showToast(`✓ Tersimpan ke "${targetEntry.title}" (Ctrl+S) — file Gudang diperbarui tanpa duplikat.`, 'success');
    }
  }

  function performSmartSave({ clearAfterSave = false } = {}) {
    const activeEntry = store.getActiveVaultEntry('smart');
    if (!activeEntry) {
      openSmartSaveVaultModal({ mode: 'save', clearAfterSave });
      return;
    }
    if (activeEntry.isLockedTemplate || activeEntry.isMasterTemplate) {
      openLockedMasterSaveChoiceModal(modalRoot, activeEntry, {
        clearAfterSave,
        onSaveAsCopy: () => openSmartSaveVaultModal({ mode: 'save-as', clearAfterSave }),
        onUnlockAndSave: () => writeSmartUpdateToEntry(activeEntry, { unlock: true, clearAfterSave })
      });
      return;
    }
    writeSmartUpdateToEntry(activeEntry, { clearAfterSave });
  }

  function openSmartSaveVaultModal({ mode = 'save', clearAfterSave = false } = {}) {
    const isSaveAs = mode === 'save-as';
    const activeEntry = store.getActiveVaultEntry('smart');
    const livePages = collectLivePagesData();
    const liveModel = getActiveSmartDocModel();
    const docSchool = store.getEffectiveSchoolForDocument(liveModel) || store.getSchoolProfile();
    const snap = extractSmartSnapshotFromPages(livePages, docSchool);
    const autoMeta = extractDocumentMetadata({
      docModel: liveModel,
      smartPages: livePages,
      schoolProfile: docSchool,
      fallbackTitle: snap.letterTitle,
      fallbackNomor: snap.nomorSurat,
      fallbackDate: snap.signer?.date || '',
      fallbackPerihal: snap.hal || '',
      fallbackRecipient: snap.tujuan || ''
    });
    const defaultTitle = isSaveAs
      ? `Salinan - ${activeEntry?.title || autoMeta.formattedTitle}`
      : autoMeta.formattedTitle;

    const currentCategory = String(activeEntry?.category || autoMeta.category || 'Surat Dinas Umum').trim();
    const SAVE_FLOPPY_SVG = '<svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><polyline points="17 21 17 13 7 13 7 21"/><polyline points="7 3 7 8 15 8"/></svg>';
    const CLOSE_SVG = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>';
    const SPARK_INPUT_SVG = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 3l1.6 4.9L18.5 9.5l-4.9 1.6L12 16l-1.6-4.9-4.9-1.6 4.9-1.6L12 3z"/><path d="M19 15l.8 2.2L22 18l-2.2.8L19 21l-.8-2.2L16 18l2.2-.8L19 15z"/></svg>';
    const CAL_SVG = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg>';

    modalRoot.innerHTML = `
      <div class="modal-overlay vault-save-overlay">
        <div class="modal-box vault-save-dialog" role="dialog" aria-modal="true" aria-labelledby="sm-vault-modal-title">
          <div class="vault-save-head">
            <h3 id="sm-vault-modal-title">${isSaveAs ? ICON_COPY_DOC : SAVE_FLOPPY_SVG}<span>${clearAfterSave ? 'Simpan ke Gudang Sebelum Mengosongkan' : (isSaveAs ? 'Simpan Salinan Baru ke Gudang Surat' : 'Simpan Dokumen Baru ke Gudang Surat')}</span></h3>
            <button type="button" class="vault-save-close" id="smart-modal-close" aria-label="Tutup">${CLOSE_SVG}</button>
          </div>
          <div class="vault-save-body">
            ${isSaveAs && activeEntry ? `<div class="vault-save-notice">Membuat salinan baru dari <strong>${escapeHtmlText(activeEntry.title)}</strong> agar dokumen asli tetap terjaga.</div>` : ''}
            <div id="sm-v-scan-slot">${buildVaultSaveScanBarHtml()}</div>
            <div class="vault-save-field">
              <label class="vault-save-label" for="sm-v-title">Judul Arsip (Terformat Otomatis)</label>
              <div class="vault-save-input-wrap is-ai-tinted">
                <input id="sm-v-title" class="vault-save-input has-icon-right" value="${escapeHtmlText(defaultTitle)}" autocomplete="off">
                <span class="vault-save-input-icon is-ai" aria-hidden="true">${SPARK_INPUT_SVG}</span>
              </div>
              <div id="sm-v-dup-warn" class="vault-save-warn hidden" role="alert"></div>
            </div>
            <div class="vault-save-grid-2">
              <div class="vault-save-field">
                <label class="vault-save-label" for="sm-v-cat">Kategori</label>
                <select id="sm-v-cat" class="vault-save-select">
                  ${buildVaultCategoryOptionsHtml(currentCategory)}
                </select>
              </div>
              <div class="vault-save-field">
                <label class="vault-save-label" for="sm-v-date">Tanggal Surat</label>
                <div class="vault-save-input-wrap">
                  <input id="sm-v-date" class="vault-save-input has-icon-right" value="${escapeHtmlText(autoMeta.tanggalSurat)}" autocomplete="off">
                  <span class="vault-save-input-icon" aria-hidden="true">${CAL_SVG}</span>
                </div>
              </div>
            </div>
            <div class="vault-save-field">
              <label class="vault-save-label" for="sm-v-person">Atas Nama / Pihak Terkait</label>
              <input id="sm-v-person" class="vault-save-input" value="${escapeHtmlText(autoMeta.recipientName)}" autocomplete="off">
            </div>
            <div class="vault-save-field">
              <label class="vault-save-label" for="sm-v-nomor">Nomor Surat</label>
              <input id="sm-v-nomor" class="vault-save-input is-mono" value="${escapeHtmlText(autoMeta.nomorSurat || snap.nomorSurat)}" autocomplete="off">
            </div>
            <div class="vault-save-field">
              <label class="vault-save-label" for="sm-v-hal">Keperluan / Perihal</label>
              <input id="sm-v-hal" class="vault-save-input" value="${escapeHtmlText(autoMeta.perihal)}" autocomplete="off">
            </div>
          </div>
          <div class="vault-save-footer">
            <button type="button" class="vault-save-btn-secondary" id="smart-modal-cancel">Batal</button>
            <button type="button" class="vault-save-btn-secondary hidden" id="smart-modal-overwrite-btn" title="Timpa file gudang dengan judul yang sama">Timpa File Sama</button>
            <button type="button" class="vault-save-btn-primary" id="smart-modal-save-ok">${clearAfterSave ? 'Simpan &amp; Kosongkan' : (isSaveAs ? 'Simpan Salinan' : 'Simpan ke Gudang')}</button>
          </div>
        </div>
      </div>`;

    const overlayEl = modalRoot.querySelector('.vault-save-overlay');
    const titleInput = modalRoot.querySelector('#sm-v-title');
    const catSelect = modalRoot.querySelector('#sm-v-cat');
    const dupWarnEl = modalRoot.querySelector('#sm-v-dup-warn');
    const overwriteBtn = modalRoot.querySelector('#smart-modal-overwrite-btn');
    const saveOkBtn = modalRoot.querySelector('#smart-modal-save-ok');
    let matchedDup = null;

    const cleanupSmartVaultScan = wireMetaAutoScanBar({
      rootEl: modalRoot.querySelector('.vault-save-body'),
      getContext: () => ({
        docModel: getActiveSmartDocModel(),
        smartPages: collectLivePagesData(),
        schoolProfile: docSchool
      }),
      fields: {
        titleEl: titleInput,
        categoryEl: catSelect,
        dateEl: modalRoot.querySelector('#sm-v-date'),
        recipientEl: modalRoot.querySelector('#sm-v-person'),
        perihalEl: modalRoot.querySelector('#sm-v-hal')
      },
      forTemplate: false,
      autoAiOnOpen: !isSaveAs,
      onMetaApplied: (meta) => {
        if (catSelect && meta?.category) {
          const catVal = String(meta.category).trim();
          if (catVal && ![...catSelect.options].some((o) => o.value === catVal)) {
            const opt = document.createElement('option');
            opt.value = catVal;
            opt.textContent = catVal;
            catSelect.prepend(opt);
          }
          if (catVal) catSelect.value = catVal;
        }
      }
    });

    let cleanupSaveA11y = () => {};
    const closeSmartSaveModal = () => {
      cleanupSaveA11y();
      cleanupSmartVaultScan();
      closeSmartModal();
    };
    cleanupSaveA11y = attachAuthorizeModalAccessibility(overlayEl, { onClose: closeSmartSaveModal });
    overlayEl?.addEventListener('click', (e) => {
      if (e.target === overlayEl) closeSmartSaveModal();
    });
    modalRoot.querySelector('.vault-save-body')?.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && e.target instanceof HTMLInputElement) {
        e.preventDefault();
        saveOkBtn?.click();
      }
    });

    const checkDupTitle = () => {
      const val = titleInput?.value.trim() || '';
      matchedDup = store.findLetterVaultByTitle(val);
      if (matchedDup) {
        if (matchedDup.isLockedTemplate || matchedDup.isMasterTemplate) {
          dupWarnEl.textContent = `"${matchedDup.title}" berstatus Master Terkunci agar tidak tertimpa. Ubah judul untuk menyimpan salinan baru.`;
          dupWarnEl.classList.remove('hidden');
          overwriteBtn?.classList.add('hidden');
        } else {
          dupWarnEl.textContent = `Dokumen berjudul "${matchedDup.title}" sudah ada di Gudang. Ganti judul untuk file terpisah, atau klik "Timpa File Sama".`;
          dupWarnEl.classList.remove('hidden');
          overwriteBtn?.classList.remove('hidden');
        }
      } else {
        dupWarnEl.classList.add('hidden');
        overwriteBtn?.classList.add('hidden');
      }
    };
    titleInput?.addEventListener('input', checkDupTitle);
    checkDupTitle();

    modalRoot.querySelector('#smart-modal-close').onclick = closeSmartSaveModal;
    modalRoot.querySelector('#smart-modal-cancel').onclick = closeSmartSaveModal;

    const buildEntryPayload = (titleVal) => {
      const liveDocModel = getActiveSmartDocModel();
      return {
        title: titleVal,
        unitId: liveDocModel?.targetUnitId || store.getActiveUnitId(),
        category: modalRoot.querySelector('#sm-v-cat').value.trim() || autoMeta.category,
        nomorSurat: modalRoot.querySelector('#sm-v-nomor').value.trim() || '-',
        tanggalSurat: modalRoot.querySelector('#sm-v-date')?.value.trim() || autoMeta.tanggalSurat,
        targetPerson: modalRoot.querySelector('#sm-v-person')?.value.trim() || autoMeta.recipientName || '-',
        perihal: modalRoot.querySelector('#sm-v-hal').value.trim() || titleVal,
        summary: autoMeta.summary || 'Dokumen persuratan dari Kanvas Word Pro.',
        document: liveDocModel,
        preferSmartCanvas: true,
        smartPagesSnapshot: buildCleanSmartPagesSnapshot(liveDocModel),
        isAiReference: true,
        source: 'created'
      };
    };

    if (overwriteBtn) {
      overwriteBtn.onclick = () => {
        if (!matchedDup) return;
        const titleVal = titleInput.value.trim() || matchedDup.title;
        store.updateLetterVaultEntry(matchedDup.id, buildEntryPayload(titleVal));
        store.setActiveVaultId(matchedDup.id, 'smart');
        syncGlobalPrintPageStyle(store.getLetterOptions());
        closeSmartSaveModal();
        if (clearAfterSave) {
          resetSmartCanvasToEmpty(false);
          showToast(`✓ File "${titleVal}" di Gudang diperbarui & kertas dikosongkan!`, 'success');
        } else {
          updateSmartVaultBadge();
          showToast(`✓ File "${titleVal}" di Gudang Surat berhasil diperbarui!`, 'success');
        }
      };
    }

    modalRoot.querySelector('#smart-modal-save-ok').onclick = () => {
      const titleVal = titleInput.value.trim() || defaultTitle;
      const created = store.addLetterVaultEntry(buildEntryPayload(titleVal));
      store.setActiveVaultId(created.id, 'smart');
      syncGlobalPrintPageStyle(store.getLetterOptions());
      closeSmartSaveModal();
      if (clearAfterSave) {
        resetSmartCanvasToEmpty(false);
        showToast(`"${titleVal}" tersimpan ke Gudang Surat & kertas siap dipakai ulang!`, 'success');
      } else {
        updateSmartVaultBadge();
        showToast(
          isSaveAs
            ? `✓ Save As berhasil! Salinan "${titleVal}" dibuat & kini aktif diedit (Ctrl+S).`
            : `✓ "${titleVal}" disimpan ke Gudang Surat! Edit berikutnya cukup tekan Ctrl+S.`,
          'success'
        );
      }
    };
  }

  function buildSmartEntryBase(recordedNomorOverride = '') {
    const liveModel = getActiveSmartDocModel();
    const docSchool = store.getEffectiveSchoolForDocument(liveModel);
    const livePages = collectLivePagesData();
    const snap = extractSmartSnapshotFromPages(livePages, docSchool);
    const autoMeta = extractDocumentMetadata({
      docModel: liveModel,
      smartPages: livePages,
      schoolProfile: docSchool,
      fallbackTitle: snap.letterTitle,
      fallbackNomor: snap.nomorSurat,
      fallbackDate: snap.signer?.date || '',
      fallbackPerihal: snap.hal || '',
      fallbackRecipient: snap.tujuan || ''
    });
    const nextInfo = store.getNextFormattedOutgoingNomor({
      title: autoMeta.formattedTitle || snap.letterTitle,
      perihal: autoMeta.perihal || snap.hal,
      currentNomor: autoMeta.nomorSurat || snap.nomorSurat,
      forcedTypeCode: autoMeta.typeCode,
      schoolProfile: docSchool
    });
    return {
      snap,
      autoMeta,
      nextInfo,
      school: docSchool,
      entryBase: {
        nomorSurat: recordedNomorOverride || nextInfo.nomorSurat,
        sequenceNumber: nextInfo.sequenceNumber,
        typeCode: nextInfo.typeCode,
        year: nextInfo.year,
        title: autoMeta.formattedTitle || snap.letterTitle,
        perihal: autoMeta.perihal || snap.hal || snap.letterTitle,
        recipientName: autoMeta.recipientName || snap.tujuan || 'Umum',
        tanggalSurat: autoMeta.tanggalSurat || snap.signer?.date || new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' }),
        signerName: snap.signer?.name || docSchool?.principalName || 'Kepala Sekolah',
        summary: autoMeta.summary,
        sourceMode: 'smart',
        document: liveModel,
        ...(liveModel.qrPlacement ? { qrPlacement: liveModel.qrPlacement } : {}),
        smartPagesSnapshot: {
          pages: livePages,
          letterOptions: store.getLetterOptions()
        }
      }
    };
  }

  activeSmartPagesRoot = pagesStack;
  activeSmartAuthorizeHandler = async (signerRole = 'kepala_sekolah', clearAfterSave = false) => {
    const { entryBase, school: docSchool } = buildSmartEntryBase('');
    const result = await authorizeAndRecordOutgoing({
      entryBase,
      school: docSchool,
      signerRole,
      authorizeSah: true,
      syncActiveDocMode: 'smart',
      clearAfterSave
    });
    if (!clearAfterSave) refreshSmartFloatingQrOverlay();
    return result;
  };
  activeSmartRequestAccHandler = async (signerRole = 'kepala_sekolah', clearAfterSave = false) => {
    const { entryBase, school: docSchool } = buildSmartEntryBase('');
    return requestAccForOutgoing({
      entryBase,
      school: docSchool,
      requestedSignerRole: signerRole,
      syncActiveDocMode: 'smart',
      clearAfterSave
    });
  };

  function openSmartRecordOutgoingModal({ clearAfterSave = false } = {}) {
    const { snap, autoMeta, nextInfo, school } = buildSmartEntryBase('');
    const existingVer = store.getState().smartDocument?.verification || null;
    const hasUnlockedCanvasQr = Boolean(
      existingVer?.isVerifiedSah
      && existingVer?.qrDataUrl
      && !existingVer?.outgoingId
    );
    const hasLockedOutgoingQr = Boolean(
      existingVer?.isVerifiedSah
      && existingVer?.outgoingId
    );
    const linkedOutgoingItem = hasLockedOutgoingQr
      ? (store.getOutgoingLetters().find(x => x.id === existingVer.outgoingId) || null)
      : null;
    const prefillNomor = linkedOutgoingItem?.nomorSurat || existingVer?.nomorSurat || nextInfo.nomorSurat;
    const prefillTypeCode = (linkedOutgoingItem?.typeCode || nextInfo.typeCode || '').toUpperCase();
    const prefillTitle = linkedOutgoingItem?.title || autoMeta.formattedTitle;
    const prefillRecipient = linkedOutgoingItem?.recipientName || autoMeta.recipientName;
    const prefillDate = linkedOutgoingItem?.tanggalSurat || autoMeta.tanggalSurat;
    const prefillPerihal = linkedOutgoingItem?.perihal || autoMeta.perihal;
    const headerStatusHtml = hasUnlockedCanvasQr
      ? '<span class="auth-status-indicator is-active"><span class="auth-status-dot" aria-hidden="true"></span>QR aktif di kanvas</span>'
      : hasLockedOutgoingQr
      ? `<span class="auth-status-indicator is-active"><span class="auth-status-dot" aria-hidden="true"></span>Surat Keluar #${String(linkedOutgoingItem?.sequenceNumber || 0).padStart(3, '0')}</span>`
      : '<span class="auth-status-indicator is-draft">Draf</span>';

    const qrIdText = (hasUnlockedCanvasQr || hasLockedOutgoingQr)
      ? String(existingVer?.verificationId || linkedOutgoingItem?.verificationId || '').trim()
      : '';

    const CLOSE_SVG = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>';

    modalRoot.innerHTML = `
      <div class="modal-overlay authorize-overlay-root">
        <div class="modal-box authorize-modal-wide" role="dialog" aria-modal="true" aria-labelledby="sm-auth-modal-title">
          <div class="modal-header">
            <div class="authorize-modal-header-meta">
              <h3 id="sm-auth-modal-title">${hasLockedOutgoingQr ? 'Perbarui surat keluar' : (clearAfterSave ? 'Pengesahan surat keluar' : 'Pengesahan surat keluar')}</h3>
              ${headerStatusHtml}
            </div>
            <div class="authorize-modal-header-right">
              ${qrIdText ? `<span class="auth-header-qrid" title="ID verifikasi QR">${escapeHtmlText(qrIdText)}</span>` : ''}
              <button type="button" class="auth-close-btn" id="smart-modal-close" aria-label="Tutup">${CLOSE_SVG}</button>
            </div>
          </div>
          <div class="modal-body">
            <div class="authorize-two-col">
              <div class="authorize-panel-meta">
                <div id="sm-out-scan-slot">${buildMetaAutoScanBarHtml()}</div>
                <div class="auth-kv-list">
                  <div class="auth-kv-row">
                    <label class="auth-kv-label" for="sm-out-nomor">Nomor</label>
                    <div class="auth-kv-val">
                      <input id="sm-out-nomor" class="auth-inline-input is-mono" value="${escapeHtmlText(prefillNomor)}" autocomplete="off">
                    </div>
                  </div>
                  <div class="auth-kv-row">
                    <label class="auth-kv-label" for="sm-out-type-code">Jenis</label>
                    <div class="auth-kv-val">
                      <select id="sm-out-type-code" class="auth-inline-select">
                        ${Object.values(LETTER_TYPE_CODES).map(c => `<option value="${c.code}" ${c.code === prefillTypeCode ? 'selected' : ''}>${c.code}, ${c.label.replace(/\s*\([^)]+\)$/, '')}</option>`).join('')}
                      </select>
                    </div>
                  </div>
                  <div class="auth-kv-row">
                    <label class="auth-kv-label" for="sm-out-title">Judul</label>
                    <div class="auth-kv-val">
                      <input id="sm-out-title" class="auth-inline-input" value="${escapeHtmlText(prefillTitle)}" autocomplete="off">
                    </div>
                  </div>
                  <div class="auth-kv-row">
                    <label class="auth-kv-label" for="sm-out-to">Penerima</label>
                    <div class="auth-kv-val">
                      <input id="sm-out-to" class="auth-inline-input" value="${escapeHtmlText(prefillRecipient)}" autocomplete="off">
                    </div>
                  </div>
                  <div class="auth-kv-row">
                    <label class="auth-kv-label" for="sm-out-date">Tanggal</label>
                    <div class="auth-kv-val">
                      <input id="sm-out-date" class="auth-inline-input" value="${escapeHtmlText(prefillDate)}" autocomplete="off">
                    </div>
                  </div>
                  <div class="auth-kv-row">
                    <label class="auth-kv-label" for="sm-out-hal">Perihal</label>
                    <div class="auth-kv-val">
                      <input id="sm-out-hal" class="auth-inline-input" value="${escapeHtmlText(prefillPerihal)}" autocomplete="off">
                    </div>
                  </div>
                </div>
                <div id="sm-placeholder-warn" class="auth-warn-box hidden" role="alert">
                  <div class="auth-warn-copy">
                    <strong id="sm-placeholder-heading"></strong>
                    <span id="sm-placeholder-list"></span>
                  </div>
                  <button type="button" class="auth-btn-secondary auth-warn-action" id="sm-btn-fill-placeholder">Isi data siswa</button>
                </div>
                <div id="sm-auth-error-box" class="auth-error-box hidden" role="alert"></div>
              </div>
              <div class="authorize-panel-security">
                ${buildSignerRoleSelectorHtml({
                  radioName: 'sm-out-signer-role',
                  checkboxId: 'sm-chk-authorize-sah',
                  archiveRadioName: 'sm-out-archive-format',
                  downloadPdfCheckboxId: 'sm-chk-out-dl-pdf',
                  qrSizeRadioName: 'sm-out-qr-size',
                  defaultQrSizePx: store.getState().smartDocument?.qrPlacement?.sizePx || linkedOutgoingItem?.qrPlacement?.sizePx || null,
                  defaultRole: existingVer?.signerRole || linkedOutgoingItem?.signerRole || 'kepala_sekolah',
                  showInlineToggle: false,
                  existingVerification: existingVer,
                  school
                })}
                <div class="auth-right-actions">
                  <button type="button" class="auth-btn-qr" id="smart-modal-qr-only" style="display:${(clearAfterSave || hasLockedOutgoingQr) ? 'none' : 'inline-flex'};">
                    ${hasUnlockedCanvasQr ? 'Perbarui QR di kanvas' : 'Terbitkan QR'}
                  </button>
                  <button type="button" class="auth-link-quiet" id="smart-modal-save-only" style="display:${(hasUnlockedCanvasQr || hasLockedOutgoingQr) ? 'none' : 'inline-flex'};">
                    ${clearAfterSave ? 'Simpan tanpa QR dan kosongkan' : 'Simpan tanpa QR (TTD manual)'}
                  </button>
                </div>
              </div>
            </div>
          </div>
          <div class="modal-footer">
            <div class="auth-footer-main" id="sm-auth-footer-main">
              <button type="button" class="auth-btn-cancel" id="smart-modal-cancel">Batal</button>
              <div class="authorize-footer-actions">
                <span class="auth-lock-reason hidden" id="sm-lock-reason">Lengkapi data siswa untuk mengunci</span>
                <button type="button" class="auth-btn-secondary" id="smart-modal-save-vault" style="display:${clearAfterSave ? 'none' : 'inline-flex'};">Simpan ke Gudang Surat</button>
                <button type="button" class="auth-btn-primary" id="smart-modal-save-out">
                  ${hasLockedOutgoingQr
                    ? 'Perbarui Surat Keluar'
                    : (clearAfterSave ? 'Kunci, simpan, dan kosongkan' : 'Kunci dan simpan ke Surat Keluar')}
                </button>
              </div>
            </div>
            <div class="auth-footer-confirm hidden" id="sm-auth-footer-confirm" role="alertdialog" aria-label="Konfirmasi penguncian permanen">
              <div class="auth-confirm-copy">
                <strong>Kunci surat ini secara permanen?</strong>
                <span>Setelah masuk Surat Keluar, nomor dan berkas terkunci permanen.</span>
              </div>
              <div class="authorize-footer-actions">
                <button type="button" class="auth-btn-secondary" id="sm-confirm-back">Kembali</button>
                <button type="button" class="auth-btn-primary" id="sm-confirm-lock">Ya, kunci permanen</button>
              </div>
            </div>
          </div>
        </div>
      </div>`;

    const overlayEl = modalRoot.querySelector('.authorize-overlay-root');
    const titleEl = modalRoot.querySelector('#sm-out-title');
    const halEl = modalRoot.querySelector('#sm-out-hal');
    const toEl = modalRoot.querySelector('#sm-out-to');
    const dateEl = modalRoot.querySelector('#sm-out-date');
    const nomorEl = modalRoot.querySelector('#sm-out-nomor');
    const typeSelectEl = modalRoot.querySelector('#sm-out-type-code');
    const warnBoxEl = modalRoot.querySelector('#sm-placeholder-warn');
    const warnHeadingEl = modalRoot.querySelector('#sm-placeholder-heading');
    const warnListEl = modalRoot.querySelector('#sm-placeholder-list');
    const btnFillPlaceholder = modalRoot.querySelector('#sm-btn-fill-placeholder');
    const lockReasonEl = modalRoot.querySelector('#sm-lock-reason');
    const errorBoxEl = modalRoot.querySelector('#sm-auth-error-box');
    const footerMainEl = modalRoot.querySelector('#sm-auth-footer-main');
    const footerConfirmEl = modalRoot.querySelector('#sm-auth-footer-confirm');
    const btnConfirmBack = modalRoot.querySelector('#sm-confirm-back');
    const btnConfirmLock = modalRoot.querySelector('#sm-confirm-lock');

    let isModalBusy = false;
    let isConfirmingLock = false;
    let lastPlaceholderScan = { hasPlaceholders: false, items: [] };

    const showInlineError = (msg = '') => {
      if (!errorBoxEl) return;
      if (msg) {
        errorBoxEl.textContent = msg;
        errorBoxEl.classList.remove('hidden');
      } else {
        errorBoxEl.textContent = '';
        errorBoxEl.classList.add('hidden');
      }
    };

    const setConfirmStep = (open) => {
      isConfirmingLock = Boolean(open);
      if (footerMainEl) footerMainEl.classList.toggle('hidden', isConfirmingLock);
      if (footerConfirmEl) footerConfirmEl.classList.toggle('hidden', !isConfirmingLock);
      if (isConfirmingLock) btnConfirmLock?.focus();
    };

    const syncNomorForType = (forcedCode) => {
      const updatedSeq = store.getNextFormattedOutgoingNomor({
        title: titleEl?.value || autoMeta.formattedTitle,
        perihal: halEl?.value || autoMeta.perihal,
        currentNomor: snap.nomorSurat,
        forcedTypeCode: forcedCode || typeSelectEl?.value || nextInfo.typeCode,
        schoolProfile: school
      });
      if (nomorEl && updatedSeq?.nomorSurat) nomorEl.value = updatedSeq.nomorSurat;
    };
    typeSelectEl?.addEventListener('change', () => syncNomorForType(typeSelectEl.value));

    const cleanupOutScan = wireMetaAutoScanBar({
      rootEl: modalRoot.querySelector('.modal-body'),
      getContext: () => ({
        docModel: getActiveSmartDocModel(),
        smartPages: collectLivePagesData(),
        schoolProfile: school
      }),
      fields: {
        titleEl,
        perihalEl: halEl,
        recipientEl: toEl,
        dateEl,
        typeSelectEl
      },
      forTemplate: false,
      autoAiOnOpen: true,
      onMetaApplied: (m) => {
        if (m?.typeCode) syncNomorForType(m.typeCode);
      }
    });

    const btnSaveOut = modalRoot.querySelector('#smart-modal-save-out');
    const btnQrOnly = modalRoot.querySelector('#smart-modal-qr-only');
    const btnSaveOnly = modalRoot.querySelector('#smart-modal-save-only');
    const btnSaveToVault = modalRoot.querySelector('#smart-modal-save-vault');
    const btnCancel = modalRoot.querySelector('#smart-modal-cancel');
    const btnClose = modalRoot.querySelector('#smart-modal-close');
    const actionButtons = [btnSaveOut, btnQrOnly, btnSaveOnly, btnSaveToVault, btnConfirmLock, btnConfirmBack].filter(Boolean);

    const refreshPlaceholderState = () => {
      lastPlaceholderScan = scanDocumentBracketPlaceholders({
        rootEl: pagesStack,
        smartPages: collectLivePagesData(),
        docModel: getActiveSmartDocModel()
      });
      const blocked = lastPlaceholderScan.hasPlaceholders;
      if (warnBoxEl) warnBoxEl.classList.toggle('hidden', !blocked);
      if (warnHeadingEl) warnHeadingEl.textContent = lastPlaceholderScan.headingText;
      if (warnListEl) warnListEl.textContent = lastPlaceholderScan.summaryText;
      if (lockReasonEl) lockReasonEl.classList.toggle('hidden', !blocked);
      if (btnSaveOut && !isModalBusy) {
        btnSaveOut.disabled = blocked;
        btnSaveOut.title = blocked ? `Lengkapi dulu: ${lastPlaceholderScan.summaryText}` : '';
      }
      if (blocked && isConfirmingLock) setConfirmStep(false);
    };

    const onDocInputRecheck = () => refreshPlaceholderState();
    pagesStack?.addEventListener('input', onDocInputRecheck);
    const unsubStoreRecheck = typeof store?.subscribe === 'function' ? store.subscribe(onDocInputRecheck) : null;

    let cleanupA11y = () => {};
    const closeOutModal = () => {
      if (isModalBusy) return;
      pagesStack?.removeEventListener('input', onDocInputRecheck);
      if (typeof unsubStoreRecheck === 'function') unsubStoreRecheck();
      cleanupA11y();
      cleanupOutScan();
      closeSmartModal();
    };

    cleanupA11y = attachAuthorizeModalAccessibility(overlayEl, {
      onClose: closeOutModal,
      isBusy: () => isModalBusy,
      onEscape: () => {
        if (isConfirmingLock) {
          setConfirmStep(false);
          btnSaveOut?.focus();
          return true;
        }
        return false;
      }
    });

    overlayEl?.addEventListener('click', (e) => {
      if (e.target === overlayEl && !isModalBusy) closeOutModal();
    });
    if (btnClose) btnClose.onclick = closeOutModal;
    if (btnCancel) btnCancel.onclick = closeOutModal;

    if (btnFillPlaceholder) {
      btnFillPlaceholder.onclick = () => {
        const firstRaw = lastPlaceholderScan.items?.[0]?.raw || '';
        closeOutModal();
        requestAnimationFrame(() => {
          const jumped = jumpToFirstBracketPlaceholder(pagesStack, firstRaw);
          if (!jumped) {
            showToast('Silakan lengkapi teks bertanda kurung siku [ ... ] di lembar kerja.', 'info');
          }
        });
      };
    }

    const syncSmartSaveLabel = () => {
      const { requiresAcc: reqAcc } = readSelectedSignerRoleFromRoot(modalRoot, 'sm-out-signer-role');
      if (btnQrOnly) {
        btnQrOnly.style.display = (clearAfterSave || reqAcc || hasLockedOutgoingQr) ? 'none' : 'inline-flex';
        if (!clearAfterSave && !reqAcc && !hasLockedOutgoingQr) {
          btnQrOnly.textContent = hasUnlockedCanvasQr ? 'Perbarui QR di kanvas' : 'Terbitkan QR';
        }
      }
      if (btnSaveOnly) {
        btnSaveOnly.style.display = (hasUnlockedCanvasQr || hasLockedOutgoingQr) ? 'none' : 'inline-flex';
        btnSaveOnly.textContent = clearAfterSave ? 'Simpan tanpa QR dan kosongkan' : 'Simpan tanpa QR (TTD manual)';
      }
      if (btnSaveOut) {
        btnSaveOut.textContent = hasLockedOutgoingQr
          ? 'Perbarui Surat Keluar'
          : reqAcc
          ? (clearAfterSave ? 'Ajukan ACC dan kosongkan' : 'Ajukan ACC Kepala Sekolah')
          : (clearAfterSave ? 'Kunci, simpan, dan kosongkan' : 'Kunci dan simpan ke Surat Keluar');
        if (!isModalBusy) {
          btnSaveOut.disabled = lastPlaceholderScan.hasPlaceholders;
        }
      }
    };
    modalRoot.querySelectorAll('select[name="sm-out-signer-role"], input[name="sm-out-signer-role"]').forEach(el => {
      el.addEventListener('change', syncSmartSaveLabel);
    });
    wireArchiveFormatSelector(modalRoot, {
      archiveRadioName: 'sm-out-archive-format',
      downloadPdfCheckboxId: 'sm-chk-out-dl-pdf',
      qrSizeRadioName: 'sm-out-qr-size'
    });
    refreshPlaceholderState();
    syncSmartSaveLabel();

    const setModalBusy = (isBusy, busyButton = null, busyText = '') => {
      isModalBusy = Boolean(isBusy);
      actionButtons.forEach(btn => {
        btn.disabled = isModalBusy;
      });
      if (btnCancel) btnCancel.disabled = isModalBusy;
      if (btnClose) btnClose.disabled = isModalBusy;
      if (isModalBusy && busyButton && busyText) {
        busyButton.innerHTML = `<span class="auth-btn-spinner" aria-hidden="true"></span><span>${escapeHtmlText(busyText)}</span>`;
      } else if (!isModalBusy) {
        if (btnConfirmLock) btnConfirmLock.textContent = 'Ya, kunci permanen';
        if (btnConfirmBack) btnConfirmBack.textContent = 'Kembali';
        syncSmartSaveLabel();
        refreshPlaceholderState();
      }
    };

    const runSmartModalAction = async (actionMode = 'authorize-and-save') => {
      if (isModalBusy) return;
      showInlineError('');
      const stNow = store.getState();
      const { role: pickedRole, requiresAcc: pickedReqAcc } = readSelectedSignerRoleFromRoot(
        modalRoot,
        'sm-out-signer-role',
        resolveDefaultAllowedSignerRole(stNow.authUser, stNow.authPermissions, 'kepala_sekolah')
      );
      const selectedRole = pickedRole || resolveDefaultAllowedSignerRole(stNow.authUser, stNow.authPermissions, 'kepala_sekolah');
      const roleAllowed = canSignWithRole(stNow.authUser, stNow.authPermissions, selectedRole).allowed;
      const requiresAcc = (actionMode === 'authorize-and-save') && (pickedReqAcc || !roleAllowed);
      const { archiveFormat, downloadPdfAfterSave, qrSizePx } = readArchiveChoiceFromRoot(modalRoot, {
        archiveRadioName: 'sm-out-archive-format',
        downloadPdfCheckboxId: 'sm-chk-out-dl-pdf',
        qrSizeRadioName: 'sm-out-qr-size'
      });

      const recordedNomor = (nomorEl?.value || '').trim();
      const chosenTypeCode = (typeSelectEl?.value || nextInfo.typeCode || '').toUpperCase();
      const titleVal = (titleEl?.value || '').trim() || autoMeta.formattedTitle;
      const halVal = (halEl?.value || '').trim() || titleVal;
      const toVal = (toEl?.value || '').trim() || autoMeta.recipientName || 'Umum';
      const dateVal = (dateEl?.value || '').trim() || autoMeta.tanggalSurat;

      const liveModel = getActiveSmartDocModel();
      const pageSheetEls = [...pagesStack.querySelectorAll('.smart-paper-sheet')];

      if (actionMode === 'qr-only') {
        setModalBusy(true, btnQrOnly, hasUnlockedCanvasQr ? 'Memperbarui QR...' : 'Menerbitkan QR...');
      } else if (actionMode === 'save-only') {
        setModalBusy(true, btnSaveOnly, 'Menyimpan...');
      } else if (actionMode === 'update-outgoing') {
        setModalBusy(true, btnSaveOut, 'Memperbarui...');
      } else {
        const activeTriggerBtn = isConfirmingLock ? btnConfirmLock : btnSaveOut;
        setModalBusy(
          true,
          activeTriggerBtn,
          requiresAcc ? 'Mengirim ACC...' : 'Menyimpan...'
        );
      }

      try {
        const entryBase = {
          nomorSurat: recordedNomor,
          sequenceNumber: nextInfo.sequenceNumber,
          typeCode: chosenTypeCode,
          year: nextInfo.year,
          title: titleVal,
          perihal: halVal,
          recipientName: toVal,
          tanggalSurat: dateVal,
          signerName: snap.signer?.name || school?.principalName || 'Kepala Sekolah',
          summary: autoMeta.summary,
          sourceMode: 'smart',
          document: liveModel,
          ...(liveModel.qrPlacement ? { qrPlacement: liveModel.qrPlacement } : {}),
          smartPagesSnapshot: {
            pages: collectLivePagesData(),
            letterOptions: store.getLetterOptions()
          }
        };

        if (actionMode === 'qr-only') {
          await issueCanvasQrOnly({
            entryBase,
            school,
            signerRole: selectedRole,
            pageSheetEls,
            preferredQrSizePx: qrSizePx,
            existingVerification: existingVer,
            syncActiveDocMode: 'smart'
          });
          syncGlobalPrintPageStyle(store.getLetterOptions());
          setModalBusy(false);
          closeOutModal();
          refreshSmartFloatingQrOverlay();
          syncSmartOutgoingChipLabel();
          showToast('Barcode QR aktif di kanvas. Atur posisi bila perlu, lalu kunci ke Surat Keluar.', 'success');
          return;
        }

        if (requiresAcc) {
          const { recorded } = await requestAccForOutgoing({
            entryBase,
            school,
            requestedSignerRole: selectedRole,
            archiveFormat,
            preferredQrSizePx: qrSizePx,
            syncActiveDocMode: 'smart',
            clearAfterSave
          });
          syncGlobalPrintPageStyle(store.getLetterOptions());
          setModalBusy(false);
          closeOutModal();
          if (clearAfterSave) {
            resetSmartCanvasToEmpty(false);
          }
          showToast(`Surat #${String(recorded.sequenceNumber).padStart(3, '0')} (${recorded.nomorSurat}) masuk antrean ACC Kepala Sekolah.`, 'info');
          return;
        }

        if (actionMode === 'update-outgoing' && existingVer?.outgoingId) {
          const { recorded } = await updateExistingOutgoingFromEditor({
            outgoingId: existingVer.outgoingId,
            entryBase,
            school,
            signerRole: selectedRole,
            archiveFormat,
            downloadPdfAfterSave,
            pageSheetEls,
            preferredQrSizePx: qrSizePx,
            existingVerification: existingVer,
            syncActiveDocMode: 'smart'
          });
          syncGlobalPrintPageStyle(store.getLetterOptions());
          setModalBusy(false);
          closeOutModal();
          refreshSmartFloatingQrOverlay();
          syncSmartOutgoingChipLabel();
          showToast(`Surat Keluar #${String(recorded.sequenceNumber || 0).padStart(3, '0')} (${recorded.nomorSurat}) diperbarui.`, 'success');
          return;
        }

        const authorizeSah = actionMode !== 'save-only';
        const { recorded, cloudResult } = await authorizeAndRecordOutgoing({
          entryBase,
          school,
          signerRole: selectedRole,
          authorizeSah,
          archiveFormat,
          downloadPdfAfterSave,
          pageSheetEls,
          preferredQrSizePx: qrSizePx,
          existingVerification: authorizeSah ? existingVer : null,
          syncActiveDocMode: 'smart',
          clearAfterSave
        });

        syncGlobalPrintPageStyle(store.getLetterOptions());
        setModalBusy(false);
        closeOutModal();
        const fmtTag = recorded.hasArchivedPdf ? ' • PDF terkunci' : '';
        if (clearAfterSave) {
          resetSmartCanvasToEmpty(false);
          showToast(`Surat ${recorded.nomorSurat} tersimpan${fmtTag} dan kanvas dikosongkan.`, 'success');
        } else {
          refreshSmartFloatingQrOverlay();
          syncSmartOutgoingChipLabel();
          showToast(
            `Tercatat: ${recorded.nomorSurat}${authorizeSah ? (cloudResult.ok ? ` (QR aktif${fmtTag})` : ` (Lokal${fmtTag})`) : fmtTag}.`,
            'success'
          );
        }
      } catch (err) {
        const msg = err?.message || 'Gagal memproses pengesahan surat keluar. Periksa koneksi lalu coba lagi.';
        if (!err?.isPreFlightCancelled) {
          showInlineError(msg);
          setConfirmStep(false);
        }
        showToast(msg, err?.isPreFlightCancelled ? 'info' : 'error');
      } finally {
        if (isModalBusy) setModalBusy(false);
      }
    };

    if (btnQrOnly) btnQrOnly.onclick = () => runSmartModalAction('qr-only');
    if (btnSaveOnly) btnSaveOnly.onclick = () => runSmartModalAction('save-only');
    if (btnSaveToVault) {
      btnSaveToVault.onclick = () => {
        if (isModalBusy) return;
        closeOutModal();
        performSmartSave({ clearAfterSave: false });
      };
    }
    if (btnConfirmBack) {
      btnConfirmBack.onclick = () => {
        setConfirmStep(false);
        btnSaveOut?.focus();
      };
    }
    if (btnConfirmLock) {
      btnConfirmLock.onclick = () => runSmartModalAction('authorize-and-save');
    }
    if (btnSaveOut) {
      btnSaveOut.onclick = () => {
        refreshPlaceholderState();
        if (lastPlaceholderScan.hasPlaceholders) return;
        if (hasLockedOutgoingQr) {
          runSmartModalAction('update-outgoing');
          return;
        }
        const { requiresAcc: reqAcc } = readSelectedSignerRoleFromRoot(modalRoot, 'sm-out-signer-role');
        if (reqAcc) {
          runSmartModalAction('authorize-and-save');
          return;
        }
        setConfirmStep(true);
      };
    }
  }

  function openSmartRefreshConfirmModal() {
    if (!hasSmartCanvasContent()) {
      resetSmartCanvasToEmpty(false);
      showToast('Lembar Word Pro sudah kosong dan siap digunakan.', 'info');
      return;
    }

    const activeEntry = store.getActiveVaultEntry('smart');
    const rawDocName = String(activeEntry?.title || activeEntry?.name || 'Dokumen Baru.docx').trim();
    const displayDocName = /\.docx$/i.test(rawDocName) ? rawDocName : `${rawDocName}.docx`;
    const DOC_MINI_ICON = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" aria-hidden="true"><rect x="2" y="3" width="20" height="18" rx="2.5" fill="#1B4DB8"/><path d="M6.2 8.2h2l1.2 5.4 1.4-5.4h1.6l1.4 5.4 1.2-5.4h2l-2.1 7.8h-1.8l-1.5-5.3-1.5 5.3H8.3L6.2 8.2z" fill="#FFFFFF"/></svg>';
    const CLOSE_X_SVG = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>';

    modalRoot.innerHTML = `
      <div class="modal-overlay win-save-overlay">
        <div class="win-save-dialog" role="dialog" aria-modal="true" aria-labelledby="sm-win-save-msg">
          <div class="win-save-head">
            <div class="win-save-brand">
              ${DOC_MINI_ICON}
              <span>AI DocBuilder</span>
            </div>
            <button type="button" class="win-save-close" id="smart-modal-close" aria-label="Tutup">${CLOSE_X_SVG}</button>
          </div>
          <div class="win-save-body">
            <p id="sm-win-save-msg" class="win-save-msg">Apakah Anda ingin menyimpan perubahan pada ${escapeHtmlText(displayDocName)} sebelum membuat lembar baru?</p>
          </div>
          <div class="win-save-footer">
            <button type="button" class="win-save-btn is-default" id="sm-ref-vault">Simpan ke Gudang Surat</button>
            <button type="button" class="win-save-btn" id="sm-ref-outgoing">Simpan ke Surat Keluar</button>
            <button type="button" class="win-save-btn" id="sm-ref-discard">Jangan Simpan</button>
            <button type="button" class="win-save-btn" id="smart-modal-cancel">Batal</button>
          </div>
        </div>
      </div>`;

    const overlayEl = modalRoot.querySelector('.win-save-overlay');
    const footerBtns = [
      modalRoot.querySelector('#sm-ref-vault'),
      modalRoot.querySelector('#sm-ref-outgoing'),
      modalRoot.querySelector('#sm-ref-discard'),
      modalRoot.querySelector('#smart-modal-cancel')
    ].filter(Boolean);

    let cleanupNav = () => {};
    const closeDialog = () => {
      cleanupNav();
      closeSmartModal();
    };

    const onKeyDown = (e) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        closeDialog();
        return;
      }
      if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') {
        const idx = footerBtns.indexOf(document.activeElement);
        if (idx !== -1) {
          e.preventDefault();
          const next = e.key === 'ArrowRight'
            ? (idx + 1) % footerBtns.length
            : (idx - 1 + footerBtns.length) % footerBtns.length;
          footerBtns[next]?.focus();
        }
      }
    };
    const cleanupTrap = attachAuthorizeModalAccessibility(overlayEl, { onClose: closeDialog });
    document.addEventListener('keydown', onKeyDown, true);
    cleanupNav = () => {
      document.removeEventListener('keydown', onKeyDown, true);
      cleanupTrap();
    };

    overlayEl?.addEventListener('click', (e) => {
      if (e.target === overlayEl) closeDialog();
    });
    modalRoot.querySelector('#smart-modal-close').onclick = closeDialog;
    modalRoot.querySelector('#smart-modal-cancel').onclick = closeDialog;
    modalRoot.querySelector('#sm-ref-vault').onclick = () => {
      cleanupNav();
      performSmartSave({ clearAfterSave: true });
    };
    modalRoot.querySelector('#sm-ref-outgoing').onclick = () => {
      cleanupNav();
      openSmartRecordOutgoingModal({ clearAfterSave: true });
    };
    modalRoot.querySelector('#sm-ref-discard').onclick = () => {
      syncGlobalPrintPageStyle(store.getLetterOptions());
      closeDialog();
      resetSmartCanvasToEmpty(true);
    };
    requestAnimationFrame(() => footerBtns[0]?.focus());
  }

  // Simpan (Save: Ctrl+S) & Save As (Duplikat: Ctrl+Shift+S / F12)
  container.querySelector('#smart-btn-save-vault')?.addEventListener('click', () => performSmartSave({ clearAfterSave: false }));
  container.querySelector('#smart-btn-save-as-vault')?.addEventListener('click', () => openSmartSaveVaultModal({ mode: 'save-as', clearAfterSave: false }));
  container.querySelector('#smart-btn-export-pdf')?.addEventListener('click', async () => {
    const sheets = [...pagesStack.querySelectorAll('.smart-paper-sheet')];
    if (sheets.length === 0) {
      showToast('Tidak ada halaman aktif untuk diekspor ke PDF.', 'warning');
      return;
    }
    const opts = store.getLetterOptions();
    const liveModel = getActiveSmartDocModel();
    const school = store.getEffectiveSchoolForDocument(liveModel);
    const v = store.getState().smartDocument?.verification || null;
    const dlMeta = extractDocumentMetadata({
      docModel: liveModel,
      smartPages: store.getState().smartDocument?.pages || [],
      schoolProfile: school
    });
    const pdfName = buildDocumentDownloadFilename({
      kind: v?.outgoingId ? 'outgoing' : 'vault',
      sequenceNumber: v?.sequenceNumber || 0,
      typeCode: dlMeta.typeCode,
      title: dlMeta.formattedTitle,
      perihal: dlMeta.perihal,
      recipientName: dlMeta.recipientName,
      tanggalSurat: dlMeta.tanggalSurat,
      unitId: school?.unitId,
      schoolProfile: school
    }).replace(/\.docx$/i, '.pdf');

    const stackDocVars = ['--doc-font', '--doc-font-size', '--doc-line-height', '--doc-para-after']
      .map((prop) => {
        const val = pagesStack.style.getPropertyValue(prop);
        return val ? `${prop}: ${val}` : '';
      })
      .filter(Boolean);

    const sheetHtmlList = sheets.map((sh) => {
      const clone = sh.cloneNode(true);
      clone.querySelectorAll('.is-selected, .sig-el-selected').forEach((el) => {
        el.classList.remove('is-selected', 'sig-el-selected');
      });
      clone.querySelectorAll('.doc-img-resize-handle, .doc-img-size-badge, .sig-drag-badge, .sig-resize-handle, .floating-qr-resize, .no-print').forEach((el) => el.remove());
      stackDocVars.forEach((decl) => {
        const [k, ...rest] = decl.split(':');
        clone.style.setProperty(k.trim(), rest.join(':').trim());
      });
      return clone.outerHTML;
    });

    const isRevoked = v?.verificationStatus === 'revoked';
    const isSah = Boolean(v?.isVerifiedSah && !isRevoked && v?.qrDataUrl);
    showToast(`Menyusun PDF Vektor Presisi (${sheets.length} halaman)...`, 'info');
    try {
      if (liveModel && Array.isArray(liveModel.blocks) && liveModel.blocks.length > 0) {
        let pdfQrPlacement = null;
        if (isSah) {
          const rawQrP = store.getState().smartDocument?.qrPlacement || null;
          pdfQrPlacement = rawQrP
            ? normalizeQrPlacement(rawQrP, sheets.length)
            : findPreferredSignatureQrPlacement(liveModel, sheets.length, school);
          if (!rawQrP?.customPositioned) {
            const liveStages = sheets
              .map(s => s.querySelector(':scope > .floating-qr-stage') || s.querySelector('.floating-qr-stage'))
              .filter(Boolean);
            if (liveStages.length > 0) {
              pdfQrPlacement = calibratePlacementFromDom(liveStages, pdfQrPlacement, pdfQrPlacement.sizePx, {
                docModel: liveModel,
                school
              });
            }
          }
          const liveAnchor = measureQrDomAnchor(sheets, pdfQrPlacement);
          if (liveAnchor) {
            pdfQrPlacement = normalizeQrPlacement({ ...pdfQrPlacement, domAnchor: liveAnchor }, sheets.length);
          }
        }
        const res = await exportDocModelToVectorPdf({
          docModel: liveModel,
          fileName: pdfName,
          paperSize: opts.paperSize || 'a4',
          orientation: opts.orientation || 'portrait',
          margins: opts.margins,
          fontFamily: opts.fontFamily,
          fontSize: opts.fontSize,
          lineHeight: opts.lineSpacing || opts.lineHeight,
          pageNumberPosition: opts.pageNumbering?.enabled ? (opts.pageNumbering.position || 'bottom-center') : opts.pageNumberPosition,
          headerFooter: opts.headerFooter,
          watermark: opts.watermark,
          qrDataUrl: isSah ? v.qrDataUrl : '',
          qrPlacement: pdfQrPlacement,
          signatureMode: isSah ? 'qr' : 'manual',
          signerRole: v?.signerRole || 'kepala_sekolah',
          signerName: v?.signerName || '',
          schoolProfile: school
        });
        const kb = Math.max(1, Math.round(res.sizeBytes / 1024));
        showToast(`✓ PDF Vektor ${pdfName} (${res.pageCount} halaman, ${kb} KB) berhasil diunduh.`, 'success');
        if (typeof activeSmartPostPrintHandler === 'function') activeSmartPostPrintHandler();
      } else {
        const res = await exportPaperSheetsToPdf({
          sheetHtmlList,
          paperSize: opts.paperSize || 'a4',
          orientation: opts.orientation || 'portrait',
          fileName: pdfName,
          scale: 1.5
        });
        showToast(`✓ Berkas ${pdfName} (${res.pageCount} halaman) berhasil diunduh.`, 'success');
        if (typeof activeSmartPostPrintHandler === 'function') activeSmartPostPrintHandler();
      }
    } catch (err) {
      showToast(`Gagal mengekspor PDF: ${err.message || 'kesalahan tidak diketahui'}`, 'error');
    }
  });

  container.querySelector('#smart-btn-to-mail-merge')?.addEventListener('click', async () => {
    try {
      const domPages = [...pagesStack.querySelectorAll('.smart-editable-page')].map((el, i) => ({
        id: smartDoc?.pages?.[i]?.id || `spage-${Date.now()}-${i + 1}`,
        html: el.innerHTML || '<p><br></p>'
      }));
      const latestSmart = {
        ...(store.getState().smartDocument || smartDoc || {}),
        pages: domPages.length > 0 ? domPages : (smartDoc?.pages || []),
        schoolProfile: store.getSchoolProfile()
      };
      store.setState({ smartDocument: latestSmart }, false);
      const { importDocumentToMailMergeSession } = await import('./mailMergeView.js');
      importDocumentToMailMergeSession({ sourceType: 'wordpro', smartDocument: latestSmart });
      showToast('✓ Dokumen Word Pro dikirim ke Mail Merge!', 'success');
      document.querySelector('.nav-tab[data-tab="mail-merge"]')?.click();
    } catch (err) {
      showToast(err.message || 'Gagal mengirim ke Mail Merge.', 'error');
    }
  });

  container.querySelector('#smart-btn-simdik-picker')?.addEventListener('click', async () => {
    const {
      openSimdikPickerModal,
      buildSuratKeteranganDocFromSimdikStudent,
      buildSuratTugasSppdFromSimdikTeachers
    } = await import('./simdikPickerModal.js');
    const escTxt = (v) => String(v ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

    openSimdikPickerModal({
      initialTab: 'students',
      onApplyStudentLetter: (stu) => {
        const { docModel, unitId, school } = buildSuratKeteranganDocFromSimdikStudent(stu);
        const { pages, meta } = docModelToSmartPages(docModel, school);
        smartDoc = {
          pages,
          targetUnitId: unitId,
          schoolProfile: school,
          meta: { ...(meta || {}), title: docModel.meta?.title || 'Surat Keterangan Siswa Aktif' }
        };
        store.setState({
          activeSmartVaultId: null,
          document: docModel,
          smartDocument: smartDoc
        }, true);
        renderAllSmartPages(pages);
        updateStatusCounters();
        updateSmartVaultBadge?.();
        schedulePersistSmartDoc();
        showToast(`✓ Surat Keterangan Siswa Aktif untuk "${stu.name}" (${stu.schoolLevel}) siap di Word Pro!`, 'success');
      },
      onInsertStudentBlock: (stu) => {
        const targetPage = pagesStack.querySelector('.smart-editable-page:focus') || pagesStack.querySelector('.smart-editable-page');
        if (!targetPage) return;
        const rows = [
          ['Nama Lengkap', stu.name || '-'],
          ['NIS / NISN', [stu.nis, stu.nisn].filter(Boolean).join(' / ') || '-'],
          ['Tempat, Tanggal Lahir', stu.ttl || '-'],
          ['Kelas / Jurusan', stu.kelasJurusan || stu.className || '-'],
          ...(stu.parentName ? [['Nama Orang Tua', stu.parentName]] : []),
          ...(stu.address ? [['Alamat', stu.address]] : [])
        ];
        const htmlTable = `<table class="smart-identity-table" style="width:100%;border-collapse:collapse;border:none;margin:6pt 0 8pt 18pt;font-family:'Times New Roman',serif;font-size:12pt;"><tbody>${rows.map(([k, v]) => `<tr><td style="width:165px;border:none;padding:1.5pt 4pt 1.5pt 0;vertical-align:top;">${escTxt(k)}</td><td style="width:14px;border:none;padding:1.5pt 4pt;vertical-align:top;">:</td><td style="border:none;padding:1.5pt 0;vertical-align:top;"><strong>${k === 'Nama Lengkap' ? escTxt(v) : ''}</strong>${k === 'Nama Lengkap' ? '' : escTxt(v)}</td></tr>`).join('')}</tbody></table>`;
        targetPage.insertAdjacentHTML('beforeend', htmlTable);
        targetPage.dispatchEvent(new Event('input', { bubbles: true }));
        showToast(`✓ Biodata "${stu.name}" disisipkan ke kertas Word Pro.`, 'success');
      },
      onApplyTeacherSppd: (teachers) => {
        const { docModel, unitId, school } = buildSuratTugasSppdFromSimdikTeachers(teachers);
        const { pages, meta } = docModelToSmartPages(docModel, school);
        smartDoc = {
          pages,
          targetUnitId: unitId,
          schoolProfile: school,
          meta: { ...(meta || {}), title: 'SURAT TUGAS & SPPD' }
        };
        store.setState({
          activeSmartVaultId: null,
          document: docModel,
          smartDocument: smartDoc
        }, true);
        renderAllSmartPages(pages);
        updateStatusCounters();
        updateSmartVaultBadge?.();
        schedulePersistSmartDoc();
        showToast(`✓ Surat Tugas & SPPD 3 halaman untuk ${teachers.length} guru siap di Word Pro!`, 'success');
      },
      onInsertTeacherBlock: (teacher) => {
        const targetPage = pagesStack.querySelector('.smart-editable-page:focus') || pagesStack.querySelector('.smart-editable-page');
        if (!targetPage) return;
        const rows = [
          ['Nama Lengkap', teacher.name || '-'],
          ['NIP', teacher.nip || '-'],
          ['Jabatan', teacher.jabatan || 'Guru']
        ];
        const htmlTable = `<table class="smart-identity-table" style="width:100%;border-collapse:collapse;border:none;margin:6pt 0 8pt 18pt;font-family:'Times New Roman',serif;font-size:12pt;"><tbody>${rows.map(([k, v]) => `<tr><td style="width:165px;border:none;padding:1.5pt 4pt 1.5pt 0;vertical-align:top;">${escTxt(k)}</td><td style="width:14px;border:none;padding:1.5pt 4pt;vertical-align:top;">:</td><td style="border:none;padding:1.5pt 0;vertical-align:top;">${escTxt(v)}</td></tr>`).join('')}</tbody></table>`;
        targetPage.insertAdjacentHTML('beforeend', htmlTable);
        targetPage.dispatchEvent(new Event('input', { bubbles: true }));
        showToast(`✓ Data guru "${teacher.name}" disisipkan ke kertas Word Pro.`, 'success');
      }
    });
  });

  // =========================================================================
  // CARI & GANTI CEPAT (CTRL+F / CTRL+H) LINTAS HALAMAN WORD PRO
  // =========================================================================
  const findBarEl = container.querySelector('#smart-find-replace-bar');
  const findInputEl = container.querySelector('#smart-find-input');
  const replaceInputEl = container.querySelector('#smart-replace-input');
  const findCaseEl = container.querySelector('#smart-find-case');
  const findCountEl = container.querySelector('#smart-find-count');
  let findMatches = [];
  let activeFindIdx = -1;

  function clearFindHighlights() {
    if (typeof CSS !== 'undefined' && CSS.highlights) {
      CSS.highlights.delete('smart-find-all');
      CSS.highlights.delete('smart-find-current');
    }
  }

  function collectSmartFindMatches() {
    findMatches = [];
    const query = findInputEl?.value || '';
    if (!query) {
      activeFindIdx = -1;
      clearFindHighlights();
      if (findCountEl) findCountEl.textContent = '0/0';
      return;
    }

    const caseSensitive = Boolean(findCaseEl?.checked);
    const needle = caseSensitive ? query : query.toLowerCase();
    const pagesEls = [...pagesStack.querySelectorAll('.smart-editable-page')];

    pagesEls.forEach((pageEl) => {
      const walker = document.createTreeWalker(pageEl, NodeFilter.SHOW_TEXT, null);
      let textNode;
      while ((textNode = walker.nextNode())) {
        const raw = textNode.nodeValue || '';
        if (!raw) continue;
        const hay = caseSensitive ? raw : raw.toLowerCase();
        let pos = 0;
        while ((pos = hay.indexOf(needle, pos)) !== -1) {
          findMatches.push({ node: textNode, start: pos, end: pos + query.length });
          pos += Math.max(1, query.length);
        }
      }
    });

    if (findMatches.length === 0) {
      activeFindIdx = -1;
      clearFindHighlights();
    } else {
      if (activeFindIdx < 0 || activeFindIdx >= findMatches.length) activeFindIdx = 0;
      paintSmartFindHighlights();
    }
    if (findCountEl) {
      findCountEl.textContent = findMatches.length > 0 ? `${activeFindIdx + 1}/${findMatches.length}` : '0/0';
    }
  }

  function paintSmartFindHighlights() {
    clearFindHighlights();
    if (findMatches.length === 0 || typeof Range === 'undefined') return;
    if (typeof CSS !== 'undefined' && CSS.highlights && typeof Highlight !== 'undefined') {
      const allRanges = [];
      let curRange = null;
      findMatches.forEach((m, i) => {
        try {
          const r = document.createRange();
          r.setStart(m.node, m.start);
          r.setEnd(m.node, m.end);
          if (i === activeFindIdx) curRange = r;
          else allRanges.push(r);
        } catch {}
      });
      if (allRanges.length > 0) CSS.highlights.set('smart-find-all', new Highlight(...allRanges));
      if (curRange) CSS.highlights.set('smart-find-current', new Highlight(curRange));
    }
  }

  function jumpToFindMatch(step = 1) {
    if (findMatches.length === 0) collectSmartFindMatches();
    if (findMatches.length === 0) return;
    activeFindIdx = (activeFindIdx + step + findMatches.length) % findMatches.length;
    const match = findMatches[activeFindIdx];
    paintSmartFindHighlights();
    if (findCountEl) findCountEl.textContent = `${activeFindIdx + 1}/${findMatches.length}`;
    try {
      const r = document.createRange();
      r.setStart(match.node, match.start);
      r.setEnd(match.node, match.end);
      const sel = window.getSelection();
      if (sel) {
        sel.removeAllRanges();
        sel.addRange(r);
      }
      match.node.parentElement?.scrollIntoView({ behavior: 'smooth', block: 'center' });
    } catch {}
  }

  function openSmartFindReplaceBar({ focusReplace = false } = {}) {
    if (!findBarEl) return;
    findBarEl.classList.remove('hidden');
    const selectedTxt = window.getSelection()?.toString()?.trim();
    if (selectedTxt && selectedTxt.length <= 60 && findInputEl && !findInputEl.value) {
      findInputEl.value = selectedTxt;
    }
    collectSmartFindMatches();
    if (focusReplace && findInputEl?.value && replaceInputEl) {
      replaceInputEl.focus();
      replaceInputEl.select();
    } else if (findInputEl) {
      findInputEl.focus();
      findInputEl.select();
    }
  }

  function closeSmartFindReplaceBar() {
    findBarEl?.classList.add('hidden');
    clearFindHighlights();
    findMatches = [];
    activeFindIdx = -1;
  }

  container.querySelector('#smart-btn-find-replace')?.addEventListener('click', () => {
    if (findBarEl && !findBarEl.classList.contains('hidden')) closeSmartFindReplaceBar();
    else openSmartFindReplaceBar();
  });
  container.querySelector('#smart-find-close')?.addEventListener('click', closeSmartFindReplaceBar);
  findInputEl?.addEventListener('input', () => { activeFindIdx = 0; collectSmartFindMatches(); });
  findCaseEl?.addEventListener('change', () => { activeFindIdx = 0; collectSmartFindMatches(); });
  container.querySelector('#smart-find-next')?.addEventListener('click', () => jumpToFindMatch(1));
  container.querySelector('#smart-find-prev')?.addEventListener('click', () => jumpToFindMatch(-1));

  findInputEl?.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      jumpToFindMatch(e.shiftKey ? -1 : 1);
    } else if (e.key === 'Escape') {
      closeSmartFindReplaceBar();
    }
  });
  replaceInputEl?.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') closeSmartFindReplaceBar();
  });

  container.querySelector('#smart-replace-one')?.addEventListener('click', () => {
    if (findMatches.length === 0) collectSmartFindMatches();
    if (activeFindIdx < 0 || !findMatches[activeFindIdx]) return;
    const replacement = replaceInputEl?.value ?? '';
    const m = findMatches[activeFindIdx];
    pushUndoSnapshot();
    const curVal = m.node.nodeValue || '';
    m.node.nodeValue = curVal.slice(0, m.start) + replacement + curVal.slice(m.end);
    schedulePersistSmartDoc();
    scheduleReflowPagination();
    collectSmartFindMatches();
    if (findMatches.length > 0) jumpToFindMatch(0);
    showToast('1 teks berhasil diganti.', 'success');
  });

  container.querySelector('#smart-replace-all')?.addEventListener('click', () => {
    collectSmartFindMatches();
    if (findMatches.length === 0) {
      showToast('Tidak ada teks yang cocok untuk diganti.', 'warning');
      return;
    }
    const replacement = replaceInputEl?.value ?? '';
    const totalReplaced = findMatches.length;
    pushUndoSnapshot();
    // Ganti mundur per node agar indeks offset teks sebelumnya tidak bergeser
    const byNode = new Map();
    findMatches.forEach((m) => {
      if (!byNode.has(m.node)) byNode.set(m.node, []);
      byNode.get(m.node).push(m);
    });
    byNode.forEach((list, textNode) => {
      let val = textNode.nodeValue || '';
      for (let i = list.length - 1; i >= 0; i--) {
        const m = list[i];
        val = val.slice(0, m.start) + replacement + val.slice(m.end);
      }
      textNode.nodeValue = val;
    });
    schedulePersistSmartDoc();
    scheduleReflowPagination();
    collectSmartFindMatches();
    showToast(`✓ ${totalReplaced} kecocokan berhasil diganti di seluruh halaman.`, 'success');
  });

  // =========================================================================
  // RIWAYAT VERSI DOKUMEN GUDANG & SNAPSHOT SESI (VERSION HISTORY)
  // =========================================================================
  function openSmartVersionHistoryModal() {
    const activeEntry = store.getActiveVaultEntry('smart');
    const vaultHistory = Array.isArray(activeEntry?.versionHistory) ? activeEntry.versionHistory : [];
    const sessionUndoCount = smartUndoStack.length;

    const vaultRowsHtml = !activeEntry
      ? `<div style="padding:14px; background:#f8fafc; border:1px solid #e2e8f0; border-radius:10px; font-size:12.5px; color:#475569;">
           Dokumen ini masih berupa draf baru. Simpan ke <strong>Gudang Surat (Ctrl+S)</strong> terlebih dahulu agar setiap revisinya tercatat permanen di riwayat versi.
         </div>`
      : vaultHistory.length === 0
      ? `<div style="padding:14px; background:#f8fafc; border:1px solid #e2e8f0; border-radius:10px; font-size:12.5px; color:#475569;">
           Belum ada riwayat versi tersimpan untuk <strong>${escapeHtmlText(activeEntry.title)}</strong>. Tekan <strong>Ctrl+S</strong> untuk menyimpan versi baru.
         </div>`
      : `<div style="display:grid; gap:8px;">
          ${vaultHistory.map((ver, idx) => {
            const when = ver.savedAt ? new Date(ver.savedAt).toLocaleString('id-ID', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' }) : '-';
            return `
              <div style="display:flex; justify-content:space-between; align-items:center; gap:10px; padding:10px 12px; border:1px solid ${idx === 0 ? '#86efac' : '#e2e8f0'}; background:${idx === 0 ? '#f0fdf4' : '#ffffff'}; border-radius:10px;">
                <div style="min-width:0;">
                  <div style="font-size:12.5px; font-weight:700; color:#0f172a;">
                    ${idx === 0 ? '✓ Versi Aktif Terbaru · ' : `Versi #${vaultHistory.length - idx} · `}${escapeHtmlText(ver.note || 'Simpan Perubahan')}
                  </div>
                  <div style="font-size:11.5px; color:#64748b; margin-top:2px;">
                    🕒 ${escapeHtmlText(when)} · 👤 ${escapeHtmlText(ver.savedBy || 'Pengguna')} · No: ${escapeHtmlText(ver.nomorSurat || '-')}
                  </div>
                </div>
                ${idx > 0 && ver.document ? `<button type="button" class="btn btn-sm btn-secondary btn-smart-restore-ver" data-ver-id="${escapeHtmlText(ver.versionId)}">Pulihkan Versi</button>` : '<span class="status-chip status-chip-green" style="font-size:10px;">Terkini</span>'}
              </div>
            `;
          }).join('')}
        </div>`;

    modalRoot.innerHTML = `
      <div class="modal-overlay">
        <div class="modal-card" style="max-width: 680px; width: 95%; max-height: 88vh; display: flex; flex-direction: column;">
          <div class="modal-header">
            <h3>🕒 Riwayat Versi Dokumen${activeEntry ? `: ${escapeHtmlText(activeEntry.title)}` : ''}</h3>
            <button type="button" class="modal-close" id="smart-modal-close">&times;</button>
          </div>
          <div class="modal-body" style="overflow-y: auto; display: grid; gap: 14px;">
            <div>
              <h4 style="margin:0 0 8px 0; font-size:13px; color:#0f172a;">Riwayat Tersimpan di Gudang Surat (Maks 10 Versi)</h4>
              ${vaultRowsHtml}
            </div>
            <div style="padding-top:10px; border-top:1px solid #e2e8f0; display:flex; justify-content:space-between; align-items:center; gap:10px;">
              <div style="font-size:12px; color:#475569;">
                <strong>Undo Sesi Aktif:</strong> ${sessionUndoCount} langkah perubahan lokal tersedia di memori kanvas.
              </div>
              <button type="button" class="btn btn-sm btn-secondary" id="smart-modal-step-undo" ${sessionUndoCount === 0 ? 'disabled' : ''}>↶ Undo 1 Langkah</button>
            </div>
          </div>
          <div class="modal-footer">
            <button type="button" class="btn btn-primary" id="smart-modal-close-btn">Tutup</button>
          </div>
        </div>
      </div>
    `;
    modalRoot.querySelector('#smart-modal-close').onclick = closeSmartModal;
    modalRoot.querySelector('#smart-modal-close-btn').onclick = closeSmartModal;
    modalRoot.querySelector('#smart-modal-step-undo')?.addEventListener('click', () => {
      closeSmartModal();
      container.querySelector('#smart-btn-undo')?.click();
    });
    modalRoot.querySelectorAll('.btn-smart-restore-ver').forEach((btn) => {
      btn.addEventListener('click', () => {
        if (!activeEntry) return;
        const restored = store.restoreLetterVaultVersion(activeEntry.id, btn.dataset.verId);
        if (!restored || !restored.document) {
          showToast('Gagal memulihkan versi dokumen.', 'error');
          return;
        }
        pushUndoSnapshot();
        const converted = docModelToSmartPages(restored.document, store.getSchoolProfile());
        smartDoc = { pages: converted.pages, meta: converted.meta };
        store.setState({ smartDocument: smartDoc }, false);
        renderAllSmartPages(smartDoc.pages);
        updateSmartVaultBadge();
        closeSmartModal();
        showToast('✓ Versi dokumen sebelumnya berhasil dipulihkan!', 'success');
      });
    });
  }

  container.querySelector('#smart-btn-version-history')?.addEventListener('click', openSmartVersionHistoryModal);

  // =========================================================================
  // FEEDBACK REVISI KEPALA SEKOLAH TERHUBUNG LANGSUNG KE AI SURGICAL
  // =========================================================================
  const kepsekRevBannerEl = container.querySelector('#smart-kepsek-revision-banner');

  function renderKepsekRevisionBanner() {
    const rev = store.getPendingKepsekRevision();
    if (!kepsekRevBannerEl) return;
    if (!rev) {
      kepsekRevBannerEl.classList.add('hidden');
      kepsekRevBannerEl.innerHTML = '';
      return;
    }

    kepsekRevBannerEl.classList.remove('hidden');
    kepsekRevBannerEl.innerHTML = `
      <div class="smart-rev-head">
        <div>
          <span class="status-chip status-chip-red" style="font-size:10.5px;">📝 Catatan Revisi Kepala Sekolah</span>
          <strong style="margin-left:6px; font-size:13px; color:#0f172a;">${escapeHtmlText(rev.title || 'Surat')} (${escapeHtmlText(rev.nomorSurat || '-')})</strong>
        </div>
        <button type="button" class="smart-tbl-btn" id="smart-rev-dismiss" title="Sembunyikan banner revisi">✕ Tutup</button>
      </div>
      <div class="smart-rev-reason">"${escapeHtmlText(rev.reason || 'Perlu penyesuaian data sebelum ACC QR.')}"</div>
      <div class="smart-rev-actions">
        <button type="button" class="btn btn-sm btn-primary" id="smart-rev-auto-ai">🤖 Perbaiki Otomatis Sesuai Catatan (AI Surgical)</button>
        <button type="button" class="btn btn-sm btn-success" id="smart-rev-resubmit-acc">📨 Kirim Ajukan Ulang ACC Ini</button>
      </div>
    `;

    kepsekRevBannerEl.querySelector('#smart-rev-dismiss').onclick = () => {
      store.clearPendingKepsekRevision();
      renderKepsekRevisionBanner();
    };

    const runKepsekAiFix = () => {
      const promptTxt = `Lakukan perbaikan bedah (surgical) pada surat terbuka sesuai catatan revisi Kepala Sekolah berikut TANPA merombak tata letak atau struktur tabel: "${rev.reason}".`;
      return runSmartAiEdit(promptTxt);
    };

    kepsekRevBannerEl.querySelector('#smart-rev-auto-ai').onclick = runKepsekAiFix;

    kepsekRevBannerEl.querySelector('#smart-rev-resubmit-acc').onclick = async (e) => {
      const btn = e.currentTarget;
      btn.disabled = true;
      btn.textContent = 'Mengirim ACC Ulang...';
      try {
        const livePages = collectLivePagesData();
        const activeModel = getActiveSmartDocModel();
        const snap = extractSmartSnapshotFromPages(livePages, store.getSchoolProfile());
        const summaryText = (snap.blocks || []).filter(b => b.type === 'paragraph' && b.text).map(b => b.text).join(' ').slice(0, 160);
        const res = await requestAccCloud({
          outgoingId: rev.outgoingId,
          signerRole: rev.signerRole || 'kepala_sekolah',
          requestNote: `Sudah direvisi sesuai catatan Kepsek: ${rev.reason}`.slice(0, 200),
          title: snap.letterTitle || rev.title,
          recipientName: snap.tujuan || undefined,
          perihal: snap.hal || undefined,
          tanggalSurat: snap.signer?.date || undefined,
          summary: summaryText || undefined,
          documentSnapshot: { ...activeModel, pages: livePages }
        });
        if (!res.ok || !res.item) {
          throw new Error(res.error || 'Gagal mengajukan ulang ACC ke server.');
        }
        store.upsertOutgoingLetterFromCloud(res.item);
        if (res.syncRev) setLastKnownSyncRev(res.syncRev);
        store.clearPendingKepsekRevision();
        renderKepsekRevisionBanner();
        showToast('📨 Surat hasil revisi berhasil diajukan ulang ke Antrean ACC Kepala Sekolah!', 'success');
      } catch (err) {
        btn.disabled = false;
        btn.textContent = '📨 Kirim Ajukan Ulang ACC Ini';
        showToast(err.message, 'error');
      }
    };

    if (rev.autoRunAi) {
      store.setPendingKepsekRevision({ ...rev, autoRunAi: false });
      setTimeout(() => runKepsekAiFix(), 180);
    }
  }
  renderKepsekRevisionBanner();

  // Tombol Refresh / Bersihkan Lembar Kerja Word Pro
  container.querySelector('#smart-btn-refresh')?.addEventListener('click', openSmartRefreshConfirmModal);

  // Modal Catat Surat Keluar Resmi (berbagi nomor urut buku agenda!)
  container.querySelector('#smart-btn-record-outgoing')?.addEventListener('click', () => openSmartRecordOutgoingModal({ clearAfterSave: false }));

  // Shortcut Global Word Pro (MS Word Standard: Ctrl+N/Alt+N, Ctrl+S/F12, Ctrl+O/Alt+O, Ctrl+P, Ctrl+F/H, Zoom, Format & About/F1)
  const smartWorkspaceRoot = container.querySelector('.smart-word-workspace');
  const onSmartGlobalKeyDown = (e) => {
    if (!smartWorkspaceRoot || !smartWorkspaceRoot.isConnected) {
      document.removeEventListener('keydown', onSmartGlobalKeyDown);
      clearFindHighlights();
      return;
    }
    if (document.body?.dataset?.appMode && document.body.dataset.appMode !== 'word') return;
    const key = String(e.key || '').toLowerCase();
    const ctrl = Boolean(e.ctrlKey || e.metaKey);
    const activeEl = document.activeElement;
    const isPlainInputFocused = Boolean(
      activeEl && (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA' || activeEl.tagName === 'SELECT')
    );
    const hasOpenModal = Boolean(modalRoot && modalRoot.innerHTML.trim());

    if (e.key === 'F1' || (ctrl && !e.shiftKey && !e.altKey && key === '/')) {
      e.preventDefault();
      document.querySelector('.nav-tab[data-tab="about"]')?.click();
      return;
    }

    if (hasOpenModal) return;

    const isSaveAs = (ctrl && e.shiftKey && key === 's') || e.key === 'F12';
    const isSave = ctrl && !e.shiftKey && !e.altKey && key === 's';
    const isNewDoc = (ctrl && !e.shiftKey && !e.altKey && key === 'n') || (e.altKey && !ctrl && !e.shiftKey && key === 'n');
    const isOpenVault = (ctrl && !e.shiftKey && !e.altKey && key === 'o') || (e.altKey && !ctrl && !e.shiftKey && key === 'o');
    const isPrint = ctrl && !e.shiftKey && !e.altKey && key === 'p';
    const isAuthorize = ctrl && e.shiftKey && !e.altKey && key === 'e';
    const isFind = ctrl && !e.altKey && (key === 'f' || key === 'h') && !e.shiftKey;
    const isFocusToggle = ctrl && e.shiftKey && !e.altKey && key === 'f';
    const isToggleKop = e.altKey && !ctrl && !e.shiftKey && key === 'k';

    if (isSaveAs) {
      e.preventDefault();
      openSmartSaveVaultModal({ mode: 'save-as', clearAfterSave: false });
      return;
    }
    if (isSave) {
      e.preventDefault();
      performSmartSave({ clearAfterSave: false });
      return;
    }
    if (isNewDoc) {
      e.preventDefault();
      openSmartRefreshConfirmModal();
      return;
    }
    if (isOpenVault) {
      e.preventDefault();
      document.querySelector('.nav-tab[data-tab="vault"]')?.click();
      return;
    }
    if (isPrint) {
      e.preventDefault();
      container.querySelector('#smart-btn-print-doc')?.click();
      return;
    }
    if (isAuthorize) {
      e.preventDefault();
      openSmartRecordOutgoingModal({ clearAfterSave: false });
      return;
    }
    if (isFind) {
      e.preventDefault();
      openSmartFindReplaceBar({ focusReplace: key === 'h' });
      return;
    }
    if (isFocusToggle) {
      e.preventDefault();
      container.querySelector('#smart-btn-focus-mode')?.click();
      return;
    }
    if (isToggleKop) {
      e.preventDefault();
      container.querySelector('#smart-btn-toggle-kop')?.click();
      return;
    }

    // Zoom Kanvas ala Word (Ctrl + / - / 0)
    if (ctrl && !e.altKey && (key === '=' || key === '+' || e.code === 'NumpadAdd')) {
      e.preventDefault();
      currentZoom = Math.min(2.0, Number((currentZoom + 0.1).toFixed(2)));
      applyZoom({ fromUser: true });
      return;
    }
    if (ctrl && !e.altKey && (key === '-' || key === '_' || e.code === 'NumpadSubtract')) {
      e.preventDefault();
      currentZoom = Math.max(0.3, Number((currentZoom - 0.1).toFixed(2)));
      applyZoom({ fromUser: true });
      return;
    }
    if (ctrl && !e.altKey && !e.shiftKey && (key === '0' || e.code === 'Numpad0')) {
      e.preventDefault();
      currentZoom = 1;
      applyZoom({ fromUser: true });
      return;
    }

    if (isPlainInputFocused) return;

    // Shortcut Pemformatan Teks & Paragraf Word Pro
    if (ctrl && !e.altKey && !e.shiftKey && (key === 'l' || key === 'e' || key === 'r' || key === 'j')) {
      e.preventDefault();
      const alignMap = { l: 'justifyLeft', e: 'justifyCenter', r: 'justifyRight', j: 'justifyFull' };
      execSmartCommand(alignMap[key]);
      return;
    }
    if (ctrl && e.shiftKey && !e.altKey && (key === 'l' || key === '*' || e.code === 'Digit8')) {
      e.preventDefault();
      execSmartCommand('insertUnorderedList');
      return;
    }
    if (ctrl && e.shiftKey && !e.altKey && (key === '&' || e.code === 'Digit7')) {
      e.preventDefault();
      execSmartCommand('insertOrderedList');
      return;
    }
    if (ctrl && !e.altKey && !e.shiftKey && key === ']') {
      e.preventDefault();
      container.querySelector('#smart-btn-font-up')?.click();
      return;
    }
    if (ctrl && !e.altKey && !e.shiftKey && key === '[') {
      e.preventDefault();
      container.querySelector('#smart-btn-font-down')?.click();
      return;
    }
    if (ctrl && !e.altKey && !e.shiftKey && key === '\\') {
      e.preventDefault();
      execSmartCommand('removeFormat');
      return;
    }
    if (ctrl && e.altKey && !e.shiftKey && ['0', '1', '2', '3'].includes(key)) {
      e.preventDefault();
      const tagMap = { '0': '<p>', '1': '<h1>', '2': '<h2>', '3': '<h3>' };
      execSmartCommand('formatBlock', tagMap[key]);
    }
  };
  document.addEventListener('keydown', onSmartGlobalKeyDown);
}
