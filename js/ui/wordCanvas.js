/**
 * wordCanvas.js - Antarmuka Lembar Kerja Microsoft Word Asli & AI Copilot Persuratan
 * Fitur:
 * 1. Ribbon 2-Row lengkap standar Microsoft Word (Font & Paragraph lengkap sesuai Screenshot).
 * 2. Pratinjau skala nyata A4 & F4 dengan pengaturan margin tanpa clipping / z-index tepat.
 * 3. Zoom In/Out khusus kanvas lembar kerja, menjaga ribbon dan sidebar tetap tetap.
 * 4. Gudang Kop Surat (Galeri Kop) dengan pratinjau thumbnail dan pemilihan 1-klik.
 * 5. Integrasi Gudang API di AI Copilot dengan pemilih model real-time.
 */

import { store, createEmptyDocumentModel, computeDefaultDesktopZoom } from '../state.js';
import { renderDocx } from '../docx/render.js';
import { parseDocxForEditing, applyCanvasEditsToDocx, convertDocxToDocumentModel } from '../docx/patch.js';
import { polishMessyDocumentWithAi, editDocumentWithAi, convertAiBlocksToDocumentBlocks } from '../ai/client.js';
import { shouldAllowLayoutRestructure, buildSurgicalIndexFromDocModel, applySurgicalPatchesToDocModel } from '../ai/surgicalEdit.js';
import {
  SUPPORTED_FONT_FAMILIES,
  PAGE_NUMBERING_DEFAULT,
  HEADER_FOOTER_DEFAULT,
  WATERMARK_DEFAULT,
  cssLenToCm,
  getListStyleSpec,
  formatPageNumberLabel,
  normalizePageNumbering,
  normalizeHeaderFooter,
  normalizeWatermark,
  normalizePageSetupOptions,
  extractPageSetupFromAiPayload
} from '../letters/wordFormat.js';
import { summarizeKnowledgeBaseStats, describeAiMatchFeedback } from '../ai/knowledgeBase.js';
import { renderCanvasVaultBadge, openLockedMasterSaveChoiceModal, buildMetaAutoScanBarHtml, buildVaultSaveScanBarHtml, buildVaultCategoryOptionsHtml, wireMetaAutoScanBar } from './vaultSaveHelper.js';
import { mountCompactChatDrawer } from './aiChatWorkspace.js';
import { LETTER_TYPE_CODES, formatSmartNomorSurat } from '../letters/numbering.js';
import { extractDocumentMetadata, buildDocumentDownloadFilename } from '../letters/smartNaming.js';
import { prepareDocModelForDocxExport } from '../letters/imageMedia.js';
import { exportPaperSheetsToPdf, exportDocModelToVectorPdf } from '../utils/pdfExport.js';
import { sanitizePastedHtml } from '../utils/htmlSanitizer.js';
import {
  createAutoRecoverController,
  openAutoRecoverModal,
  openProseMirrorWorkspaceModal
} from './unifiedEditorBridge.js';
import {
  getSchoolCodeFromProfile,
  detectTargetUnitFromText,
  resolveSchoolProfileForUnit,
  resolveDocumentSchoolProfile,
  adaptDocumentModelForUnit
} from '../letters/schoolProfile.js';
import { applySignatureModeToDocModel, buildSignerSelectionInfo, formatSignerNipLine } from '../letters/verification.js';
import { buildSuratTugasSppdDocModel } from '../letters/templates/suratTugasSppd.js';
import { attachInteractiveTables } from './tableInteraction.js';
import {
  buildAdvancedTableContextBarHtml,
  attachAdvancedTableController,
  openCustomTableBuilderModal,
  applyTableBorderStyle,
  readCellBordersMap,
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
import { canSignWithRole, resolveDefaultAllowedSignerRole } from '../auth/permissions.js';
import { requestAccCloud } from '../sync/workspaceClient.js';
import { extractClipboardImageFiles, processEmbeddedImageSource } from '../letters/imageMedia.js';
import { buildDocImageFigureHtml, readImageBlockFromElement, attachInteractiveImages, attachInteractiveSignatureElements } from './imageCanvasHelper.js';
import { setLastKnownSyncRev } from '../sync/liveSync.js';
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
  requestAccForOutgoing,
  refreshActiveCanvasQr,
  removeActiveCanvasQr,
  printWithTemporaryQrOverlay,
  openVectorPdfPrintPreviewModal,
  syncGlobalPrintPageStyle
} from './printChoiceModal.js';
import { downloadFile } from '../utils/download.js';
import { showToast } from './notification.js';
import { DEFAULT_KOP_DATA_URL } from '../letters/defaultKop.js';
import {
  uiIcon,
  ICON_GALLERY, ICON_EYE, ICON_EYE_OFF, ICON_UPLOAD,
  ICON_SAVE, ICON_SEND_OUT, ICON_ARCHIVE, ICON_DOC_UPLOAD, ICON_CONVERT,
  ICON_SPARKLE, ICON_WAND, ICON_DOWNLOAD, ICON_PRINTER,
  ICON_SETTINGS, ICON_RULER, ICON_SCHOOL, ICON_SHADING, ICON_DOC,
  ICON_ALIGN_LEFT, ICON_ALIGN_CENTER, ICON_ALIGN_RIGHT, ICON_ALIGN_JUSTIFY,
  ICON_LIST_BULLET, ICON_LIST_NUMBER, ICON_OUTDENT, ICON_INDENT, ICON_ERASER,
  ICON_TABLE, ICON_UNDO, ICON_REDO, ICON_PILCROW, ICON_GLOBE, ICON_MAXIMIZE,
  ICON_PORTRAIT, ICON_MAIL, ICON_FOLDER, ICON_BUILDING, ICON_ID_CARD,
  ICON_BRIEFCASE, ICON_USERS, ICON_CALENDAR, ICON_TARGET, ICON_PLUS,
  ICON_BOT_SPARK, ICON_OPEN_BOOK, ICON_PENCIL_NOTE, ICON_REFRESH, ICON_COPY_DOC,
  ICON_CLIPBOARD_CHECK, ICON_SCISSORS, ICON_PASTE, ICON_PAINTBRUSH,
  ICON_IMAGE, ICON_SHAPES, ICON_LINK, ICON_MINUS, ICON_PAGE_BREAK,
  ICON_COLUMNS, ICON_BORDERS, ICON_LINE_SPACING, ICON_CALLOUT,
  ICON_PDF, ICON_SPREADSHEET, ICON_GRADUATION, ICON_QR,
  ICON_HEADER_FOOTER, ICON_HASH, ICON_PALETTE, ICON_SPELLCHECK,
  ICON_FOCUS, ICON_FIT_WIDTH, ICON_FIT_PAGE, ICON_PANEL_LEFT,
  ICON_PANEL_RIGHT, ICON_CHEVRON_UP, ICON_CHEVRON_DOWN, ICON_TRASH,
  ICON_SEARCH, ICON_HISTORY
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

let syncTimer = null;
let wordPaginateTimer = null;
let isWordPaginating = false;
let isCopilotOpenState = null;

export function renderWordCanvas(container) {
  if (!container) return;
  closeAllFixedRibbonPopovers();
  syncGlobalPrintPageStyle(store.getState().letterOptions);

  // Pastikan scroll jendela utama selalu di titik (0,0) agar bagian kiri header & ribbon tidak pernah tergeser keluar layar
  if ('scrollRestoration' in history) {
    history.scrollRestoration = 'manual';
  }
  window.scrollTo(0, 0);
  document.documentElement.scrollLeft = 0;
  document.body.scrollLeft = 0;

  const state = store.getState();
  // Pastikan nomor surat di lembar kerja selalu otomatis mengikuti nomor urut Surat Keluar berikutnya bila masih default atau sudah tercatat keluar
  store.syncActiveDocumentNumberToNextOutgoing(false);
  const freshState = store.getState();
  const doc = freshState.document;
  const opts = normalizePageSetupOptions(state.letterOptions || {});
  const paperSize = opts.paperSize || 'a4';
  const orientation = opts.orientation || 'portrait';
  const customMargins = opts.margins || { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 };
  const fontFamily = opts.fontFamily || 'Times New Roman';
  const fontSize = opts.fontSize || '12';
  const lineSpacing = opts.lineSpacing || '1.15';
  const pageNumbering = opts.pageNumbering || PAGE_NUMBERING_DEFAULT;
  const showKop = opts.showKop !== false;
  const zoomLevel = state.zoomUserAdjusted ? (state.zoomLevel || 100) : computeDefaultDesktopZoom();
  const apiVault = store.getApiVault();
  const activeApi = store.getActiveApi();
  const vaultLetters = store.getLetterVault();
  const kbStats = summarizeKnowledgeBaseStats(vaultLetters);
  const activeDocx = state.activeUploadedDocx;

  const isDocxPreviewMode = (state.docxViewMode === 'native_preview');
  let structured = activeDocx?.structured;
  if (activeDocx && !structured && activeDocx.paragraphs) {
    const paras = activeDocx.paragraphs;
    let titleP = paras.find(p => p.role === 'title') || paras.find(p => p.originalText && p.originalText.toUpperCase().startsWith('SURAT ') && p.originalText.length <= 75);
    let nomorP = paras.find(p => p.role === 'nomor') || paras.find(p => /^(nomor|no)\s*:/i.test(p.originalText || ''));
    structured = {
      isAlHawari: paras.some(p => /al-hawari/i.test(p.originalText || '')),
      title: { text: titleP ? titleP.currentText || titleP.originalText : activeDocx.parsedMeta?.title || 'SURAT RESMI', index: titleP ? titleP.index : -1 },
      nomor: { text: nomorP ? nomorP.currentText || nomorP.originalText : activeDocx.parsedMeta?.nomor || '', index: nomorP ? nomorP.index : -1 },
      identityRows: [],
      bodyParagraphs: paras.filter(p => p !== titleP && p !== nomorP && p.role !== 'kop').map(p => ({
        index: p.index,
        text: p.currentText || p.originalText,
        alignment: p.alignment || 'justify',
        isBold: p.isBold
      })),
      closing: null,
      signature: {
        date: activeDocx.parsedMeta?.date || 'Garut, 14 November 2026',
        dateIndex: -1,
        title: 'Kepala Sekolah',
        titleIndex: -1,
        signer: activeDocx.parsedMeta?.signer || store.getEffectiveSchoolForDocument()?.principalName || 'Dian Nurhamdani, S.Pd.',
        signerIndex: -1,
        nip: '-',
        nipIndex: -1
      }
    };
  }

  const docxTitleText = structured?.title?.text || activeDocx?.parsedMeta?.title || 'SURAT RESMI';
  const docxTitleIdx = structured?.title?.index ?? -1;
  const docxNomorText = structured?.nomor?.text || activeDocx?.parsedMeta?.nomor || '';
  const docxNomorIdx = structured?.nomor?.index ?? -1;
  const docxBodyList = structured?.bodyParagraphs || [];
  const docxIdentityRows = structured?.identityRows || [];
  const docxClosing = structured?.closing;
  const effectiveDocSchool = store.getEffectiveSchoolForDocument(doc);
  const docxSig = structured?.signature || {
    date: 'Garut, 14 November 2026',
    dateIndex: -1,
    title: 'Kepala Sekolah',
    titleIndex: -1,
    signer: effectiveDocSchool?.principalName || 'Dian Nurhamdani, S.Pd.',
    signerIndex: -1,
    nip: '-',
    nipIndex: -1
  };

  const kopBlock = (doc.blocks || []).find(b => b.type === 'letterKop');
  const kopImageUrl = kopBlock?.image || effectiveDocSchool?.kopImage || state.schoolProfile?.kopImage || DEFAULT_KOP_DATA_URL;

  // Temukan blok-blok surat (tanpa mengisi dummy otomatis saat lembar masih kosong)
  const rawTitleBlock = (doc.blocks || []).find(b => b.type === 'letterTitle');
  const hasTitleBlock = Boolean(rawTitleBlock && ((rawTitleBlock.title || '').trim() || (rawTitleBlock.nomor || '').trim()));
  const standaloneMetaBlock = (doc.blocks || []).find(b => b.type === 'letterMetaRecipient');
  const hasVisibleMeta = Boolean(
    (rawTitleBlock?.metaRecipient && !rawTitleBlock.metaRecipient.isDeleted) ||
    (standaloneMetaBlock && !standaloneMetaBlock.isDeleted)
  );
  const allSigBlocks = (doc.blocks || []).map((b, idx) => ({ b, idx })).filter(x => x.b?.type === 'letterSignature');
  const firstSigEntry = allSigBlocks[0] || null;
  const hasTrailingAfterFirstSig = Boolean(
    firstSigEntry &&
    (doc.blocks || []).slice(firstSigEntry.idx + 1).some(b =>
      b && b.type !== 'letterKop' && (
        b.type !== 'paragraph' ||
        ((Array.isArray(b.runs) ? b.runs.map(r => r.text || '').join('') : (b.text || '')).trim().length > 0)
      )
    )
  );
  const useInlineSigBlocks = Boolean(allSigBlocks.length > 1 || hasTrailingAfterFirstSig);
  const rawSigBlock = useInlineSigBlocks ? null : (firstSigEntry?.b || null);
  const hasSigBlock = Boolean(rawSigBlock && ((rawSigBlock.name || '').trim() || (rawSigBlock.title || '').trim() || (rawSigBlock.date || '').trim()));
  const hasMeaningfulBody = (doc.blocks || []).some(b => {
    if (b.type === 'identityTable' || b.type === 'table') return Array.isArray(b.rows) && b.rows.length > 0;
    if (b.type === 'list') return Array.isArray(b.items) && b.items.length > 0;
    if (b.type === 'paragraph') {
      const t = Array.isArray(b.runs) && b.runs.length > 0
        ? b.runs.map(r => r.text || '').join('')
        : (b.text || '');
      return t.trim().length > 0;
    }
    return false;
  });

  const isBlankSheet = !activeDocx && !hasTitleBlock && !hasSigBlock && !hasVisibleMeta && !hasMeaningfulBody;
  const nextAutoNomor = store.getNextFormattedOutgoingNomor({
    title: rawTitleBlock?.title || 'SURAT DINAS',
    forcedTypeCode: 'TU'
  }).nomorSurat;
  const titleBlock = hasTitleBlock ? rawTitleBlock : { title: '', nomor: '' };
  const rawMetaRecipient = rawTitleBlock?.metaRecipient || standaloneMetaBlock || ((isBlankSheet || doc.letterData?.metaRecipientDeleted) ? { isDeleted: true } : {
    metaRows: [
      { label: 'Sifat', value: 'Penting' },
      { label: 'Perihal', value: 'Undangan Rapat' }
    ],
    recipientLines: [
      'Kepada',
      'Yth. ...............',
      '__________________',
      'Di',
      'Tempat'
    ]
  });
  const isMetaDeleted = Boolean(
    isBlankSheet ||
    rawMetaRecipient?.isDeleted ||
    doc.letterData?.metaRecipientDeleted ||
    (!rawMetaRecipient?.metaRows?.length && !rawMetaRecipient?.recipientLines?.length && !rawMetaRecipient?.customHtml)
  );

  const docxMetaRows = (structured?.metaRows && structured.metaRows.length > 0)
    ? structured.metaRows
    : [
        { label: 'Sifat', value: 'Penting' },
        { label: 'Perihal', value: 'Undangan Rapat' }
      ];
  const docxRecipientLines = (structured?.recipientLines && structured.recipientLines.length > 0)
    ? structured.recipientLines
    : [
        'Kepada',
        'Yth. ...............',
        '__________________',
        'Di',
        'Tempat'
      ];

  const identityBlock = (doc.blocks || []).find(b => b.type === 'identityTable');
  const schoolSig = state.schoolProfile || {};
  const sigBlock = hasSigBlock ? rawSigBlock : {
    city: '',
    date: '',
    title: '',
    name: '',
    nip: ''
  };

  const bodyParagraphs = (doc.blocks || []).filter(b => b.type === 'paragraph');

  if (isCopilotOpenState === null) {
    isCopilotOpenState = typeof window !== 'undefined' ? window.innerWidth >= 1120 : true;
  }
  const panelPrefs = getPersistedPanelPrefs();
  if (isCopilotOpenState === null) {
    isCopilotOpenState = typeof window !== 'undefined' ? (window.innerWidth >= 1120 || panelPrefs.copilotPinned) : true;
  }
  const isCopilotOpen = Boolean(isCopilotOpenState);
  const isNavOpen = typeof window !== 'undefined' ? (window.innerWidth >= 1024 && !panelPrefs.navCollapsed) : true;
  const isRibbonCollapsed = Boolean(panelPrefs.ribbonCollapsed);

  container.innerHTML = `
    <div class="word-workspace" id="word-workspace-root">
      
      <!-- 1. CONTEXTUAL RIBBON TOOLBAR (ENTERPRISE GROUPED & COLLAPSIBLE) -->
      <div class="ws-ribbon-shell ${isRibbonCollapsed ? 'is-collapsed' : ''} no-print" id="word-ribbon-shell">
        <div class="ws-ribbon-tabbar">
          <div class="ws-ribbon-tabs" role="tablist" aria-label="Tab Ribbon Editor">
            <button type="button" role="tab" aria-selected="true" class="ws-ribbon-tab is-active" data-word-ribbon-tab="home">${uiIcon('doc', 14)}<span>Beranda</span></button>
            <button type="button" role="tab" aria-selected="false" class="ws-ribbon-tab" data-word-ribbon-tab="insert">${uiIcon('plus', 14)}<span>Sisipkan</span></button>
            <button type="button" role="tab" aria-selected="false" class="ws-ribbon-tab" data-word-ribbon-tab="layout">${uiIcon('ruler', 14)}<span>Tata Letak</span></button>
            <button type="button" role="tab" aria-selected="false" class="ws-ribbon-tab" data-word-ribbon-tab="document">${uiIcon('archive', 14)}<span>Dokumen</span></button>
          </div>

          <div class="ws-ribbon-right-tools">
            <div class="ws-unit-toggle" role="group" title="Pilih Sekolah / Kop / Kepala Sekolah untuk surat ini">
              <button type="button" class="doc-unit-switch-btn ${(effectiveDocSchool?.unitId || 'smk') === 'smk' ? 'is-active' : ''}" data-switch-doc-unit="smk">SMK</button>
              <button type="button" class="doc-unit-switch-btn ${(effectiveDocSchool?.unitId || 'smk') === 'smp' ? 'is-active' : ''}" data-switch-doc-unit="smp">SMP</button>
            </div>
            <button type="button" id="btn-quick-record-outgoing" class="ws-ribbon-chip-btn is-primary-action" title="Sahkan QR &amp; catat surat ini ke Buku Surat Keluar resmi">
              ${ICON_SEND_OUT} <span>Sahkan Dokumen</span>
            </button>
            <button type="button" id="word-btn-toggle-nav" class="ws-ribbon-chip-btn ${isNavOpen ? 'is-active' : ''}" title="Tampilkan / Sembunyikan Panel Navigasi" aria-label="Toggle Navigasi">
              ${ICON_PANEL_LEFT} <span>Navigasi</span>
            </button>
            <button id="btn-toggle-copilot" class="ws-ribbon-chip-btn ${isCopilotOpen ? 'is-active active' : ''}" type="button" title="Buka / Tutup Panel AI Copilot Persuratan" aria-label="Toggle AI Copilot">
              ${ICON_SPARKLE} <span>AI Copilot</span>
            </button>
            <button type="button" id="word-btn-collapse-ribbon" class="ws-icon-btn-sm" title="${isRibbonCollapsed ? 'Perluas Ribbon Toolbar' : 'Sembunyikan Ribbon Toolbar'}" aria-label="Collapse Ribbon">
              ${isRibbonCollapsed ? ICON_CHEVRON_DOWN : ICON_CHEVRON_UP}
            </button>
          </div>
        </div>

        <div class="word-ribbon ws-ribbon-body no-print">
          <!-- TAB 1: BERANDA -->
          <div class="ws-ribbon-panel is-active" data-word-ribbon-panel="home">
            <!-- Clipboard -->
            <div class="ribbon-group">
              <div class="ribbon-hybrid-row">
                <button type="button" class="ribbon-tile" id="word-btn-paste" title="Tempel dari Clipboard (Ctrl+V)" aria-label="Tempel">
                  ${ICON_PASTE}
                  <span>Tempel</span>
                </button>
                <div class="ribbon-rows-wrapper">
                  <div class="ribbon-row">
                    <button type="button" class="ribbon-btn-icon" id="word-btn-cut" title="Potong (Ctrl+X)" aria-label="Potong">${ICON_SCISSORS}</button>
                    <button type="button" class="ribbon-btn-icon" id="word-btn-copy" title="Salin (Ctrl+C)" aria-label="Salin">${ICON_COPY_DOC}</button>
                  </div>
                  <div class="ribbon-row">
                    <button class="ribbon-btn-icon" id="cmd-format-painter" type="button" title="Format Painter: salin gaya teks lalu sapukan ke teks tujuan" aria-label="Format Painter">${ICON_PAINTBRUSH}</button>
                    <button class="ribbon-btn-icon" id="cmd-clear-format" type="button" title="Hapus Semua Pemformatan" aria-label="Bersihkan Format">${ICON_ERASER}</button>
                  </div>
                </div>
              </div>
              <span class="ribbon-label">Clipboard</span>
            </div>

            <!-- Font -->
            <div class="ribbon-group">
              <div class="ribbon-rows-wrapper">
                <div class="ribbon-row">
                  <select id="cmd-font-family" class="ribbon-select" style="width: 132px;" title="Jenis Huruf" aria-label="Jenis Huruf">
                    <option value="Times New Roman" ${fontFamily === 'Times New Roman' ? 'selected' : ''}>Times New Roman</option>
                    <option value="Arial" ${fontFamily === 'Arial' ? 'selected' : ''}>Arial</option>
                    <option value="Calibri" ${fontFamily === 'Calibri' ? 'selected' : ''}>Calibri</option>
                    <option value="Segoe UI" ${fontFamily === 'Segoe UI' ? 'selected' : ''}>Segoe UI</option>
                    <option value="Georgia" ${fontFamily === 'Georgia' ? 'selected' : ''}>Georgia</option>
                    <option value="Courier New" ${fontFamily === 'Courier New' ? 'selected' : ''}>Courier New</option>
                  </select>

                  <select id="cmd-font-size" class="ribbon-select" style="width: 50px;" title="Ukuran Huruf" aria-label="Ukuran Huruf">
                    <option value="8" ${String(fontSize) === '8' ? 'selected' : ''}>8</option>
                    <option value="9" ${String(fontSize) === '9' ? 'selected' : ''}>9</option>
                    <option value="10" ${String(fontSize) === '10' ? 'selected' : ''}>10</option>
                    <option value="11" ${String(fontSize) === '11' ? 'selected' : ''}>11</option>
                    <option value="12" ${String(fontSize) === '12' ? 'selected' : ''}>12</option>
                    <option value="14" ${String(fontSize) === '14' ? 'selected' : ''}>14</option>
                    <option value="16" ${String(fontSize) === '16' ? 'selected' : ''}>16</option>
                    <option value="18" ${String(fontSize) === '18' ? 'selected' : ''}>18</option>
                    <option value="20" ${String(fontSize) === '20' ? 'selected' : ''}>20</option>
                    <option value="24" ${String(fontSize) === '24' ? 'selected' : ''}>24</option>
                    <option value="28" ${String(fontSize) === '28' ? 'selected' : ''}>28</option>
                    <option value="36" ${String(fontSize) === '36' ? 'selected' : ''}>36</option>
                  </select>

                  <button class="ribbon-btn-icon" id="cmd-grow-font" type="button" title="Perbesar Huruf (Ctrl+Shift+>)" aria-label="Perbesar Huruf"><strong>A<sup>+</sup></strong></button>
                  <button class="ribbon-btn-icon" id="cmd-shrink-font" type="button" title="Perkecil Huruf (Ctrl+Shift+<)" aria-label="Perkecil Huruf"><strong>A<sup>−</sup></strong></button>
                  <button class="ribbon-btn-icon" id="cmd-change-case" type="button" title="Ubah Kapitalisasi (Shift+F3)" aria-label="Ubah Kapitalisasi"><span style="font-weight: 600; font-size: 11.5px;">Aa</span></button>
                </div>

                <div class="ribbon-row">
                  <button class="ribbon-btn-icon" id="cmd-bold" type="button" title="Tebal (Ctrl+B)" aria-label="Tebal"><b>B</b></button>
                  <button class="ribbon-btn-icon" id="cmd-italic" type="button" title="Miring (Ctrl+I)" aria-label="Miring"><i style="font-family: Georgia, serif;">I</i></button>
                  <button class="ribbon-btn-icon" id="cmd-underline" type="button" title="Garis Bawah (Ctrl+U)" aria-label="Garis Bawah"><u>U</u></button>
                  <button class="ribbon-btn-icon" id="cmd-strike" type="button" title="Coret Tulisan (Strikethrough)" aria-label="Coret"><s>S</s></button>
                  <button class="ribbon-btn-icon" id="cmd-subscript" type="button" title="Subskrip (x₂)" aria-label="Subskrip">x<sub>2</sub></button>
                  <button class="ribbon-btn-icon" id="cmd-superscript" type="button" title="Superskrip (x²)" aria-label="Superskrip">x<sup>2</sup></button>
                  <span class="ribbon-divider"></span>

                  <div class="ribbon-btn-color-wrap" title="Warna Sorotan Teks (Stabilo)">
                    <button class="ribbon-btn-icon" id="btn-highlight-visual" type="button" aria-label="Warna Sorotan">
                      <span style="background: #fef08a; padding: 0 4px; border-radius: 3px; font-weight: 700; font-size: 11px; color: #0f172a; line-height: 1.35;">ab</span>
                    </button>
                    <input type="color" id="picker-highlight-color" value="#fef08a" class="ribbon-color-picker-input">
                  </div>

                  <div class="ribbon-btn-color-wrap" title="Warna Huruf (Font Color)">
                    <button class="ribbon-btn-icon" id="btn-color-visual" type="button" aria-label="Warna Teks">
                      <span style="border-bottom: 2.5px solid #dc2626; font-weight: 700; font-size: 12px; color: #0f172a; line-height: 1.05; padding: 0 2px;">A</span>
                    </button>
                    <input type="color" id="picker-font-color" value="#dc2626" class="ribbon-color-picker-input">
                  </div>
                </div>
              </div>
              <span class="ribbon-label">Font</span>
            </div>

            <!-- Paragraf -->
            <div class="ribbon-group">
              <div class="ribbon-rows-wrapper">
                <div class="ribbon-row">
                  <button class="ribbon-btn-icon" id="cmd-bullet-list" type="button" title="Daftar Poin (Bullets)" aria-label="Bullet List">${ICON_LIST_BULLET}</button>
                  <button class="ribbon-btn-icon" id="cmd-numbered-list" type="button" title="Daftar Bernomor (Numbering)" aria-label="Numbered List">${ICON_LIST_NUMBER}</button>
                  <button class="ribbon-btn-icon" id="cmd-outdent" type="button" title="Kurangi Inden (Geser Kiri)" aria-label="Decrease Indent">${ICON_OUTDENT}</button>
                  <button class="ribbon-btn-icon" id="cmd-indent" type="button" title="Tambah Inden (Geser Kanan)" aria-label="Increase Indent">${ICON_INDENT}</button>
                  <select id="ribbon-line-spacing" class="ribbon-select" title="Jarak Spasi Baris" aria-label="Spasi Baris" style="width: 54px;">
                    <option value="1.0" ${lineSpacing === '1.0' ? 'selected' : ''}>1,0</option>
                    <option value="1.15" ${lineSpacing === '1.15' ? 'selected' : ''}>1,15</option>
                    <option value="1.5" ${lineSpacing === '1.5' ? 'selected' : ''}>1,5</option>
                    <option value="2.0" ${lineSpacing === '2.0' ? 'selected' : ''}>2,0</option>
                  </select>
                </div>

                <div class="ribbon-row">
                  <button class="ribbon-btn-icon ribbon-align-btn" id="cmd-align-left" type="button" title="Rata Kiri (Ctrl+L)" aria-label="Rata Kiri">${ICON_ALIGN_LEFT}</button>
                  <button class="ribbon-btn-icon ribbon-align-btn" id="cmd-align-center" type="button" title="Rata Tengah (Ctrl+E)" aria-label="Rata Tengah">${ICON_ALIGN_CENTER}</button>
                  <button class="ribbon-btn-icon ribbon-align-btn" id="cmd-align-right" type="button" title="Rata Kanan (Ctrl+R)" aria-label="Rata Kanan">${ICON_ALIGN_RIGHT}</button>
                  <button class="ribbon-btn-icon ribbon-align-btn active" id="cmd-align-justify" type="button" title="Rata Kiri-Kanan / Justify (Ctrl+J)" aria-label="Rata Kiri-Kanan">${ICON_ALIGN_JUSTIFY}</button>
                  <span class="ribbon-divider"></span>
                  <button class="ribbon-btn-icon" id="word-btn-para-borders" type="button" title="Bingkai / Garis Tepi Paragraf" aria-label="Bingkai Paragraf">${ICON_BORDERS}</button>
                  <div class="ribbon-btn-color-wrap" title="Warna Latar Paragraf (Shading)">
                    <button class="ribbon-btn-icon" id="btn-shading-visual" type="button" title="Warna Latar Paragraf" aria-label="Shading">${ICON_SHADING}</button>
                    <input type="color" id="picker-shading-color" value="#f1f5f9" class="ribbon-color-picker-input">
                  </div>
                  <button class="ribbon-btn-icon" id="cmd-toggle-pilcrow" type="button" title="Tampilkan/Sembunyikan Tanda Paragraf" aria-label="Tanda Paragraf">${ICON_PILCROW}</button>
                </div>
              </div>
              <span class="ribbon-label">Paragraf</span>
            </div>

            <!-- Gaya (Styles Gallery) -->
            <div class="ribbon-group">
              <div class="ws-style-gallery" role="group" aria-label="Gaya Paragraf">
                <button type="button" class="ws-style-card is-active" data-word-style="p" title="Paragraf Normal">
                  <span class="ws-style-sample">AaBbCc</span>
                  <span class="ws-style-name">Normal</span>
                </button>
                <button type="button" class="ws-style-card" data-word-style="h1" title="Judul Utama">
                  <span class="ws-style-sample">AaBbCc</span>
                  <span class="ws-style-name">Judul 1</span>
                </button>
                <button type="button" class="ws-style-card" data-word-style="h2" title="Subjudul">
                  <span class="ws-style-sample">AaBbCc</span>
                  <span class="ws-style-name">Judul 2</span>
                </button>
                <button type="button" class="ws-style-card" data-word-style="h3" title="Sub-bagian">
                  <span class="ws-style-sample">AaBbCc</span>
                  <span class="ws-style-name">Subjudul</span>
                </button>
              </div>
              <span class="ribbon-label">Gaya</span>
            </div>

            <!-- Quick Insert (persis referensi) -->
            <div class="ribbon-group">
              <div class="ribbon-hybrid-row">
                <button type="button" class="ribbon-tile" data-word-proxy="#btn-ribbon-insert-grid-table" title="Sisipkan Tabel Grid Berbingkai">${ICON_TABLE}<span>Tabel</span></button>
                <button type="button" class="ribbon-tile" data-word-proxy="#btn-ribbon-insert-image" title="Sisipkan Gambar / Foto">${ICON_IMAGE}<span>Gambar</span></button>
                <button type="button" class="ribbon-tile" data-word-proxy="#word-btn-insert-callout" title="Sisipkan Kotak Catatan / Bentuk">${ICON_SHAPES}<span>Bentuk</span></button>
                <button type="button" class="ribbon-tile" data-word-proxy="#word-btn-insert-link" title="Sisipkan Tautan Hyperlink">${ICON_LINK}<span>Tautan</span></button>
                <button type="button" class="ribbon-tile" data-word-proxy="#btn-save-to-vault" title="Simpan ke Gudang Surat (Ctrl+S)">${ICON_SAVE}<span>Simpan</span></button>
              </div>
              <span class="ribbon-label">Sisipkan</span>
            </div>
          </div>

          <!-- TAB 2: SISIPKAN -->
          <div class="ws-ribbon-panel" data-word-ribbon-panel="insert">
            <div class="ribbon-group">
              <div class="ribbon-hybrid-row">
                <button id="btn-ribbon-insert-grid-table" class="ribbon-tile" type="button" data-canvas-insert="grid-table" title="Sisipkan Tabel Grid Berbingkai (No | Nama | Jabatan)">${ICON_TABLE}<span>Tabel</span></button>
                <button id="btn-ribbon-insert-table" class="ribbon-tile" type="button" data-canvas-insert="table" title="Sisipkan Tabel Rincian Tanpa Garis (Nama : ...)">${ICON_COLUMNS}<span>Rincian</span></button>
                <button id="btn-ribbon-insert-image" class="ribbon-tile" type="button" data-canvas-insert="image" title="Sisipkan Gambar / Foto / Screenshot">${ICON_IMAGE}<span>Gambar</span></button>
                <button id="word-btn-insert-callout" class="ribbon-tile" type="button" data-canvas-insert="callout" title="Sisipkan Kotak Catatan / Bentuk">${ICON_SHAPES}<span>Bentuk</span></button>
                <button id="word-btn-insert-link" class="ribbon-tile" type="button" title="Sisipkan Tautan Hyperlink">${ICON_LINK}<span>Tautan</span></button>
              </div>
              <span class="ribbon-label">Ilustrasi &amp; Tabel</span>
            </div>

            <div class="ribbon-group">
              <div class="ribbon-hybrid-row">
                <button id="btn-ribbon-add-divider" class="ribbon-tile" type="button" data-canvas-insert="divider" title="Sisipkan Garis Pembatas Horizontal">${ICON_MINUS}<span>Garis</span></button>
                <button id="btn-ribbon-add-pagebreak" class="ribbon-tile" type="button" data-canvas-insert="pagebreak" title="Sisipkan Pindah Halaman Baru (Page Break)">${ICON_PAGE_BREAK}<span>Page Break</span></button>
                <button id="word-btn-header-footer" class="ribbon-tile" type="button" title="Atur Nomor Halaman &amp; Header/Footer">${ICON_HEADER_FOOTER}<span>Header/Footer</span></button>
              </div>
              <span class="ribbon-label">Halaman</span>
            </div>

            <div class="ribbon-group">
              <div class="ribbon-hybrid-row">
                <button id="btn-open-kop-gallery" class="ribbon-tile" type="button" title="Galeri Kop Surat: Pilih template kop resmi tersimpan">
                  ${ICON_GALLERY}
                  <span>Kop (${store.getKopGallery().length})</span>
                </button>
                <button id="btn-quick-upload-kop" class="ribbon-tile" type="button" title="Unggah Berkas Gambar Kop Baru (PNG/JPG/SVG)">${ICON_UPLOAD}<span>Unggah Kop</span></button>
                <button id="btn-toggle-kop" class="ribbon-tile ${showKop ? 'active' : ''}" type="button" title="${showKop ? 'Sembunyikan Kop Surat' : 'Tampilkan Kop Surat'}">
                  ${showKop ? ICON_EYE : ICON_EYE_OFF}
                  <span>Tampil Kop</span>
                </button>
                <button id="btn-toggle-word-qr-canvas" class="ribbon-tile hidden" type="button" title="Tampilkan / Sembunyikan Barcode QR di Kanvas">${ICON_QR}<span data-qr-btn-label="1">QR Code</span></button>
                <button id="btn-open-st-sppd-pro" class="ribbon-tile" type="button" title="Buka Paket Resmi 3 Halaman Surat Tugas &amp; SPPD di Word Pro">${ICON_TARGET}<span>ST + SPPD</span></button>
              </div>
              <span class="ribbon-label">Persuratan Dinas</span>
            </div>
          </div>

          <!-- TAB 3: TATA LETAK -->
          <div class="ws-ribbon-panel" data-word-ribbon-panel="layout">
            <div class="ribbon-group">
              <div class="ribbon-rows-wrapper">
                <div class="ribbon-row">
                  <select id="ribbon-paper-size" class="ribbon-select" style="width: 112px;" title="Ukuran Kertas Baku" aria-label="Ukuran Kertas">
                    <option value="a4" ${paperSize === 'a4' ? 'selected' : ''}>A4 (21 x 29,7)</option>
                    <option value="f4" ${paperSize === 'f4' ? 'selected' : ''}>F4 / Folio</option>
                    <option value="letter" ${paperSize === 'letter' ? 'selected' : ''}>Letter</option>
                    <option value="legal" ${paperSize === 'legal' ? 'selected' : ''}>Legal</option>
                  </select>
                  <div class="ribbon-select-icon-wrap" title="Orientasi Kertas">
                    ${ICON_PORTRAIT}
                    <select id="ribbon-orientation" class="ribbon-select" style="width: 82px;" aria-label="Orientasi Kertas">
                      <option value="portrait" ${orientation === 'portrait' ? 'selected' : ''}>Potret</option>
                      <option value="landscape" ${orientation === 'landscape' ? 'selected' : ''}>Lanskap</option>
                    </select>
                  </div>
                </div>
                <div class="ribbon-row">
                  <div class="dropdown">
                    <button id="btn-margin-menu" class="ribbon-btn-compact" type="button" title="Atur batas margin kertas">
                      ${ICON_RULER} <span>Margin</span>
                    </button>
                    <div id="margin-dropdown-menu" class="dropdown-menu hidden" style="width: 290px; padding: 12px;">
                      <strong style="font-size: 12px; color: var(--dark);">Pengaturan Margin Dokumen:</strong>
                      <div style="display: flex; flex-direction: column; gap: 4px; margin: 8px 0;">
                        <button type="button" class="btn btn-sm btn-secondary btn-preset-margin" data-top="2.0" data-bottom="2.0" data-left="2.5" data-right="2.0">Standar Dinas (Kiri 2.5, Atas/Kanan/Bawah 2.0)</button>
                        <button type="button" class="btn btn-sm btn-secondary btn-preset-margin" data-top="2.54" data-bottom="2.54" data-left="2.54" data-right="2.54">Normal Word (2.54 cm di semua sisi)</button>
                        <button type="button" class="btn btn-sm btn-secondary btn-preset-margin" data-top="1.27" data-bottom="1.27" data-left="1.27" data-right="1.27">Sempit / Padat (1.27 cm)</button>
                      </div>
                      <div class="form-row" style="margin-top: 4px;">
                        <div class="col"><label style="font-size:10.5px;">Kiri (cm):</label><input type="number" step="0.1" id="input-m-left" class="form-control" value="${customMargins.left}"></div>
                        <div class="col"><label style="font-size:10.5px;">Kanan (cm):</label><input type="number" step="0.1" id="input-m-right" class="form-control" value="${customMargins.right}"></div>
                      </div>
                      <div class="form-row" style="margin-top: 4px;">
                        <div class="col"><label style="font-size:10.5px;">Atas (cm):</label><input type="number" step="0.1" id="input-m-top" class="form-control" value="${customMargins.top}"></div>
                        <div class="col"><label style="font-size:10.5px;">Bawah (cm):</label><input type="number" step="0.1" id="input-m-bottom" class="form-control" value="${customMargins.bottom}"></div>
                      </div>
                      <button type="button" id="btn-apply-custom-margin" class="btn btn-sm btn-primary" style="margin-top: 8px; width: 100%;">Terapkan Margin</button>
                    </div>
                  </div>
                  <button id="btn-open-doc-settings" class="ribbon-btn-compact" type="button" title="Buka Pengaturan Lengkap Dokumen">
                    ${ICON_SETTINGS} <span>Page Setup</span>
                  </button>
                </div>
              </div>
              <span class="ribbon-label">Penataan Halaman</span>
            </div>

            <div class="ribbon-group">
              <div class="ribbon-rows-wrapper">
                <div class="ribbon-row">
                  <span style="display:inline-flex;align-items:center;gap:4px;font-size:11.5px;color:#475569;">${ICON_PALETTE} Latar Pratinjau:</span>
                  <select class="ribbon-select" id="word-page-bg-select" title="Warna latar pratinjau layar (hasil cetak tetap putih bersih)">
                    <option value="#FFFFFF">Putih Bersih</option>
                    <option value="#FFFDF7">Krem Nyaman Baca</option>
                    <option value="#F8FAFC">Abu Sangat Lembut</option>
                  </select>
                </div>
              </div>
              <span class="ribbon-label">Latar Halaman</span>
            </div>
          </div>

          <!-- TAB 4: DOKUMEN -->
          <div class="ws-ribbon-panel" data-word-ribbon-panel="document">
            <div class="ribbon-group">
              <div class="ribbon-hybrid-row">
                <button id="btn-save-to-vault" class="ribbon-tile is-primary-tile" type="button" title="Simpan perubahan ke dokumen aktif di Gudang Surat (Ctrl+S)">${ICON_SAVE}<span>Simpan</span></button>
                <button id="btn-save-as-vault" class="ribbon-tile" type="button" title="Save As / Duplikat sebagai dokumen baru di Gudang Surat (Ctrl+Shift+S)">${ICON_COPY_DOC}<span>Save As</span></button>
                <div class="ribbon-rows-wrapper">
                  <div class="ribbon-row">
                    <button id="cmd-undo" class="ribbon-btn-icon-sq" type="button" title="Urungkan Perubahan (Ctrl+Z)" aria-label="Urungkan">${ICON_UNDO}</button>
                    <button id="cmd-redo" class="ribbon-btn-icon-sq" type="button" title="Ulangi Perubahan (Ctrl+Y)" aria-label="Ulangi">${ICON_REDO}</button>
                    <button id="btn-refresh-canvas" class="ribbon-btn-icon-sq" type="button" title="Reset / Kosongkan Kertas Kerja ke Lembaran Baru" aria-label="Reset Kertas">${ICON_REFRESH}</button>
                  </div>
                </div>
              </div>
              <span class="ribbon-label">Berkas &amp; Riwayat</span>
            </div>

            <div class="ribbon-group">
              <div class="ribbon-hybrid-row">
                <button id="btn-upload-docx-word" class="ribbon-tile" type="button" title="Buka / Impor Berkas Word (.docx) dari Komputer">${ICON_DOC_UPLOAD}<span>Impor</span></button>
                <button id="word-btn-export-docx" class="ribbon-tile" type="button" title="Unduh Berkas Word (.docx)">${ICON_DOWNLOAD}<span>DOCX</span></button>
                <button id="btn-export-pdf-word" class="ribbon-tile" type="button" title="Unduh langsung dokumen menjadi berkas PDF">${ICON_PDF}<span>PDF</span></button>
                <button id="btn-preview-print-word" class="ribbon-tile" type="button" title="Pratinjau Cetak PDF Vektor 1:1 (Sebelum Print)">${ICON_EYE}<span>Pratinjau</span></button>
                <button id="btn-print-word" class="ribbon-tile" type="button" title="Cetak Dokumen (Ctrl+P)">${ICON_PRINTER}<span>Cetak</span></button>
              </div>
              <span class="ribbon-label">Impor &amp; Ekspor</span>
            </div>

            <div class="ribbon-group">
              <div class="ribbon-hybrid-row">
                <button id="btn-canvas-to-mail-merge" class="ribbon-tile" type="button" title="Gunakan dokumen ini sebagai template Mail Merge massal">${ICON_SPREADSHEET}<span>Mail Merge</span></button>
                <button id="btn-word-simdik-picker" class="ribbon-tile" type="button" title="Cari &amp; isi otomatis data live Siswa / Guru dari database SIMDIK">${ICON_GRADUATION}<span>SIMDIK</span></button>
              </div>
              <span class="ribbon-label">Integrasi</span>
            </div>
          </div>

          <input type="file" id="input-word-body-img" accept="image/*" multiple class="hidden">
          <input type="file" id="input-quick-kop-file" accept="image/png,image/jpeg,image/svg+xml" class="hidden">
          <input type="file" id="input-upload-docx-word" accept=".docx" class="hidden">
        </div>
      </div>

      <!-- Bar Kontekstual Alat Desain & Tata Letak Tabel (muncul saat kursor berada di dalam tabel) -->
      ${buildAdvancedTableContextBarHtml('wc')}

      <!-- 2. STAGE UTAMA 3-PANEL: NAVIGASI (KIRI) | DESK KANVAS (TENGAH) | AI COPILOT (KANAN) -->
      <div class="word-main-stage">
        <!-- Reopen Rail saat Navigasi Kiri Ditutup -->
        <div class="ws-nav-reopen-rail ${isNavOpen ? 'hidden' : ''} no-print" id="word-nav-reopen-rail">
          <button type="button" class="ws-icon-btn-sm" id="word-nav-reopen-btn" title="Buka Panel Navigasi Dokumen" aria-label="Buka Navigasi">
            ${ICON_PANEL_LEFT}
          </button>
        </div>

        <!-- Document Navigation Panel (Kiri, Resizable & Collapsible) -->
        <aside class="ws-nav-panel ${isNavOpen ? '' : 'hidden'} no-print" id="word-nav-panel" style="width:${panelPrefs.navWidth}px; flex-basis:${panelPrefs.navWidth}px;" aria-label="Navigasi Dokumen">
          <div class="ws-nav-header">
            <span class="ws-nav-title">${uiIcon('grid', 15)}<span>Navigasi</span></span>
            <button type="button" class="ws-icon-btn-sm" id="word-nav-close" title="Sembunyikan Panel Navigasi" aria-label="Tutup Navigasi">
              ${uiIcon('x', 14)}
            </button>
          </div>
          <div class="ws-nav-tabs" role="tablist">
            <button type="button" role="tab" aria-selected="true" class="ws-nav-tab is-active" data-word-nav-tab="pages">${ICON_DOC}<span>Halaman</span></button>
            <button type="button" role="tab" aria-selected="false" class="ws-nav-tab" data-word-nav-tab="outline">${uiIcon('list', 14)}<span>Struktur</span></button>
          </div>
          <div class="ws-nav-search-wrap">
            <div class="ws-nav-search-box">
              ${ICON_SEARCH}
              <input type="search" id="word-nav-search-input" class="ws-nav-search-input" placeholder="Cari isi dokumen..." aria-label="Cari di dokumen">
            </div>
          </div>
          <div class="ws-nav-body" id="word-nav-body"></div>
          <div class="ws-nav-footer">
            <button type="button" class="ws-nav-foot-btn" id="word-nav-add-page" title="Sisipkan Pindah Halaman Baru" aria-label="Tambah Halaman">${ICON_PLUS}</button>
            <button type="button" class="ws-nav-foot-btn" id="word-nav-add-para" title="Sisipkan Area Paragraf Baru" aria-label="Tambah Paragraf">${ICON_COPY_DOC}</button>
          </div>
        </aside>
        <div class="ws-resize-handle ${isNavOpen ? '' : 'hidden'} no-print" id="word-nav-resizer" title="Seret untuk mengubah lebar panel Navigasi"></div>

        <div class="word-main-left">

          <!-- DESK AREA DENGAN PENGGARIS HORIZONTAL/VERTIKAL & LEMBAR KERTAS SKALA NYATA -->
          <div class="word-desk" id="word-desk-container">
            <div class="ws-canvas-ruler-stage">

            <div id="wc-kepsek-revision-banner" class="smart-kepsek-rev-banner hidden no-print" style="max-width: 820px; width: 100%; margin: 0 auto 10px;"></div>
        
        ${activeDocx ? `
          <!-- BANNER DOKUMEN IMPOR PRESERVASI FORMAT -->
          <div class="imported-docx-banner no-print" id="imported-docx-banner" style="max-width: 820px; width: 100%;">
            <div style="display: flex; align-items: center; gap: 10px;">
              <span style="color: #2563eb; display: flex; align-items: center;">${ICON_DOC}</span>
              <div>
                <div style="font-weight: 700; font-size: 13px; color: #1e40af;">
                  Berkas Terbuka: <u>${escapeHtml(activeDocx.fileName || 'Dokumen Word')}</u>
                </div>
                <div style="font-size: 11px; color: #475569; margin-top: 1px;">
                  Klik <b>Konversi Format</b> untuk menyelaraskan ke tata letak resmi sistem.
                </div>
              </div>
            </div>
            
            <div style="display: flex; gap: 6px; align-items: center; flex-wrap: wrap;">
              <button type="button" id="btn-convert-to-native" class="btn btn-sm btn-primary ribbon-btn-compact" title="Konversi ke format surat resmi sistem">
                ${ICON_CONVERT} <span>Konversi Format</span>
              </button>
              <button type="button" id="btn-ai-polish-banner" class="btn btn-sm btn-secondary ribbon-btn-compact" title="Rapihkan dokumen dengan AI">
                ${ICON_WAND} <span>Rapihkan AI</span>
              </button>
              <div class="btn-group" style="display: inline-flex; border: 1px solid #DDE2E8; border-radius: 5px; overflow: hidden; background: white;">
                <button type="button" id="btn-mode-canvas" class="btn btn-sm ${!isDocxPreviewMode ? 'btn-primary' : 'btn-secondary'}" style="font-size: 11px; border: none; padding: 3px 8px; cursor: pointer;">
                  Kanvas
                </button>
                <button type="button" id="btn-mode-native" class="btn btn-sm ${isDocxPreviewMode ? 'btn-primary' : 'btn-secondary'}" style="font-size: 11px; border: none; padding: 3px 8px; cursor: pointer;">
                  Asli Word
                </button>
              </div>
              <button id="btn-save-imported-to-vault" class="btn btn-sm btn-secondary ribbon-btn-compact" title="Simpan berkas impor ini ke Gudang Surat">${ICON_SAVE} <span>Simpan</span></button>
              <button type="button" id="btn-banner-record-outgoing" class="btn btn-sm btn-primary ribbon-btn-compact" title="Catat surat impor ini ke Surat Keluar">${ICON_SEND_OUT} <span>Surat Keluar</span></button>
              <button id="btn-close-imported-docx" class="btn btn-sm btn-secondary ribbon-btn-compact" title="Kembali ke template surat sekolah">Tutup</button>
            </div>
          </div>
        ` : ''}

        <!-- BANNER KONFIRMASI PASCA-CETAK (CATAT KE SURAT KELUAR) -->
        <div id="post-print-outgoing-bar" class="no-print hidden" style="width: 100%; max-width: 794px; margin: 0 auto 10px auto; background: #F0FDF4; border: 1px solid #BBF7D0; border-radius: 6px; padding: 8px 12px; display: flex; justify-content: space-between; align-items: center; gap: 10px; box-sizing: border-box;">
          <div style="font-size: 12px; color: #166534;">
            <strong>Dokumen siap dicetak.</strong> Jika surat ini sudah final, catat ke <b>Surat Keluar</b> agar nomor tersusun &amp; arsip terkunci.
          </div>
          <div style="display: flex; gap: 6px; flex-shrink: 0;">
            <button type="button" id="btn-post-print-record" class="btn btn-sm btn-success">Simpan ke Surat Keluar</button>
            <button type="button" id="btn-close-post-print" class="btn btn-sm btn-secondary">Tutup</button>
          </div>
        </div>

        <!-- PENGGARIS HORIZONTAL CM -->
        <div class="ws-hruler-row no-print">
          <div class="word-cm-ruler-wrap">
            <div class="word-cm-ruler" id="word-cm-ruler" title="Penggaris horizontal dokumen (cm) &amp; batas margin"></div>
          </div>
        </div>

        <div class="ws-paper-with-vruler">
          <div class="ws-vruler-col no-print">
            <div class="word-cm-vruler" id="word-cm-vruler" title="Penggaris vertikal dokumen (cm)"></div>
          </div>
          <div class="ws-paper-zoom-box" id="word-paper-zoom-box">
          <div class="word-sheet-wrapper" id="word-sheet-wrapper" style="transform: scale(${zoomLevel / 100});">
          
          ${activeDocx && isDocxPreviewMode ? `
            <!-- PRATINJAU DOKUMEN ASLI MENGGUNAKAN DOCX-PREVIEW -->
            <div id="docx-native-preview-card" class="docx-native-preview-card">
              <div id="docx-preview-mount" style="min-height: 297mm;"></div>
            </div>
          ` : `
            <!-- LEMBAR KERTAS MULTI-HALAMAN SKALA NYATA WORD -->
            <div class="word-page-wrapper" data-word-page="0">
              <div class="word-page-header-bar no-print hidden">
                <span class="word-page-pill">Halaman 1 dari 1</span>
              </div>
              <div class="word-paper-sheet paper-${paperSize} ${orientation === 'landscape' ? 'landscape' : ''}" id="word-sheet" data-word-page="0"
                style="
                  --margin-top: ${customMargins.top}cm;
                  --margin-bottom: ${customMargins.bottom}cm;
                  --margin-left: ${customMargins.left}cm;
                  --margin-right: ${customMargins.right}cm;
                  --printable-h-mm: ${computePrintableDimsMm({ paperSize, orientation, margins: customMargins }).printableHeightMm}mm;
                  --doc-font: '${fontFamily}', serif;
                  font-family: '${fontFamily}', serif;
                  font-size: ${fontSize}pt;
                ">
              
              <!-- BANNER KOP SURAT BERBASIS GAMBAR RESMI AL-HAWARI -->
              <div class="sheet-kop-container ${showKop ? '' : 'hidden'}" id="sheet-kop-container">
                <img src="${kopImageUrl}" alt="Kop Surat" id="sheet-kop-image" class="sheet-kop-image" title="Klik 'Galeri Kop Surat' di atas untuk mengganti kop sekolah Anda">
              </div>

              <!-- KONTEN SURAT YANG DAPAT DIEDIT LANGSUNG SEPERTI WORD -->
              <div class="sheet-content-editable" id="sheet-body-content">
                
                ${activeDocx ? `
                  <!-- JUDUL DAN NOMOR SURAT DOKUMEN IMPOR -->
                  <div class="sheet-section-title">
                    <h2 contenteditable="true" id="editable-doc-title" class="editable-field text-center font-title imported-field" data-anchor-index="${docxTitleIdx !== -1 ? docxTitleIdx : ''}" spellcheck="false">
                      ${escapeHtml(docxTitleText)}
                    </h2>
                    <div contenteditable="true" id="editable-doc-nomor" class="editable-field text-center font-nomor imported-field" data-anchor-index="${docxNomorIdx !== -1 ? docxNomorIdx : ''}" spellcheck="false">
                      ${escapeHtml(docxNomorText)}
                    </div>
                  </div>

                  <!-- BLOK SIFAT, PERIHAL & KEPADA YTH (DAPAT DIEDIT / DIHAPUS MANUAL DI CANVAS) -->
                  <div class="sheet-meta-recipient-wrapper" id="sheet-meta-recipient-wrapper">
                    <div class="meta-hover-actions no-print" style="display: flex; gap: 4px; align-items: center;">
                      <select id="select-quick-kode-surat" class="btn-meta-quick-action" style="border-color: #cbd5e1; background: #f8fafc; color: #1e293b;" title="Ubah Kode Nomor Surat Sesuai Jenisnya (UND, TU, KEP, KET, ST, dll)">
                        <option value="">⚙ Kode Nomor Surat...</option>
                        ${Object.values(LETTER_TYPE_CODES).map(c => `<option value="${c.code}">${c.code} — ${c.label}</option>`).join('')}
                      </select>
                      <button type="button" id="btn-clear-meta-recipient" class="btn-meta-quick-action" title="Hapus Sifat, Perihal & Kepada Yth dari surat ini">✕ Hapus Sifat/Kepada</button>
                      <button type="button" id="btn-restore-meta-recipient" class="btn-meta-quick-action btn-meta-restore hidden" title="Tampilkan kembali Sifat, Perihal & Kepada Yth">+ Sifat & Kepada Yth</button>
                    </div>
                    <div contenteditable="true" id="editable-meta-recipient" class="editable-field meta-recipient-box" spellcheck="false" title="Klik untuk mengedit, atau blok teks & tekan Backspace/Delete untuk menghapus manual">${buildMetaRecipientInnerHtml(docxMetaRows, docxRecipientLines)}</div>
                  </div>

                  <!-- BLOK ISI SURAT DINAMIS (CONTEXTUAL INSERT MENU BERSIH) -->
                  <div id="sheet-dynamic-blocks" class="sheet-dynamic-blocks">
                    ${renderDynamicImportedBlocksHtml(docxBodyList, docxIdentityRows, docxClosing)}
                  </div>
                  <div class="ws-inline-insert-wrap no-print">
                    <button type="button" class="ws-inline-insert-trigger" data-toggle-inline-insert="1" title="Sisipkan elemen dokumen di area penulisan">
                      ${ICON_PLUS} <span>Sisipkan Elemen</span>
                    </button>
                    <div class="ws-inline-insert-menu hidden" data-inline-insert-menu="1">
                      <button type="button" class="btn-add-canvas-block" data-canvas-insert="para">${ICON_DOC} Area Teks</button>
                      <button type="button" class="btn-add-canvas-block" data-canvas-insert="image">${ICON_IMAGE} Gambar</button>
                      <button type="button" class="btn-add-canvas-block" data-canvas-insert="table">${ICON_COLUMNS} Tabel Rincian</button>
                      <button type="button" class="btn-add-canvas-block" data-canvas-insert="grid-table">${ICON_TABLE} Tabel Grid</button>
                      <button type="button" class="btn-add-canvas-block" data-canvas-insert="divider">${ICON_MINUS} Garis</button>
                      <button type="button" class="btn-add-canvas-block" data-canvas-insert="callout">${ICON_SHAPES} Kotak Catatan</button>
                      <button type="button" class="btn-add-canvas-block" data-canvas-insert="pagebreak">${ICON_PAGE_BREAK} Pindah Halaman</button>
                    </div>
                  </div>

                  <!-- BLOK TANDA TANGAN DI KANAN BAWAH -->
                  <div class="sheet-signature-wrapper">
                    <div class="sig-box">
                      <div contenteditable="true" id="editable-sig-date" class="editable-field text-left imported-field" data-anchor-index="${docxSig.dateIndex ?? ''}" spellcheck="false">
                        ${escapeHtml(docxSig.date || 'Garut, 14 November 2026')}
                      </div>
                      <div contenteditable="true" id="editable-sig-title" class="editable-field text-left imported-field" data-anchor-index="${docxSig.titleIndex ?? ''}" spellcheck="false">
                        ${escapeHtml(docxSig.title || 'Kepala Sekolah')},
                      </div>
                      <div class="sig-space-holder"></div>
                      <div contenteditable="true" id="editable-sig-name" class="editable-field text-left font-bold-underline imported-field" data-anchor-index="${docxSig.signerIndex ?? ''}" spellcheck="false">
                        ${escapeHtml(docxSig.signer || 'Dian Nurhadian, S.Pd.')}
                      </div>
                      <div contenteditable="true" id="editable-sig-nip" class="editable-field text-left font-nip imported-field" data-anchor-index="${docxSig.nipIndex ?? ''}" spellcheck="false">
                        ${escapeHtml(formatSignerNipLine(docxSig.nip))}
                      </div>
                    </div>
                  </div>
                ` : `
                  <!-- STANDAR TEMPLATE DOKUMEN (MULAI BERSIH/KOSONG SAAT DOKUMEN BARU) -->
                  <div class="sheet-section-title ${hasTitleBlock ? '' : 'hidden'}">
                    <h2 contenteditable="true" id="editable-doc-title" class="editable-field text-center font-title" spellcheck="false" data-placeholder="JUDUL SURAT (MISAL: SURAT UNDANGAN)">${hasTitleBlock ? escapeHtml(titleBlock.title || '') : ''}</h2>
                    <div contenteditable="true" id="editable-doc-nomor" class="editable-field text-center font-nomor" spellcheck="false" data-placeholder="Nomor: ...">${hasTitleBlock ? escapeHtml(titleBlock.nomor || '') : ''}</div>
                  </div>

                  <!-- BLOK SIFAT, PERIHAL & KEPADA YTH (DAPAT DIEDIT / DIHAPUS MANUAL DI CANVAS) -->
                  <div class="sheet-meta-recipient-wrapper ${isMetaDeleted ? 'is-empty' : ''} ${isBlankSheet ? 'hidden' : ''}" id="sheet-meta-recipient-wrapper">
                    <div class="meta-hover-actions no-print" style="display: flex; gap: 4px; align-items: center;">
                      <select id="select-quick-kode-surat" class="btn-meta-quick-action" style="border-color: #cbd5e1; background: #f8fafc; color: #1e293b;" title="Ubah Kode Nomor Surat Sesuai Jenisnya (UND, TU, KEP, KET, ST, dll)">
                        <option value="">⚙ Kode Nomor Surat...</option>
                        ${Object.values(LETTER_TYPE_CODES).map(c => `<option value="${c.code}">${c.code} — ${c.label}</option>`).join('')}
                      </select>
                      <button type="button" id="btn-clear-meta-recipient" class="btn-meta-quick-action ${isMetaDeleted ? 'hidden' : ''}" title="Hapus Sifat, Perihal & Kepada Yth dari surat ini">✕ Hapus Sifat/Kepada</button>
                      <button type="button" id="btn-restore-meta-recipient" class="btn-meta-quick-action btn-meta-restore ${isMetaDeleted ? '' : 'hidden'}" title="Tampilkan kembali Sifat, Perihal & Kepada Yth">+ Sifat & Kepada Yth</button>
                    </div>
                    <div contenteditable="true" id="editable-meta-recipient" class="editable-field meta-recipient-box" spellcheck="false" title="Klik untuk mengedit, atau blok teks & tekan Backspace/Delete untuk menghapus manual">${isMetaDeleted ? '' : (rawMetaRecipient.customHtml !== undefined ? rawMetaRecipient.customHtml : buildMetaRecipientInnerHtml(rawMetaRecipient.metaRows, rawMetaRecipient.recipientLines))}</div>
                  </div>

                  <!-- BLOK ISI SURAT DINAMIS (CONTEXTUAL INSERT MENU BERSIH) -->
                  <div id="sheet-dynamic-blocks" class="sheet-dynamic-blocks">
                    ${renderDynamicStandardBlocksHtml(doc, { includeInlineSignature: useInlineSigBlocks, schoolProfile: schoolSig })}
                  </div>
                  <div class="ws-inline-insert-wrap no-print">
                    <button type="button" class="ws-inline-insert-trigger" data-toggle-inline-insert="1" title="Sisipkan elemen dokumen di area penulisan">
                      ${ICON_PLUS} <span>Sisipkan Elemen</span>
                    </button>
                    <div class="ws-inline-insert-menu hidden" data-inline-insert-menu="1">
                      <button type="button" class="btn-add-canvas-block" data-canvas-insert="para">${ICON_DOC} Area Teks</button>
                      <button type="button" class="btn-add-canvas-block" data-canvas-insert="image">${ICON_IMAGE} Gambar</button>
                      <button type="button" class="btn-add-canvas-block" data-canvas-insert="table">${ICON_COLUMNS} Tabel Rincian</button>
                      <button type="button" class="btn-add-canvas-block" data-canvas-insert="grid-table">${ICON_TABLE} Tabel Grid</button>
                      <button type="button" class="btn-add-canvas-block" data-canvas-insert="divider">${ICON_MINUS} Garis</button>
                      <button type="button" class="btn-add-canvas-block" data-canvas-insert="callout">${ICON_SHAPES} Kotak Catatan</button>
                      <button type="button" class="btn-add-canvas-block" data-canvas-insert="pagebreak">${ICON_PAGE_BREAK} Pindah Halaman</button>
                      <button type="button" class="btn-add-canvas-block ${hasTitleBlock ? 'hidden' : ''}" data-canvas-insert="title">${ICON_HASH} Judul &amp; Nomor</button>
                      <button type="button" class="btn-add-canvas-block ${!isBlankSheet && !isMetaDeleted ? 'hidden' : ''}" data-canvas-insert="meta">${ICON_MAIL} Sifat &amp; Tujuan</button>
                      <button type="button" class="btn-add-canvas-block ${hasSigBlock ? 'hidden' : ''}" data-canvas-insert="sig">${ICON_PENCIL_NOTE} Blok TTD</button>
                    </div>
                  </div>

                  <!-- BLOK TANDA TANGAN DI KANAN BAWAH -->
                  <div class="sheet-signature-wrapper ${hasSigBlock ? '' : 'hidden'}">
                    <div class="sig-box">
                      <div contenteditable="true" id="editable-sig-date" class="editable-field text-left" spellcheck="false">${hasSigBlock ? `${escapeHtml(sigBlock.city || schoolSig.city || 'Garut')}, ${escapeHtml(sigBlock.date || '14 November 2026')}` : ''}</div>
                      <div contenteditable="true" id="editable-sig-title" class="editable-field text-left" spellcheck="false">${hasSigBlock ? `${escapeHtml(sigBlock.title || 'Kepala Sekolah')},` : ''}</div>
                      <div class="sig-space-holder"></div>
                      <div contenteditable="true" id="editable-sig-name" class="editable-field text-left font-bold-underline" spellcheck="false">${hasSigBlock ? escapeHtml(sigBlock.name || schoolSig.principalName || 'Dian Nurhadian, S.Pd.') : ''}</div>
                      <div contenteditable="true" id="editable-sig-nip" class="editable-field text-left font-nip" spellcheck="false">${hasSigBlock ? escapeHtml(formatSignerNipLine(sigBlock.nip || schoolSig.principalNip)) : ''}</div>
                    </div>
                  </div>
                `}

              </div>
              <div class="floating-qr-stage" data-qr-page="0"></div>
              <div class="word-page-number-slot no-edit ${pageNumbering?.enabled ? `is-${pageNumbering.position}` : 'hidden'}" aria-hidden="true">${pageNumbering?.enabled ? formatPageNumberLabel(pageNumbering.startAt || 1, pageNumbering.format) : ''}</div>
            </div>
            </div>
          `}
          </div>
          </div> <!-- /.ws-paper-zoom-box -->
        </div> <!-- /.ws-paper-with-vruler -->
        </div> <!-- /.ws-canvas-ruler-stage -->
        </div> <!-- /.word-desk -->

          <!-- 3. STATUS BAR COMPACT (28px) -->
          <footer class="word-status-bar no-print">
            <div class="status-left">
              <button type="button" id="word-status-pages" class="status-item" title="Klik untuk membuka/tutup Panel Navigasi">Halaman 1 dari 1</button>
              <span class="status-sep">|</span>
              <span id="status-word-count" class="status-item status-word-count">Kata: 0 | Karakter: 0</span>
              <span class="status-sep">|</span>
              <span class="status-item">${ICON_GLOBE} <span>Bahasa: Indonesia</span></span>
              <span class="status-sep">|</span>
              <button type="button" id="word-btn-spellcheck" class="status-item status-spell-ok" title="Klik untuk aktifkan/matikan pemeriksa ejaan">
                ${uiIcon('checkCircle', 13)} <span id="word-spellcheck-label">Pemeriksa Ejaan: Aktif</span>
              </button>
              <span class="status-sep">|</span>
              <span id="word-status-vault-badge" class="status-item status-vault-pill">Draf Baru</span>
              <span class="status-sep">|</span>
              <button type="button" id="word-btn-autorecover" class="status-item status-paste-pill" title="Buka AutoRecover &amp; Riwayat Versi IndexedDB (otomatis tiap 30 detik)">AutoRecover</button>
              <span class="status-sep">|</span>
              <button type="button" id="word-btn-prosemirror" class="status-item status-paste-pill" title="Buka Editor Terpadu ProseMirror / Tiptap v3 (Undo 150 langkah)">ProseMirror</button>
            </div>

            <div class="status-right">
              <div class="ws-view-modes" role="group" aria-label="Mode Tampilan">
                <button type="button" class="ws-status-icon-btn is-active" id="word-view-print" title="Tata Letak Cetak 1 Halaman" aria-label="Tata Letak Cetak">${ICON_DOC}</button>
                <button type="button" class="ws-status-icon-btn" id="word-btn-two-page-view" title="Tampilan 2 Halaman Berdampingan (Side-by-Side)" aria-label="2 Halaman Berdampingan">${ICON_COLUMNS}</button>
                <button type="button" class="ws-status-icon-btn" id="word-btn-focus-mode" title="Mode Fokus" aria-label="Mode Fokus">${ICON_FOCUS}</button>
                <button type="button" class="ws-status-icon-btn" id="btn-zoom-fit" title="Sesuaikan Lebar Layar (Fit to Width)" aria-label="Fit to Width">${ICON_FIT_WIDTH}</button>
                <button type="button" class="ws-status-icon-btn" id="word-zoom-fit-page" title="Sesuaikan Satu Halaman Penuh (Fit to Page)" aria-label="Fit to Page">${ICON_FIT_PAGE}</button>
              </div>
              <div class="zoom-slider-wrap">
                <button type="button" class="zoom-btn" id="btn-zoom-out" title="Perkecil Kanvas" aria-label="Perkecil">&minus;</button>
                <input type="range" id="input-zoom-slider" min="50" max="150" step="5" value="${zoomLevel}" title="Geser skala zoom kanvas" aria-label="Zoom">
                <button type="button" class="zoom-btn" id="btn-zoom-in" title="Perbesar Kanvas" aria-label="Perbesar">+</button>
                <button type="button" id="label-zoom-val" class="status-zoom-pill" title="Klik untuk reset 100%">${zoomLevel}%</button>
              </div>
              <button type="button" id="word-btn-fullscreen" class="ws-status-icon-btn" title="Mode Layar Penuh (F11)" aria-label="Layar Penuh">
                ${ICON_MAXIMIZE}
              </button>
            </div>
          </footer>
          <div id="word-pinch-zoom-hud" class="smart-pinch-zoom-hud hidden" aria-live="polite">100%</div>
        </div> <!-- /.word-main-left -->

      <!-- 4. MODAL GUDANG KOP SURAT (KOP GALLERY) -->
      <div id="modal-kop-gallery" class="modal-overlay hidden" style="position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.55); z-index: 10000; display: flex; align-items: center; justify-content: center;">
        <div class="card" style="width: 100%; max-width: 780px; max-height: 85vh; background: white; border-radius: 8px; padding: 20px; box-shadow: 0 14px 40px rgba(0,0,0,0.3); display: flex; flex-direction: column;">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; border-bottom: 1px solid var(--border); padding-bottom: 10px;">
            <div>
              <h3 style="font-size: 17px; font-weight: 700; color: var(--dark); display: flex; align-items: center; gap: 8px;">
                ${ICON_GALLERY} <span>Gudang Kop Surat Sekolah</span>
              </h3>
              <p style="font-size: 12px; color: var(--text-muted); margin-top: 2px;">
                Pilih kop surat yang sudah tersimpan untuk langsung diterapkan ke lembar kerja tanpa perlu mengunggah ulang.
              </p>
            </div>
            <button id="btn-close-kop-modal" class="btn-icon" style="font-size: 24px;">&times;</button>
          </div>

          <!-- KONTEN GALERI KOP -->
          <div id="kop-gallery-cards-container" style="flex: 1; overflow-y: auto; padding-right: 6px; display: flex; flex-direction: column; gap: 14px; margin-bottom: 14px;">
            <!-- Rendered by JS -->
          </div>

          <!-- FORM UNGGAH KOP BARU KE GALERI -->
          <div style="border-top: 1px solid var(--border); padding-top: 12px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px;">
            <div style="display: flex; align-items: center; gap: 8px;">
              <input type="file" id="input-modal-upload-kop" accept="image/png,image/jpeg,image/svg+xml" class="hidden">
              <button id="btn-trigger-upload-modal" class="btn btn-sm btn-primary">
                ${ICON_PLUS} <span>Unggah Kop Baru ke Galeri</span>
              </button>
            </div>
            <button id="btn-close-kop-modal-footer" class="btn btn-sm btn-secondary">Tutup Galeri</button>
          </div>
        </div>
      </div>

      <!-- 4B. MODAL PENGATURAN LENGKAP DOKUMEN & HALAMAN -->
      <div id="modal-doc-settings" class="modal-overlay hidden" style="position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.55); z-index: 10000; display: flex; align-items: center; justify-content: center;">
        <div class="card" style="width: 100%; max-width: 620px; max-height: 90vh; background: white; border-radius: 8px; padding: 22px; box-shadow: 0 16px 45px rgba(0,0,0,0.35); display: flex; flex-direction: column; overflow-y: auto;">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 14px; border-bottom: 1px solid var(--border); padding-bottom: 10px;">
            <div>
              <h3 style="font-size: 17px; font-weight: 700; color: var(--dark); display: flex; align-items: center; gap: 8px;">
                ${ICON_SETTINGS} <span>Pengaturan Format &amp; Tata Letak Dokumen</span>
              </h3>
              <p style="font-size: 12px; color: var(--text-muted); margin-top: 2px;">
                Sesuaikan ukuran kertas, batas margin, tipografi, dan kop surat sesuai standar sekolah.
              </p>
            </div>
            <button id="btn-close-settings-modal" class="btn-icon" style="font-size: 24px;">&times;</button>
          </div>

          <!-- PENGATURAN KERTAS & ORIENTASI -->
          <div class="form-group" style="margin-bottom: 16px;">
            <label style="font-weight: 700; color: #1e293b; font-size: 13px;">1. Ukuran Kertas & Orientasi:</label>
            <div class="form-row" style="margin-top: 6px;">
              <div class="col">
                <label style="font-size: 11px;">Ukuran Kertas:</label>
                <select id="modal-set-paper-size" class="form-control">
                  <option value="a4" ${paperSize === 'a4' ? 'selected' : ''}>A4 (21.0 x 29.7 cm) - Standar Dinas</option>
                  <option value="f4" ${paperSize === 'f4' ? 'selected' : ''}>F4 / Folio (21.5 x 33.0 cm) - Ijazah/Dinas Jabar</option>
                  <option value="letter" ${paperSize === 'letter' ? 'selected' : ''}>Letter / Kuarto (21.59 x 27.94 cm)</option>
                  <option value="legal" ${paperSize === 'legal' ? 'selected' : ''}>Legal (21.59 x 35.56 cm)</option>
                </select>
              </div>
              <div class="col">
                <label style="font-size: 11px;">Orientasi:</label>
                <select id="modal-set-orientation" class="form-control">
                  <option value="portrait" ${orientation === 'portrait' ? 'selected' : ''}>Potret (Vertikal)</option>
                  <option value="landscape" ${orientation === 'landscape' ? 'selected' : ''}>Lanskap (Horizontal)</option>
                </select>
              </div>
            </div>
          </div>

          <!-- PENGATURAN MARGIN -->
          <div class="form-group" style="margin-bottom: 16px;">
            <div style="display: flex; justify-content: space-between; align-items: center;">
              <label style="font-weight: 700; color: #1e293b; font-size: 13px;">2. Batas Margin Kertas (cm):</label>
              <div style="display: flex; gap: 4px;">
                <button type="button" class="btn btn-sm btn-secondary btn-modal-preset-margin" data-top="2.0" data-bottom="2.0" data-left="2.5" data-right="2.0" style="font-size: 10.5px; padding: 2px 6px;">Standar Dinas</button>
                <button type="button" class="btn btn-sm btn-secondary btn-modal-preset-margin" data-top="2.54" data-bottom="2.54" data-left="2.54" data-right="2.54" style="font-size: 10.5px; padding: 2px 6px;">Normal Word</button>
                <button type="button" class="btn btn-sm btn-secondary btn-modal-preset-margin" data-top="1.27" data-bottom="1.27" data-left="1.27" data-right="1.27" style="font-size: 10.5px; padding: 2px 6px;">Sempit</button>
              </div>
            </div>
            <div class="form-row" style="margin-top: 8px;">
              <div class="col"><label style="font-size:11px;">Kiri (Left):</label><input type="number" step="0.1" id="modal-set-m-left" class="form-control" value="${customMargins.left}"></div>
              <div class="col"><label style="font-size:11px;">Kanan (Right):</label><input type="number" step="0.1" id="modal-set-m-right" class="form-control" value="${customMargins.right}"></div>
              <div class="col"><label style="font-size:11px;">Atas (Top):</label><input type="number" step="0.1" id="modal-set-m-top" class="form-control" value="${customMargins.top}"></div>
              <div class="col"><label style="font-size:11px;">Bawah (Bottom):</label><input type="number" step="0.1" id="modal-set-m-bottom" class="form-control" value="${customMargins.bottom}"></div>
            </div>
          </div>

          <!-- PENGATURAN TIPOGRAFI & SPASI -->
          <div class="form-group" style="margin-bottom: 16px;">
            <label style="font-weight: 700; color: #1e293b; font-size: 13px;">3. Tipografi & Jarak Spasi Baris / Paragraf:</label>
            <div class="form-row" style="margin-top: 6px;">
              <div class="col">
                <label style="font-size: 11px;">Jenis Font Utama:</label>
                <select id="modal-set-font-family" class="form-control">
                  ${SUPPORTED_FONT_FAMILIES.map(f =>
                    `<option value="${f}" ${fontFamily === f ? 'selected' : ''}>${f}${f === 'Times New Roman' ? ' (Baku)' : ''}</option>`
                  ).join('')}
                </select>
              </div>
              <div class="col">
                <label style="font-size: 11px;">Ukuran Font:</label>
                <select id="modal-set-font-size" class="form-control">
                  ${['9', '10', '11', '12', '13', '14', '16', '18'].map(sz =>
                    `<option value="${sz}" ${String(fontSize) === sz ? 'selected' : ''}>${sz} pt${sz === '12' ? ' (Standar Dinas)' : ''}</option>`
                  ).join('')}
                </select>
              </div>
              <div class="col">
                <label style="font-size: 11px;">Spasi Baris:</label>
                <select id="modal-set-line-spacing" class="form-control">
                  <option value="1.0" ${lineSpacing === '1.0' ? 'selected' : ''}>1.0 (Tunggal)</option>
                  <option value="1.15" ${lineSpacing === '1.15' ? 'selected' : ''}>1.15 (Standar Dinas)</option>
                  <option value="1.5" ${lineSpacing === '1.5' ? 'selected' : ''}>1.5 (Satu Setengah)</option>
                  <option value="2.0" ${lineSpacing === '2.0' ? 'selected' : ''}>2.0 (Ganda)</option>
                </select>
              </div>
              <div class="col">
                <label style="font-size: 11px;">Jarak Paragraf:</label>
                <select id="modal-set-para-spacing" class="form-control">
                  ${['0', '3', '6', '8', '12'].map(pt =>
                    `<option value="${pt}" ${String(opts.paragraphSpacing ?? '6') === pt ? 'selected' : ''}>${pt} pt${pt === '6' ? ' (Standar)' : ''}</option>`
                  ).join('')}
                </select>
              </div>
            </div>
          </div>

          <!-- NOMOR HALAMAN WORD -->
          <div class="form-group" style="margin-bottom: 16px;">
            <label style="font-weight: 700; color: #1e293b; font-size: 13px;">4. Penomoran Halaman (Page Numbering):</label>
            <div style="margin-top: 6px; padding: 10px; background: #f8fafc; border: 1px solid var(--border); border-radius: 6px;">
              <label style="display: flex; align-items: center; gap: 8px; font-size: 12.5px; font-weight: 600; cursor: pointer; margin-bottom: 8px;">
                <input type="checkbox" id="modal-set-pn-enabled" ${pageNumbering?.enabled ? 'checked' : ''} style="width: 17px; height: 17px; cursor: pointer;">
                <span>Tampilkan Nomor Halaman pada Dokumen &amp; Ekspor .docx</span>
              </label>
              <div class="form-row">
                <div class="col">
                  <label style="font-size: 11px;">Posisi Nomor:</label>
                  <select id="modal-set-pn-pos" class="form-control">
                    <option value="bottom-center" ${pageNumbering?.position === 'bottom-center' ? 'selected' : ''}>Bawah Tengah</option>
                    <option value="bottom-right" ${pageNumbering?.position === 'bottom-right' ? 'selected' : ''}>Bawah Kanan</option>
                    <option value="top-right" ${pageNumbering?.position === 'top-right' ? 'selected' : ''}>Atas Kanan</option>
                  </select>
                </div>
                <div class="col">
                  <label style="font-size: 11px;">Format Angka:</label>
                  <select id="modal-set-pn-fmt" class="form-control">
                    <option value="decimal" ${pageNumbering?.format === 'decimal' ? 'selected' : ''}>1, 2, 3 (Angka)</option>
                    <option value="lowerRoman" ${pageNumbering?.format === 'lowerRoman' ? 'selected' : ''}>i, ii, iii (Romawi Kecil)</option>
                    <option value="upperRoman" ${pageNumbering?.format === 'upperRoman' ? 'selected' : ''}>I, II, III (Romawi Besar)</option>
                  </select>
                </div>
                <div class="col">
                  <label style="font-size: 11px;">Mulai Dari:</label>
                  <input type="number" min="1" max="999" id="modal-set-pn-start" class="form-control" value="${pageNumbering?.startAt || 1}">
                </div>
              </div>
            </div>
          </div>

          <!-- HEADER, FOOTER & WATERMARK WORD -->
          <div class="form-group" style="margin-bottom: 16px;">
            <label style="font-weight: 700; color: #1e293b; font-size: 13px;">5. Header, Footer Teks Kustom &amp; Watermark:</label>
            ${(() => {
              const hf = normalizeHeaderFooter(opts.headerFooter || HEADER_FOOTER_DEFAULT);
              const wm = normalizeWatermark(opts.watermark || WATERMARK_DEFAULT);
              return `
                <div style="margin-top: 6px; padding: 10px; background: #f8fafc; border: 1px solid var(--border); border-radius: 6px; display: grid; gap: 8px;">
                  <div class="form-row">
                    <div class="col" style="flex: 2;">
                      <label style="font-size: 11px;">Teks Header Atas:</label>
                      <input type="text" id="modal-set-hf-header-text" class="form-control" placeholder="Mis. Berkas Resmi SMK IT Al-Hawari" value="${escapeHtml(hf.headerText)}">
                    </div>
                    <div class="col">
                      <label style="font-size: 11px;">Rata Header:</label>
                      <select id="modal-set-hf-header-align" class="form-control">
                        <option value="left" ${hf.headerAlign === 'left' ? 'selected' : ''}>Kiri</option>
                        <option value="center" ${hf.headerAlign === 'center' ? 'selected' : ''}>Tengah</option>
                        <option value="right" ${hf.headerAlign === 'right' ? 'selected' : ''}>Kanan</option>
                      </select>
                    </div>
                  </div>
                  <div class="form-row">
                    <div class="col" style="flex: 2;">
                      <label style="font-size: 11px;">Teks Footer Bawah:</label>
                      <input type="text" id="modal-set-hf-footer-text" class="form-control" placeholder="Mis. Arsip Tata Usaha" value="${escapeHtml(hf.footerText)}">
                    </div>
                    <div class="col">
                      <label style="font-size: 11px;">Rata Footer:</label>
                      <select id="modal-set-hf-footer-align" class="form-control">
                        <option value="left" ${hf.footerAlign === 'left' ? 'selected' : ''}>Kiri</option>
                        <option value="center" ${hf.footerAlign === 'center' ? 'selected' : ''}>Tengah</option>
                        <option value="right" ${hf.footerAlign === 'right' ? 'selected' : ''}>Kanan</option>
                      </select>
                    </div>
                  </div>
                  <label style="display: flex; align-items: center; gap: 8px; font-size: 12px; cursor: pointer;">
                    <input type="checkbox" id="modal-set-hf-first-page" ${hf.showOnFirstPage ? 'checked' : ''} style="width: 15px; height: 15px;">
                    <span>Tampilkan Header/Footer pada Halaman 1</span>
                  </label>
                  <hr style="border:none;border-top:1px solid #e2e8f0;margin:2px 0;">
                  <label style="display: flex; align-items: center; gap: 8px; font-size: 12.5px; font-weight: 600; cursor: pointer;">
                    <input type="checkbox" id="modal-set-wm-enabled" ${wm.enabled ? 'checked' : ''} style="width: 16px; height: 16px;">
                    <span>Tampilkan Watermark Diagonal Dokumen</span>
                  </label>
                  <div class="form-row">
                    <div class="col" style="flex: 2;">
                      <label style="font-size: 11px;">Teks Watermark:</label>
                      <input type="text" id="modal-set-wm-text" class="form-control" value="${escapeHtml(wm.text || 'DRAFT')}">
                    </div>
                    <div class="col">
                      <label style="font-size: 11px;">Warna:</label>
                      <input type="color" id="modal-set-wm-color" class="form-control" value="${wm.color || '#94A3B8'}" style="padding:2px;height:34px;">
                    </div>
                    <div class="col">
                      <label style="font-size: 11px;">Opasitas:</label>
                      <select id="modal-set-wm-opacity" class="form-control">
                        <option value="0.1" ${Math.abs((wm.opacity || 0.16) - 0.1) < 0.03 ? 'selected' : ''}>10%</option>
                        <option value="0.16" ${Math.abs((wm.opacity || 0.16) - 0.16) < 0.03 ? 'selected' : ''}>16%</option>
                        <option value="0.25" ${Math.abs((wm.opacity || 0.16) - 0.25) < 0.03 ? 'selected' : ''}>25%</option>
                      </select>
                    </div>
                  </div>
                </div>
              `;
            })()}
          </div>

          <!-- KOP SURAT -->
          <div class="form-group" style="margin-bottom: 20px;">
            <label style="font-weight: 700; color: #1e293b; font-size: 13px;">6. Kop Surat Sekolah:</label>
            <div style="display: flex; align-items: center; justify-content: space-between; margin-top: 6px; padding: 10px; background: #f8fafc; border: 1px solid var(--border); border-radius: 6px;">
              <div>
                <strong style="font-size: 12.5px; color: var(--dark);">Tampilkan Kop Surat pada Dokumen</strong>
                <p style="font-size: 11px; color: var(--text-muted); margin: 2px 0 0 0;">Jika dimatikan, halaman akan dikosongkan bagian atasnya (misal untuk kertas berkop fisik).</p>
              </div>
              <input type="checkbox" id="modal-set-show-kop" ${showKop ? 'checked' : ''} style="width: 20px; height: 20px; cursor: pointer;">
            </div>
          </div>

          <!-- TOMBOL AKSI -->
          <div style="display: flex; justify-content: flex-end; gap: 8px; border-top: 1px solid var(--border); padding-top: 14px;">
            <button type="button" id="btn-cancel-doc-settings" class="btn btn-secondary">Batal</button>
            <button type="button" id="btn-save-doc-settings" class="btn btn-primary" style="font-weight: 600;">${ICON_SAVE} <span>Simpan &amp; Terapkan Pengaturan</span></button>
          </div>
        </div>
      </div>

      <!-- 5. RESIZE HANDLE & PANEL AI COPILOT KANAN -->
      <div class="ws-resize-handle ${isCopilotOpen ? '' : 'hidden'} no-print" id="word-copilot-resizer" title="Seret untuk mengubah lebar panel AI Copilot"></div>
      <aside class="copilot-drawer ${isCopilotOpen ? '' : 'hidden'} no-print" id="copilot-drawer" style="width:${panelPrefs.copilotWidth}px; flex-basis:${panelPrefs.copilotWidth}px;"></aside>
      </div> <!-- /.word-main-stage -->

      <!-- 6. MODAL KONFIRMASI CATAT SURAT KELUAR (ARSIP TETAP TERKUNCI & NOMOR BERURUTAN) -->
      <div id="modal-record-outgoing" class="modal-overlay authorize-overlay-root hidden">
        <div class="modal-card authorize-modal-wide" role="dialog" aria-modal="true" aria-labelledby="word-auth-modal-title">
          <div class="modal-header">
            <div class="authorize-modal-header-meta">
              <h3 id="word-auth-modal-title">Pengesahan surat keluar</h3>
              <span id="out-modal-status-badge" class="auth-status-indicator is-draft">Draf</span>
            </div>
            <div class="authorize-modal-header-right">
              <span id="word-auth-header-qrid" class="auth-header-qrid hidden" title="ID verifikasi QR"></span>
              <button type="button" id="btn-close-outgoing-modal" class="auth-close-btn" aria-label="Tutup"><svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg></button>
            </div>
          </div>
          <div class="modal-body">
            <div class="authorize-two-col">
              <div class="authorize-panel-meta">
                <div id="word-out-scan-bar-slot">
                  ${buildMetaAutoScanBarHtml()}
                </div>
                <div class="auth-kv-list">
                  <div class="auth-kv-row">
                    <label class="auth-kv-label" for="input-out-nomor">Nomor</label>
                    <div class="auth-kv-val">
                      <span id="out-seq-badge" class="sr-only">#001</span>
                      <input type="text" id="input-out-nomor" class="auth-inline-input is-mono" autocomplete="off">
                    </div>
                  </div>
                  <div class="auth-kv-row">
                    <label class="auth-kv-label" for="select-out-type-code">Jenis</label>
                    <div class="auth-kv-val">
                      <select id="select-out-type-code" class="auth-inline-select">
                        ${Object.values(LETTER_TYPE_CODES).map(c => `<option value="${c.code}">${c.code}, ${c.label.replace(/\s*\([^)]+\)$/, '')}</option>`).join('')}
                      </select>
                    </div>
                  </div>
                  <div class="auth-kv-row">
                    <label class="auth-kv-label" for="input-out-title">Judul</label>
                    <div class="auth-kv-val">
                      <input type="text" id="input-out-title" class="auth-inline-input" placeholder="Judul surat" autocomplete="off">
                    </div>
                  </div>
                  <div class="auth-kv-row">
                    <label class="auth-kv-label" for="input-out-recipient">Penerima</label>
                    <div class="auth-kv-val">
                      <input type="text" id="input-out-recipient" class="auth-inline-input" placeholder="Nama penerima atau instansi" autocomplete="off">
                    </div>
                  </div>
                  <div class="auth-kv-row">
                    <label class="auth-kv-label" for="input-out-date">Tanggal</label>
                    <div class="auth-kv-val">
                      <input type="text" id="input-out-date" class="auth-inline-input" placeholder="Tanggal surat" autocomplete="off">
                    </div>
                  </div>
                  <div class="auth-kv-row">
                    <label class="auth-kv-label" for="input-out-perihal">Perihal</label>
                    <div class="auth-kv-val">
                      <input type="text" id="input-out-perihal" class="auth-inline-input" placeholder="Perihal surat" autocomplete="off">
                    </div>
                  </div>
                </div>
                <div id="word-placeholder-warn" class="auth-warn-box hidden" role="alert">
                  <div class="auth-warn-copy">
                    <strong id="word-placeholder-heading"></strong>
                    <span id="word-placeholder-list"></span>
                  </div>
                  <button type="button" class="auth-btn-secondary auth-warn-action" id="word-btn-fill-placeholder">Isi data siswa</button>
                </div>
                <div id="word-auth-error-box" class="auth-error-box hidden" role="alert"></div>
                <div id="word-out-tip-note" class="hidden"></div>
              </div>
              <div class="authorize-panel-security">
                <div id="word-outgoing-signer-slot">
                  ${buildSignerRoleSelectorHtml({
                    radioName: 'out-signer-role',
                    checkboxId: 'chk-out-authorize-sah',
                    archiveRadioName: 'out-archive-format',
                    downloadPdfCheckboxId: 'chk-out-dl-pdf',
                    qrSizeRadioName: 'out-qr-size',
                    defaultQrSizePx: doc?.qrPlacement?.sizePx || null,
                    defaultRole: doc?.verification?.signerRole || 'kepala_sekolah',
                    showInlineToggle: false,
                    existingVerification: doc?.verification || null,
                    school: effectiveDocSchool
                  })}
                </div>
                <div class="auth-right-actions">
                  <button type="button" id="btn-record-qr-only" class="auth-btn-qr">Terbitkan QR</button>
                  <button type="button" id="btn-record-save-only" class="auth-link-quiet">Simpan tanpa QR (TTD manual)</button>
                </div>
              </div>
            </div>
          </div>
          <div class="modal-footer">
            <div class="auth-footer-main" id="word-auth-footer-main">
              <button type="button" id="btn-cancel-record-outgoing" class="auth-btn-cancel">Batal</button>
              <div class="authorize-footer-actions">
                <span class="auth-lock-reason hidden" id="word-lock-reason">Lengkapi data siswa untuk mengunci</span>
                <button type="button" id="btn-record-save-vault" class="auth-btn-secondary">Simpan ke Gudang Surat</button>
                <button type="button" id="btn-confirm-record-outgoing" class="auth-btn-primary">Kunci dan simpan ke Surat Keluar</button>
              </div>
            </div>
            <div class="auth-footer-confirm hidden" id="word-auth-footer-confirm" role="alertdialog" aria-label="Konfirmasi penguncian permanen">
              <div class="auth-confirm-copy">
                <strong>Kunci surat ini secara permanen?</strong>
                <span>Setelah masuk Surat Keluar, nomor dan berkas terkunci permanen.</span>
              </div>
              <div class="authorize-footer-actions">
                <button type="button" class="auth-btn-secondary" id="word-confirm-back">Kembali</button>
                <button type="button" class="auth-btn-primary" id="word-confirm-lock">Ya, kunci permanen</button>
              </div>
            </div>
          </div>
        </div>
      </div>

      <!-- 7. MODAL KONFIRMASI REFRESH / BUAT LEMBAR BARU (CTRL+N) -->
      <div id="modal-refresh-canvas" class="modal-overlay win-save-overlay hidden">
        <div class="win-save-dialog" role="dialog" aria-modal="true" aria-labelledby="word-win-save-msg">
          <div class="win-save-head">
            <div class="win-save-brand">
              <svg width="16" height="16" viewBox="0 0 24 24" fill="none" aria-hidden="true"><rect x="2" y="3" width="20" height="18" rx="2.5" fill="#1B4DB8"/><path d="M6.2 8.2h2l1.2 5.4 1.4-5.4h1.6l1.4 5.4 1.2-5.4h2l-2.1 7.8h-1.8l-1.5-5.3-1.5 5.3H8.3L6.2 8.2z" fill="#FFFFFF"/></svg>
              <span>AI DocBuilder</span>
            </div>
            <button type="button" id="btn-close-refresh-modal" class="win-save-close" aria-label="Tutup"><svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg></button>
          </div>
          <div class="win-save-body">
            <p id="word-win-save-msg" class="win-save-msg">Apakah Anda ingin menyimpan perubahan pada Dokumen Baru.docx sebelum membuat lembar baru?</p>
          </div>
          <div class="win-save-footer">
            <button type="button" id="btn-refresh-save-vault" class="win-save-btn is-default">Simpan ke Gudang Surat</button>
            <button type="button" id="btn-refresh-save-outgoing" class="win-save-btn">Simpan ke Surat Keluar</button>
            <button type="button" id="btn-refresh-discard" class="win-save-btn">Jangan Simpan</button>
            <button type="button" id="btn-cancel-refresh-modal" class="win-save-btn">Batal</button>
          </div>
        </div>
      </div>

      <div id="word-save-modal-root"></div>
    </div>
  `;

  // 1. Bind Ribbon Controls (Formatting & Page)
  bindRibbonControls(container);

  // 2. Bind Zoom Controls (Dedicated Canvas Zoom)
  bindZoomControls(container);

  // 3. Bind Kop Gallery Modal
  bindKopGalleryModal(container);

  // 4. Bind Document Settings Modal
  bindDocSettingsModal(container);

  // 5. Bind Live Canvas Editing
  bindCanvasLiveEditing(container);

  // 6. Bind Copilot Drawer
  bindCopilotDrawer(container);

  // 7. Bind Catat Surat Keluar Modal
  bindRecordOutgoingModal(container);

  // 8. Bind Refresh & Konfirmasi Simpan Modal
  bindRefreshCanvasModal(container);

  // Update status kata & paginasi multi-halaman awal
  updateWordCount(container);
  const kopImgForPaginate = container.querySelector('#sheet-kop-image');
  if (kopImgForPaginate && !kopImgForPaginate.complete) {
    kopImgForPaginate.addEventListener('load', () => scheduleWordPagination(container), { once: true });
  }
  requestAnimationFrame(() => {
    reflowWordCanvasPagination(container);
    refreshWordFloatingQrOverlay(container);
  });

  // Toggle Tampil / Sembunyi Barcode QR di Kanvas Lembar Kerja Word
  container.querySelector('#btn-toggle-word-qr-canvas')?.addEventListener('click', () => {
    const curDoc = store.getState().document || {};
    const stages = [...container.querySelectorAll('.word-paper-sheet .floating-qr-stage')];
    const current = curDoc.qrPlacement
      ? normalizeQrPlacement(curDoc.qrPlacement, Math.max(1, stages.length))
      : findPreferredSignatureQrPlacement(curDoc, Math.max(1, stages.length));
    const next = { ...current, visibleOnCanvas: !(current.visibleOnCanvas !== false) };
    store.setActiveQrPlacement(next, 'standard');
    refreshWordFloatingQrOverlay(container);
    showToast(
      next.visibleOnCanvas
        ? '▣ Barcode QR ditampilkan di kanvas — bebas digeser, diubah ukuran, atau diletakkan di Depan/Belakang Teks.'
        : '👁️ Barcode QR disembunyikan di kanvas (tetap muncul saat Cetak & Surat Keluar).',
      'info'
    );
  });

  const syncWordOutgoingChipLabel = () => {
    const v = store.getState().document?.verification;
    const quickBtn = container.querySelector('#btn-quick-record-outgoing');
    const span = quickBtn?.querySelector('span');
    if (v?.isVerifiedSah && !v?.outgoingId) {
      if (span) span.textContent = 'Simpan ke Surat Keluar';
      if (quickBtn) quickBtn.title = 'Barcode QR SAH sudah aktif di kanvas. Klik untuk mengunci & menyimpan ke Surat Keluar.';
    } else if (v?.isVerifiedSah && v?.outgoingId) {
      if (span) span.textContent = '✓ Tercatat SAH';
      if (quickBtn) quickBtn.title = 'Surat & Barcode QR sudah tercatat di Buku Surat Keluar.';
    } else {
      if (span) span.textContent = 'Sahkan Dokumen';
      if (quickBtn) quickBtn.title = 'Sahkan QR & catat surat ini ke Buku Surat Keluar resmi';
    }
  };

  const onWordVerifSync = () => {
    if (!document.body.contains(container)) {
      window.removeEventListener('docbuilder:verification-updated', onWordVerifSync);
      return;
    }
    syncWordOutgoingChipLabel();
    refreshWordFloatingQrOverlay(container);
  };
  window.addEventListener('docbuilder:verification-updated', onWordVerifSync);
  syncWordOutgoingChipLabel();

  // Pastikan posisi ribbon dan window selalu terikat di paling kiri (Halaman & Margin selalu tampak penuh)
  const ribbonEl = container.querySelector('.word-ribbon');
  if (ribbonEl) {
    ribbonEl.scrollLeft = 0;
  }
  if (typeof window !== 'undefined') {
    window.scrollTo(0, 0);
  }

  // Dengarkan sinkronisasi async IndexedDB (mis. saat startup memulihkan outgoingLetters)
  if (!container.__outgoingSyncSubscribed) {
    container.__outgoingSyncSubscribed = true;
    let lastOutgoingLen = store.getOutgoingLetters().length;
    store.subscribe((newState) => {
      if (!document.body.contains(container)) return;
      const newLen = (newState.outgoingLetters || []).length;
      if (newLen !== lastOutgoingLen) {
        lastOutgoingLen = newLen;
        const badgeEl = container.querySelector('#badge-outgoing-count');
        if (badgeEl) badgeEl.textContent = String(newLen);
        const nomorEl = container.querySelector('#editable-doc-nomor');
        const tb = newState.document?.blocks?.find(b => b.type === 'letterTitle');
        if (nomorEl && tb?.nomor && document.activeElement !== nomorEl) {
          nomorEl.innerText = tb.nomor;
        }
      }
    });
  }
}

/**
 * Event handler Ribbon Toolbar
 */
function bindRibbonControls(container) {
  // Cegah hilangnya fokus/seleksi teks saat tombol ribbon diklik
  const preventSelectionLoss = (e) => {
    e.preventDefault();
  };

  const bindFormatBtn = (id, command, value = null) => {
    const btn = container.querySelector(id);
    if (!btn) return;
    btn.addEventListener('mousedown', preventSelectionLoss);
    btn.addEventListener('click', () => {
      document.execCommand(command, false, value);
      scheduleSync(container);
    });
  };

  // Font formatting row 2
  bindFormatBtn('#cmd-bold', 'bold');
  bindFormatBtn('#cmd-italic', 'italic');
  bindFormatBtn('#cmd-underline', 'underline');
  bindFormatBtn('#cmd-strike', 'strikeThrough');
  bindFormatBtn('#cmd-subscript', 'subscript');
  bindFormatBtn('#cmd-superscript', 'superscript');

  // Paragraph formatting row 1 & History
  bindFormatBtn('#cmd-bullet-list', 'insertUnorderedList');
  bindFormatBtn('#cmd-numbered-list', 'insertOrderedList');
  bindFormatBtn('#cmd-outdent', 'outdent');
  bindFormatBtn('#cmd-indent', 'indent');
  bindFormatBtn('#cmd-undo', 'undo');
  bindFormatBtn('#cmd-redo', 'redo');

  const btnPilcrow = container.querySelector('#cmd-toggle-pilcrow');
  if (btnPilcrow) {
    btnPilcrow.addEventListener('mousedown', preventSelectionLoss);
    btnPilcrow.addEventListener('click', () => {
      const sheets = [...container.querySelectorAll('.word-paper-sheet')];
      if (sheets.length > 0) {
        const shown = !sheets[0].classList.contains('show-pilcrow-marks');
        sheets.forEach(s => s.classList.toggle('show-pilcrow-marks', shown));
        btnPilcrow.classList.toggle('active', shown);
      }
    });
  }

  // Paragraph alignment (with active emerald state sync)
  const alignButtons = [
    { id: '#cmd-align-left', cmd: 'justifyLeft' },
    { id: '#cmd-align-center', cmd: 'justifyCenter' },
    { id: '#cmd-align-right', cmd: 'justifyRight' },
    { id: '#cmd-align-justify', cmd: 'justifyFull' }
  ];
  alignButtons.forEach(({ id, cmd }) => {
    const btn = container.querySelector(id);
    if (!btn) return;
    btn.addEventListener('mousedown', preventSelectionLoss);
    btn.addEventListener('click', () => {
      document.execCommand(cmd, false, null);
      alignButtons.forEach(item => container.querySelector(item.id)?.classList.remove('active'));
      btn.classList.add('active');
      scheduleSync(container);
    });
  });

  // Font Family selector
  const fontFamilySelect = container.querySelector('#cmd-font-family');
  if (fontFamilySelect) {
    fontFamilySelect.addEventListener('change', () => {
      const font = fontFamilySelect.value;
      document.execCommand('fontName', false, font);
      scheduleSync(container);
    });
  }

  // Font Size selector
  const fontSizeSelect = container.querySelector('#cmd-font-size');
  if (fontSizeSelect) {
    fontSizeSelect.addEventListener('change', () => {
      const size = fontSizeSelect.value;
      // Map pt to execCommand 1-7 or inline style span
      applyInlineStyleToSelection('font-size', `${size}pt`);
      scheduleSync(container);
    });
  }

  // Grow Font (A+), Shrink Font (A-), Change Case (Aa), Clear Format
  const btnGrowFont = container.querySelector('#cmd-grow-font');
  if (btnGrowFont) {
    btnGrowFont.addEventListener('mousedown', preventSelectionLoss);
    btnGrowFont.addEventListener('click', () => {
      adjustFontSize(2);
      scheduleSync(container);
    });
  }

  const btnShrinkFont = container.querySelector('#cmd-shrink-font');
  if (btnShrinkFont) {
    btnShrinkFont.addEventListener('mousedown', preventSelectionLoss);
    btnShrinkFont.addEventListener('click', () => {
      adjustFontSize(-2);
      scheduleSync(container);
    });
  }

  const btnChangeCase = container.querySelector('#cmd-change-case');
  if (btnChangeCase) {
    btnChangeCase.addEventListener('mousedown', preventSelectionLoss);
    btnChangeCase.addEventListener('click', () => {
      toggleCaseOnSelection();
      scheduleSync(container);
    });
  }

  let copiedWordFmtStyle = null;
  const btnPainter = container.querySelector('#cmd-format-painter');
  if (btnPainter) {
    btnPainter.addEventListener('mousedown', preventSelectionLoss);
    btnPainter.addEventListener('click', () => {
      if (copiedWordFmtStyle) {
        copiedWordFmtStyle = null;
        btnPainter.classList.remove('active');
        container.querySelector('#word-desk-container')?.classList.remove('is-format-painter-cursor');
        showToast('Mode Sapu Format dimatikan.', 'info');
        return;
      }
      const sel = window.getSelection();
      const el = sel?.anchorNode?.nodeType === 1 ? sel.anchorNode : sel?.anchorNode?.parentElement;
      const sheetHost = container.querySelector('#word-sheet-wrapper');
      if (!el || !sheetHost?.contains(el)) {
        showToast('Klik dulu teks sumber di lembar kerja sebelum menyalin formatnya.', 'warning');
        return;
      }
      const cs = window.getComputedStyle(el);
      copiedWordFmtStyle = {
        bold: Number(cs.fontWeight) >= 600 || cs.fontWeight === 'bold',
        italic: cs.fontStyle === 'italic',
        underline: cs.textDecorationLine?.includes('underline'),
        color: cs.color,
        fontSize: cs.fontSize,
        fontFamily: cs.fontFamily
      };
      btnPainter.classList.add('active');
      container.querySelector('#word-desk-container')?.classList.add('is-format-painter-cursor');
      showToast('🖌️ Gaya disalin! Sekarang blok/sorot teks tujuan di lembar kerja.', 'info');
    });
    container.querySelector('#word-sheet-wrapper')?.addEventListener('mouseup', () => {
      if (!copiedWordFmtStyle) return;
      const sel = window.getSelection();
      if (!sel || sel.isCollapsed) return;
      const span = document.createElement('span');
      span.style.fontWeight = copiedWordFmtStyle.bold ? 'bold' : 'normal';
      span.style.fontStyle = copiedWordFmtStyle.italic ? 'italic' : 'normal';
      if (copiedWordFmtStyle.underline) span.style.textDecoration = 'underline';
      if (copiedWordFmtStyle.color) span.style.color = copiedWordFmtStyle.color;
      if (copiedWordFmtStyle.fontSize) span.style.fontSize = copiedWordFmtStyle.fontSize;
      if (copiedWordFmtStyle.fontFamily) span.style.fontFamily = copiedWordFmtStyle.fontFamily;
      try {
        const range = sel.getRangeAt(0);
        const frag = range.extractContents();
        span.appendChild(frag);
        range.insertNode(span);
        sel.removeAllRanges();
      } catch {}
      copiedWordFmtStyle = null;
      btnPainter.classList.remove('active');
      container.querySelector('#word-desk-container')?.classList.remove('is-format-painter-cursor');
      scheduleSync(container);
      showToast('✓ Format berhasil disapukan ke teks tujuan!', 'success');
    });
  }

  const btnClearFormat = container.querySelector('#cmd-clear-format');
  if (btnClearFormat) {
    btnClearFormat.addEventListener('mousedown', preventSelectionLoss);
    btnClearFormat.addEventListener('click', () => {
      document.execCommand('removeFormat', false, null);
      scheduleSync(container);
    });
  }

  // Text Highlight Color Picker (Stabilo)
  const highlightInput = container.querySelector('#picker-highlight-color');
  if (highlightInput) {
    highlightInput.addEventListener('input', () => {
      document.execCommand('hiliteColor', false, highlightInput.value);
      scheduleSync(container);
    });
  }

  // Font Color Picker
  const fontColorInput = container.querySelector('#picker-font-color');
  if (fontColorInput) {
    fontColorInput.addEventListener('input', () => {
      document.execCommand('foreColor', false, fontColorInput.value);
      scheduleSync(container);
    });
  }

  // Shading / Background Color Fill
  const shadingInput = container.querySelector('#picker-shading-color');
  if (shadingInput) {
    shadingInput.addEventListener('input', () => {
      applyInlineStyleToSelection('background-color', shadingInput.value);
      scheduleSync(container);
    });
  }

  // Line Spacing
  const spacingSelect = container.querySelector('#ribbon-line-spacing');
  if (spacingSelect) {
    spacingSelect.addEventListener('change', () => {
      const val = spacingSelect.value;
      const cssLine = val === '1.0' ? '1.15' : (val === '1.5' ? '1.6' : (val === '2.0' ? '2.0' : '1.35'));
      container.querySelectorAll('.sheet-content-editable').forEach(bodyEl => {
        bodyEl.style.lineHeight = cssLine;
      });
      store.updateLetterOptions({ lineSpacing: val });
      showToast(`Jarak spasi baris diatur ke ${val}`, 'info');
      scheduleSync(container);
      scheduleWordPagination(container);
    });
  }

  // Paper Size & Orientation
  const paperSelect = container.querySelector('#ribbon-paper-size');
  if (paperSelect) {
    paperSelect.addEventListener('change', () => {
      const size = paperSelect.value;
      store.updateLetterOptions({ paperSize: size });
      syncGlobalPrintPageStyle(store.getLetterOptions());
      showToast(`Ukuran kertas diubah ke ${size.toUpperCase()}`, 'info');
      renderWordCanvas(container);
    });
  }

  const orientationSelect = container.querySelector('#ribbon-orientation');
  if (orientationSelect) {
    orientationSelect.addEventListener('change', () => {
      const orientation = orientationSelect.value;
      store.updateLetterOptions({ orientation });
      syncGlobalPrintPageStyle(store.getLetterOptions());
      showToast(`Orientasi kertas diubah ke ${orientation === 'portrait' ? 'Potret' : 'Lanskap'}`, 'info');
      renderWordCanvas(container);
    });
  }

  // Margins Dropdown Menu (Fixed-position portal agar tampil di depan kanvas, bebas clipping ribbon)
  const btnMarginMenu = container.querySelector('#btn-margin-menu');
  const marginMenu = container.querySelector('#margin-dropdown-menu');

  if (btnMarginMenu && marginMenu) {
    btnMarginMenu.addEventListener('click', (e) => {
      e.stopPropagation();
      toggleFixedRibbonPopover(btnMarginMenu, marginMenu);
    });

    marginMenu.querySelectorAll('.btn-preset-margin').forEach(btn => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const top = parseFloat(btn.dataset.top);
        const bottom = parseFloat(btn.dataset.bottom);
        const left = parseFloat(btn.dataset.left);
        const right = parseFloat(btn.dataset.right);

        closeFixedRibbonPopover(marginMenu);
        applyNewMargins(container, { top, bottom, left, right });
      });
    });

    marginMenu.querySelector('#btn-apply-custom-margin')?.addEventListener('click', (e) => {
      e.stopPropagation();
      const top = parseFloat(marginMenu.querySelector('#input-m-top')?.value) || 2.0;
      const bottom = parseFloat(marginMenu.querySelector('#input-m-bottom')?.value) || 2.0;
      const left = parseFloat(marginMenu.querySelector('#input-m-left')?.value) || 2.5;
      const right = parseFloat(marginMenu.querySelector('#input-m-right')?.value) || 2.0;

      closeFixedRibbonPopover(marginMenu);
      applyNewMargins(container, { top, bottom, left, right });
    });
  }

  // Toggle Kop Surat
  const btnToggleKop = container.querySelector('#btn-toggle-kop');
  const kopContainer = container.querySelector('#sheet-kop-container');
  if (btnToggleKop && kopContainer) {
    btnToggleKop.addEventListener('click', () => {
      const isHidden = kopContainer.classList.toggle('hidden');
      btnToggleKop.innerHTML = `${isHidden ? ICON_EYE_OFF : ICON_EYE}<span>Tampil</span>`;
      btnToggleKop.classList.toggle('active', !isHidden);
      btnToggleKop.title = isHidden ? 'Tampilkan Kop Surat' : 'Sembunyikan Kop Surat';
      store.updateLetterOptions({ showKop: !isHidden });
      showToast(isHidden ? 'Kop surat disembunyikan.' : 'Kop surat ditampilkan.', 'info');
      scheduleSync(container);
      scheduleWordPagination(container);
    });
  }

  // Shortcut Paket Surat Tugas + SPPD (3 Halaman Resmi Word Pro)
  const btnOpenStSppdPro = container.querySelector('#btn-open-st-sppd-pro');
  if (btnOpenStSppdPro) {
    btnOpenStSppdPro.addEventListener('click', () => {
      const stNow = store.getState();
      const optsNow = store.getLetterOptions();
      const stSppdDoc = buildSuratTugasSppdDocModel({
        nomorSurat: store.getNextFormattedOutgoingNomor({ title: 'SURAT TUGAS', forcedTypeCode: 'ST' }).nomorSurat
      }, stNow.schoolProfile, {
        ...optsNow,
        paperSize: 'f4'
      });
      store.setState({
        smartDocument: {
          pages: [],
          pendingDocModel: stSppdDoc,
          meta: stSppdDoc.meta || { title: 'SURAT TUGAS & SPPD' }
        }
      }, false);
      store.setActiveVaultId(null, 'smart');
      showToast('Membuka Template Resmi Surat Tugas & SPPD (3 Halaman 1:1 MS Word) di Word Pro...', 'success');
      document.querySelector('.nav-tab[data-tab="smart-canvas"]')?.click();
    });
  }

  // Shortcut Profil & Kop Resmi Sekolah
  const btnQuickSchool = container.querySelector('#btn-quick-school-profile');
  if (btnQuickSchool) {
    btnQuickSchool.addEventListener('click', () => {
      const schoolTab = document.querySelector('.nav-tab[data-tab="school"]');
      if (schoolTab) schoolTab.click();
    });
  }

  // Quick Upload Kop Surat
  const quickKopInput = container.querySelector('#input-quick-kop-file');
  const btnQuickUpload = container.querySelector('#btn-quick-upload-kop');
  btnQuickUpload.addEventListener('click', () => quickKopInput.click());

  quickKopInput.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (!file) return;

    if (file.size > 3 * 1024 * 1024) {
      showToast('Ukuran gambar kop melebihi 3 MB.', 'error');
      return;
    }

    const reader = new FileReader();
    reader.onload = (ev) => {
      const dataUrl = ev.target.result;
      const kopImg = container.querySelector('#sheet-kop-image');
      kopImg.src = dataUrl;
      kopContainer.classList.remove('hidden');

      // Simpan juga ke Gudang Kop Surat
      const newEntry = store.addKopGalleryEntry({
        name: file.name.replace(/\.[^.]+$/, ''),
        dataUrl,
        category: 'Unggahan Pengguna'
      });

      store.updateSchoolProfile({ kopImage: dataUrl });
      showToast(`Kop baru "${newEntry.name}" berhasil diterapkan dan disimpan di galeri!`, 'success');
      scheduleSync(container);
    };
    reader.readAsDataURL(file);
  });

  // Gudang & Arsip Surat: Simpan (Save: Ctrl+S) & Save As (Duplikat: Ctrl+Shift+S / F12)
  updateWordVaultBadge(container);
  const btnSaveToVault = container.querySelector('#btn-save-to-vault');
  if (btnSaveToVault) {
    btnSaveToVault.addEventListener('click', () => performWordSave(container, { clearAfterSave: false }));
  }
  const btnSaveAsVault = container.querySelector('#btn-save-as-vault');
  if (btnSaveAsVault) {
    btnSaveAsVault.addEventListener('click', () => openWordSaveVaultModal(container, { mode: 'save-as', clearAfterSave: false }));
  }

  const wordWorkspaceRoot = container.querySelector('.word-workspace');
  const onWordGlobalKeyDown = (e) => {
    if (!wordWorkspaceRoot || !wordWorkspaceRoot.isConnected) {
      document.removeEventListener('keydown', onWordGlobalKeyDown);
      return;
    }
    const key = String(e.key || '').toLowerCase();
    const ctrl = Boolean(e.ctrlKey || e.metaKey);
    const activeEl = document.activeElement;
    const isPlainInputFocused = Boolean(
      activeEl && (activeEl.tagName === 'INPUT' || activeEl.tagName === 'TEXTAREA' || activeEl.tagName === 'SELECT')
    );

    if (e.key === 'F1' || (ctrl && !e.shiftKey && !e.altKey && key === '/')) {
      e.preventDefault();
      document.querySelector('.nav-tab[data-tab="about"]')?.click();
      return;
    }
    const isSaveAs = (ctrl && e.shiftKey && key === 's') || e.key === 'F12';
    const isSave = ctrl && !e.shiftKey && !e.altKey && key === 's';
    const isNewDoc = (ctrl && !e.shiftKey && !e.altKey && key === 'n') || (e.altKey && !ctrl && !e.shiftKey && key === 'n');
    const isOpenVault = (ctrl && !e.shiftKey && !e.altKey && key === 'o') || (e.altKey && !ctrl && !e.shiftKey && key === 'o');
    const isPrint = ctrl && !e.shiftKey && !e.altKey && key === 'p';
    const isAuthorize = ctrl && e.shiftKey && !e.altKey && key === 'e';

    if (isSaveAs) {
      e.preventDefault();
      openWordSaveVaultModal(container, { mode: 'save-as', clearAfterSave: false });
      return;
    }
    if (isSave) {
      e.preventDefault();
      performWordSave(container, { clearAfterSave: false });
      return;
    }
    if (isNewDoc) {
      e.preventDefault();
      container.querySelector('#btn-refresh-canvas')?.click();
      return;
    }
    if (isOpenVault) {
      e.preventDefault();
      document.querySelector('.nav-tab[data-tab="vault"]')?.click();
      return;
    }
    if (isPrint) {
      e.preventDefault();
      container.querySelector('#btn-print-word')?.click();
      return;
    }
    if (isAuthorize) {
      e.preventDefault();
      (container.querySelector('#btn-record-outgoing') || container.querySelector('#btn-quick-record-outgoing'))?.click();
      return;
    }
    if (ctrl && !e.altKey && (key === '=' || key === '+' || e.code === 'NumpadAdd')) {
      e.preventDefault();
      container.querySelector('#btn-zoom-in')?.click();
      return;
    }
    if (ctrl && !e.altKey && (key === '-' || key === '_' || e.code === 'NumpadSubtract')) {
      e.preventDefault();
      container.querySelector('#btn-zoom-out')?.click();
      return;
    }
    if (ctrl && !e.altKey && !e.shiftKey && (key === '0' || e.code === 'Numpad0')) {
      e.preventDefault();
      container.querySelector('#label-zoom-val')?.click();
      return;
    }
    if (isPlainInputFocused) return;
    if (ctrl && !e.altKey && !e.shiftKey && (key === 'l' || key === 'e' || key === 'r' || key === 'j')) {
      e.preventDefault();
      const alignMap = { l: 'justifyLeft', e: 'justifyCenter', r: 'justifyRight', j: 'justifyFull' };
      document.execCommand(alignMap[key], false, null);
    }
  };
  document.addEventListener('keydown', onWordGlobalKeyDown);

  // Gudang & Arsip Surat: Buka Tab Gudang
  const btnOpenVaultTab = container.querySelector('#btn-open-vault-tab');
  if (btnOpenVaultTab) {
    btnOpenVaultTab.addEventListener('click', () => {
      const vaultTab = document.querySelector('.nav-tab[data-tab="vault"]');
      if (vaultTab) vaultTab.click();
    });
  }

  container.querySelector('#btn-canvas-to-mail-merge')?.addEventListener('click', async () => {
    try {
      const { importDocumentToMailMergeSession } = await import('./mailMergeView.js');
      importDocumentToMailMergeSession({ sourceType: 'canvas', canvasDocument: store.getState().document });
      showToast('✓ Dokumen Halaman Kerja dijadikan template Mail Merge!', 'success');
      document.querySelector('.nav-tab[data-tab="mail-merge"]')?.click();
    } catch (err) {
      showToast(err.message || 'Gagal mengirim ke Mail Merge.', 'error');
    }
  });

  container.querySelector('#btn-word-simdik-picker')?.addEventListener('click', async () => {
    const {
      openSimdikPickerModal,
      buildSuratKeteranganDocFromSimdikStudent,
      buildSuratTugasSppdFromSimdikTeachers
    } = await import('./simdikPickerModal.js');
    openSimdikPickerModal({
      initialTab: 'students',
      onApplyStudentLetter: (stu) => {
        const { docModel, formPatch } = buildSuratKeteranganDocFromSimdikStudent(stu);
        store.updateLetterForm(formPatch);
        store.setState({ activeVaultId: null, activeUploadedDocx: null, document: docModel }, true);
        showToast(`✓ Surat Keterangan Aktif untuk "${stu.name}" (${stu.schoolLevel}) siap di Lembar Kerja!`, 'success');
      },
      onInsertStudentBlock: (stu) => {
        const curDoc = buildModelFromCanvas(container);
        const blocks = [...(curDoc.blocks || [])];
        const sigIdx = blocks.findIndex(b => b.type === 'letterSignature');
        const idBlock = {
          type: 'identityTable',
          rows: [
            { label: 'Nama Lengkap', value: stu.name || '-' },
            { label: 'NIS / NISN', value: [stu.nis, stu.nisn].filter(Boolean).join(' / ') || '-' },
            { label: 'Tempat, Tanggal Lahir', value: stu.ttl || '-' },
            { label: 'Kelas / Jurusan', value: stu.kelasJurusan || stu.className || '-' },
            ...(stu.parentName ? [{ label: 'Nama Orang Tua', value: stu.parentName }] : []),
            ...(stu.address ? [{ label: 'Alamat', value: stu.address }] : [])
          ]
        };
        if (sigIdx >= 0) blocks.splice(sigIdx, 0, idBlock);
        else blocks.push(idBlock);
        store.setState({ document: { ...curDoc, blocks } }, true);
        showToast(`✓ Biodata "${stu.name}" disisipkan ke dokumen.`, 'success');
      },
      onApplyTeacherSppd: async (teachers) => {
        const { docModel, unitId, school } = buildSuratTugasSppdFromSimdikTeachers(teachers);
        const { docModelToSmartPages } = await import('./smartWordCanvas.js');
        const smartConverted = docModelToSmartPages(docModel, school, store.getLetterOptions());
        const pages = Array.isArray(smartConverted) ? smartConverted : (smartConverted?.pages || []);
        store.setState({
          activeSmartVaultId: null,
          document: docModel,
          smartDocument: { pages, targetUnitId: unitId, schoolProfile: school, meta: { title: 'SURAT TUGAS & SPPD' } }
        }, true);
        document.querySelector('.nav-tab[data-tab="smart-canvas"]')?.click();
        showToast(`✓ Surat Tugas & SPPD untuk ${teachers.length} guru dibuka di Word Pro!`, 'success');
      },
      onInsertTeacherBlock: (teacher) => {
        const curDoc = buildModelFromCanvas(container);
        const blocks = [...(curDoc.blocks || [])];
        const sigIdx = blocks.findIndex(b => b.type === 'letterSignature');
        const tBlock = {
          type: 'identityTable',
          rows: [
            { label: 'Nama Lengkap', value: teacher.name || '-' },
            { label: 'NIP', value: teacher.nip || '-' },
            { label: 'Jabatan', value: teacher.jabatan || 'Guru' }
          ]
        };
        if (sigIdx >= 0) blocks.splice(sigIdx, 0, tBlock);
        else blocks.push(tBlock);
        store.setState({ document: { ...curDoc, blocks } }, true);
        showToast(`✓ Data guru "${teacher.name}" disisipkan ke dokumen.`, 'success');
      }
    });
  });

  // Gudang & Arsip Surat: Buka & Unggah Berkas .docx Luar
  const btnUploadDocx = container.querySelector('#btn-upload-docx-word');
  const inputUploadDocx = container.querySelector('#input-upload-docx-word');
  if (btnUploadDocx && inputUploadDocx) {
    btnUploadDocx.addEventListener('click', () => inputUploadDocx.click());
    inputUploadDocx.addEventListener('change', async (e) => {
      const file = e.target.files[0];
      if (!file) return;
      if (!file.name.endsWith('.docx')) {
        showToast('Harap pilih berkas dengan ekstensi .docx Microsoft Word.', 'error');
        return;
      }
      showToast(`Membaca dan memproses berkas "${file.name}"...`, 'info');
      try {
        const arrayBuffer = await file.arrayBuffer();
        const parsed = await parseDocxForEditing(arrayBuffer);
        const uploadedData = {
          rawBytes: new Uint8Array(arrayBuffer),
          fileName: file.name,
          parsedMeta: parsed.meta,
          structured: parsed.structured,
          paragraphs: parsed.editableParagraphs
        };

        // Buat ulang teks otomatis ke Document Model sistem resmi agar rapi seketika
        const convertedDoc = convertDocxToDocumentModel(
          uploadedData,
          store.getSchoolProfile(),
          store.getLetterOptions()
        );

        store.setState({
          activeUploadedDocx: uploadedData,
          document: convertedDoc,
          docxViewMode: 'canvas'
        }, true);
        store.setActiveVaultId(null, 'standard');

        showToast(`Berkas "${file.name}" berhasil diimpor & teks dirapikan ke format resmi!`, 'success');
        renderWordCanvas(container);
      } catch (err) {
        showToast(`Gagal membuka berkas .docx: ${err.message}`, 'error');
      }
    });
  }

  // Tombol Cepat Konversi Dokumen di Ribbon Gudang
  const btnQuickConvert = container.querySelector('#btn-quick-convert-doc');
  if (btnQuickConvert) {
    btnQuickConvert.addEventListener('click', () => {
      const convertBtn = container.querySelector('#btn-convert-to-native');
      if (convertBtn) {
        convertBtn.click();
      } else {
        const active = store.getState().activeUploadedDocx;
        if (active) {
          const convertedDoc = convertDocxToDocumentModel(
            active,
            store.getSchoolProfile(),
            store.getLetterOptions()
          );
          store.clearActiveUploadedDocx();
          store.setState({ document: convertedDoc }, true);
          showToast('Dokumen berhasil dikonversi & dirapihkan ke format resmi sekolah!', 'success');
          renderWordCanvas(container);
        } else {
          showToast('Buka atau impor berkas .docx luar terlebih dahulu untuk mengonversinya.', 'info');
        }
      }
    });
  }

  // Banner Dokumen Impor: Tombol Konversi Teks ke Format Resmi Sistem
  const btnConvertNative = container.querySelector('#btn-convert-to-native');
  if (btnConvertNative) {
    btnConvertNative.addEventListener('click', () => {
      const activeDocx = store.getState().activeUploadedDocx;
      if (!activeDocx) return;
      showToast('Mengonversi teks dan menyusun ulang ke format resmi sistem...', 'info');
      try {
        const convertedDoc = convertDocxToDocumentModel(
          activeDocx,
          store.getSchoolProfile(),
          store.getLetterOptions()
        );
        store.clearActiveUploadedDocx();
        store.setState({ document: convertedDoc }, true);
        showToast('Dokumen berhasil dikonversi & dirapihkan ke format resmi sekolah!', 'success');
        renderWordCanvas(container);
      } catch (err) {
        showToast(`Gagal mengonversi dokumen: ${err.message}`, 'error');
      }
    });
  }

  // Tombol Rapihkan Dokumen dengan AI (di Ribbon & Banner)
  const btnAiPolishRibbon = container.querySelector('#btn-ai-polish-ribbon');
  if (btnAiPolishRibbon) {
    btnAiPolishRibbon.addEventListener('click', () => {
      triggerAiDocumentPolishing(container);
    });
  }

  const btnAiPolishBanner = container.querySelector('#btn-ai-polish-banner');
  if (btnAiPolishBanner) {
    btnAiPolishBanner.addEventListener('click', () => {
      triggerAiDocumentPolishing(container);
    });
  }

  // Banner Dokumen Impor: Saklar Mode Tampilan (Kanvas Rapi vs Pratinjau Asli Word)
  const btnModeCanvas = container.querySelector('#btn-mode-canvas');
  const btnModeNative = container.querySelector('#btn-mode-native');

  if (btnModeCanvas) {
    btnModeCanvas.addEventListener('click', () => {
      store.setState({ docxViewMode: 'canvas' }, false);
      renderWordCanvas(container);
    });
  }

  if (btnModeNative) {
    btnModeNative.addEventListener('click', () => {
      store.setState({ docxViewMode: 'native_preview' }, false);
      renderWordCanvas(container);
    });
  }

  // Jika dalam Mode Pratinjau Asli, render dengan docx-preview
  const activeDocxState = store.getState().activeUploadedDocx;
  const isPreviewState = (store.getState().docxViewMode === 'native_preview');
  if (activeDocxState && isPreviewState) {
    const mount = container.querySelector('#docx-preview-mount');
    if (mount && typeof window !== 'undefined' && window.docx && window.docx.renderAsync && activeDocxState.rawBytes) {
      window.docx.renderAsync(activeDocxState.rawBytes, mount, null, {
        className: 'docx-preview-wrapper',
        inWrapper: true,
        ignoreWidth: false,
        ignoreHeight: false,
        breakPages: true,
        useBase64URL: true
      }).catch(err => {
        mount.innerHTML = `<div style="padding: 20px; color: #dc2626; font-size: 13px;">Gagal merender pratinjau asli: ${err.message}</div>`;
      });
    }
  }

  // Banner Dokumen Impor: Tombol Simpan ke Gudang & Tutup
  const btnSaveImported = container.querySelector('#btn-save-imported-to-vault');
  if (btnSaveImported) {
    btnSaveImported.addEventListener('click', () => {
      const activeDocx = store.getState().activeUploadedDocx;
      if (!activeDocx) return;
      store.addLetterVaultEntry({
        title: activeDocx.parsedMeta?.title || activeDocx.fileName?.replace(/\.docx$/i, '') || 'Dokumen Word Impor',
        nomorSurat: activeDocx.parsedMeta?.nomor || '-',
        tanggalSurat: activeDocx.parsedMeta?.date || new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' }),
        category: 'Dokumen Impor',
        targetPerson: activeDocx.parsedMeta?.signer || '-',
        perihal: activeDocx.parsedMeta?.title,
        summary: `Dokumen .docx resmi diunggah: "${activeDocx.fileName}". Preservasi format 100%.`,
        isAiReference: true,
        source: 'upload',
        uploadedDocx: activeDocx
      });
      showToast(`Dokumen "${activeDocx.fileName}" tersimpan di Gudang Surat & aktif sebagai referensi AI!`, 'success');
      renderWordCanvas(container);
    });
  }

  const btnCloseImported = container.querySelector('#btn-close-imported-docx');
  if (btnCloseImported) {
    btnCloseImported.addEventListener('click', () => {
      store.clearActiveUploadedDocx();
      store.setState({ docxViewMode: 'canvas' }, false);
      showToast('Kembali ke template surat standar sekolah.', 'info');
      renderWordCanvas(container);
    });
  }

  // Edit Teks Paragraf & Field Berkas Impor (Non-Destructive)
  container.querySelectorAll('.imported-field, .imported-paragraph-item').forEach(item => {
    item.addEventListener('input', () => {
      const anchorIdx = parseInt(item.dataset.anchorIndex, 10);
      const active = store.getState().activeUploadedDocx;
      if (active && active.paragraphs && !isNaN(anchorIdx)) {
        const found = active.paragraphs.find(p => p.index === anchorIdx);
        if (found) {
          found.currentText = item.innerText;
          store.setActiveUploadedDocx(active);
        }
      }
    });
  });

  // Edit Baris Tabel Identitas/Jadwal Berkas Impor
  container.querySelectorAll('.identity-table-word tr[data-anchor-index]').forEach(row => {
    row.addEventListener('input', () => {
      const anchorIdx = parseInt(row.dataset.anchorIndex, 10);
      const active = store.getState().activeUploadedDocx;
      if (active && active.paragraphs && !isNaN(anchorIdx)) {
        const found = active.paragraphs.find(p => p.index === anchorIdx);
        if (found) {
          const lbl = row.querySelector('.id-label')?.innerText.trim() || '';
          let val = row.querySelector('.id-val')?.innerText.trim() || '';
          val = val.replace(/^:\s*/, '');
          found.currentText = `${lbl} : ${val}`;
          store.setActiveUploadedDocx(active);
        }
      }
    });
  });

  // Tautan ke Gudang Surat dari AI Copilot Drawer
  const linkOpenKb = container.querySelector('#link-open-vault-from-copilot-kb');
  if (linkOpenKb) {
    linkOpenKb.addEventListener('click', () => {
      const vaultTab = document.querySelector('.nav-tab[data-tab="vault"]');
      if (vaultTab) vaultTab.click();
    });
  }

  // Unduh PDF (Semua Halaman .word-paper-sheet ke PDF multi-halaman)
  container.querySelector('#btn-export-pdf-word')?.addEventListener('click', async () => {
    const sheets = [...container.querySelectorAll('.word-paper-sheet')];
    if (sheets.length === 0) {
      showToast('Tidak ada lembar surat aktif untuk diekspor ke PDF.', 'warning');
      return;
    }
    const opts = store.getLetterOptions();
    const rawModel = buildModelFromCanvas(container);
    const school = store.getEffectiveSchoolForDocument(rawModel);
    const v = store.getState().document?.verification || null;
    const dlMeta = extractDocumentMetadata({ docModel: rawModel, schoolProfile: school });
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

    const desk = container.querySelector('#word-desk-container');
    const docVarProps = ['--doc-font', '--doc-font-size', '--doc-line-height', '--doc-para-after'];
    const sheetHtmlList = sheets.map((sh) => {
      const clone = sh.cloneNode(true);
      clone.querySelectorAll('.is-selected, .sig-el-selected').forEach((el) => {
        el.classList.remove('is-selected', 'sig-el-selected');
      });
      clone.querySelectorAll('.doc-img-resize-handle, .doc-img-size-badge, .sig-drag-badge, .sig-resize-handle, .floating-qr-resize, .no-print').forEach((el) => el.remove());
      docVarProps.forEach((prop) => {
        const val = desk?.style?.getPropertyValue(prop);
        if (val && !clone.style.getPropertyValue(prop)) {
          clone.style.setProperty(prop, val);
        }
      });
      return clone.outerHTML;
    });

    const isDocxNativePreview = Boolean(container.querySelector('#docx-native-preview-card'));
    const isRevoked = v?.verificationStatus === 'revoked';
    const isSah = Boolean(v?.isVerifiedSah && !isRevoked && v?.qrDataUrl);
    showToast(`Menyusun berkas PDF Vektor (${sheets.length} halaman)...`, 'info');
    try {
      if (!isDocxNativePreview && rawModel && Array.isArray(rawModel.blocks) && rawModel.blocks.length > 0) {
        let pdfQrPlacement = null;
        if (isSah) {
          const rawQrP = store.getState().document?.qrPlacement || null;
          pdfQrPlacement = rawQrP
            ? normalizeQrPlacement(rawQrP, sheets.length)
            : findPreferredSignatureQrPlacement(rawModel, sheets.length, school);
          if (!rawQrP?.customPositioned) {
            const liveStages = sheets
              .map(s => s.querySelector(':scope > .floating-qr-stage') || s.querySelector('.floating-qr-stage'))
              .filter(Boolean);
            if (liveStages.length > 0) {
              pdfQrPlacement = calibratePlacementFromDom(liveStages, pdfQrPlacement, pdfQrPlacement.sizePx, {
                docModel: rawModel,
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
          docModel: rawModel,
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
      } else {
        const res = await exportPaperSheetsToPdf({
          sheetHtmlList,
          paperSize: opts.paperSize || 'a4',
          orientation: opts.orientation || 'portrait',
          fileName: pdfName,
          scale: 1.5
        });
        showToast(`✓ Berkas ${pdfName} (${res.pageCount} halaman) berhasil diunduh.`, 'success');
      }
    } catch (err) {
      showToast(`Gagal mengekspor PDF: ${err.message || 'kesalahan tidak diketahui'}`, 'error');
    }
  });

  // Unduh .docx (Mendukung Dokumen Bawaan & Berkas Impor dengan Pilihan QR Pengesahan vs TTD Manual)
  const btnDownloadWord = container.querySelector('#btn-download-word');
  if (btnDownloadWord) {
    btnDownloadWord.addEventListener('click', () => triggerWordCanvasDownloadWithChoice(container));
  }

  // Pratinjau Cetak PDF Vektor 1:1
  const btnPreviewPrintWord = container.querySelector('#btn-preview-print-word');
  if (btnPreviewPrintWord) {
    btnPreviewPrintWord.addEventListener('click', () => triggerWordCanvasPrintPreview(container));
  }

  // Print PDF (Dengan Pilihan QR Pengesahan vs Kosongan TTD Manual Pulpen)
  const btnPrintWord = container.querySelector('#btn-print-word');
  if (btnPrintWord) {
    btnPrintWord.addEventListener('click', () => triggerWordCanvasPrintWithChoice(container));
  }

  // Toggle AI Copilot Drawer (sinkron status terbuka/tutup + resize handle)
  const btnToggleCopilot = container.querySelector('#btn-toggle-copilot');
  const copilotDrawer = container.querySelector('#copilot-drawer');
  const copilotResizer = container.querySelector('#word-copilot-resizer');
  if (btnToggleCopilot && copilotDrawer) {
    btnToggleCopilot.addEventListener('click', () => {
      const willHide = !copilotDrawer.classList.contains('hidden');
      copilotDrawer.classList.toggle('hidden', willHide);
      copilotResizer?.classList.toggle('hidden', willHide);
      isCopilotOpenState = !willHide;
      btnToggleCopilot.classList.toggle('active', isCopilotOpenState);
      btnToggleCopilot.classList.toggle('is-active', isCopilotOpenState);
    });
  }
  const btnCloseCopilot = container.querySelector('#btn-close-copilot');
  if (btnCloseCopilot && copilotDrawer) {
    btnCloseCopilot.addEventListener('click', () => {
      copilotDrawer.classList.add('hidden');
      copilotResizer?.classList.add('hidden', true);
      isCopilotOpenState = false;
      if (btnToggleCopilot) {
        btnToggleCopilot.classList.remove('active', 'is-active');
      }
    });
  }
}

function applyWordSheetDecorations(sheet, pageIdx, curOpts = store.getLetterOptions()) {
  if (!sheet) return;
  const hf = normalizeHeaderFooter(curOpts.headerFooter);
  const wm = normalizeWatermark(curOpts.watermark);
  const suppressFirstHf = pageIdx === 0 && !hf.showOnFirstPage;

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

function renderWordRulers(container, zoomPct) {
  const opts = normalizePageSetupOptions(store.getLetterOptions());
  const zoom = Number(zoomPct || store.getState().zoomLevel || 100) / 100;
  container.querySelectorAll('.word-paper-sheet').forEach((sh, idx) => applyWordSheetDecorations(sh, idx, opts));
  const selNode = window.getSelection()?.anchorNode;
  const activePara = (selNode?.nodeType === 1 ? selNode : selNode?.parentElement)?.closest('[contenteditable="true"], .editable-paragraph');
  const activeIndentCm = activePara?.style?.textIndent ? cssLenToCm(activePara.style.textIndent, 0) : 0;
  const guideHostEl = container.querySelector('#word-paper-zoom-box') || container.querySelector('#word-sheet-wrapper');

  renderHorizontalCmRuler(container.querySelector('#word-cm-ruler'), {
    paperSize: opts.paperSize || 'a4',
    orientation: opts.orientation || 'portrait',
    margins: opts.margins || { left: 2.5, right: 2.0 },
    firstLineIndentCm: activeIndentCm,
    zoom,
    guideHostEl,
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
      renderWordCanvas(container);
      showToast(`Margin kiri ${left.toFixed(1)} cm · kanan ${right.toFixed(1)} cm diterapkan`, 'info');
    },
    onChangeFirstLineIndent: (indentCm) => {
      const sel = window.getSelection();
      const anchor = sel?.anchorNode;
      const targetPara = (anchor?.nodeType === 1 ? anchor : anchor?.parentElement)?.closest('[contenteditable="true"], .editable-paragraph')
        || container.querySelector('.sheet-content-editable [contenteditable="true"]');
      if (targetPara) {
        const cleanCm = Math.round(Number(indentCm || 0) * 10) / 10;
        targetPara.style.textIndent = cleanCm !== 0 ? `${cleanCm}cm` : '';
        renderWordRulers(container, Math.round(zoom * 100));
        showToast(`Inden baris pertama diatur ke ${cleanCm.toFixed(1)} cm`, 'info');
      }
    }
  });
  renderVerticalCmRuler(container.querySelector('#word-cm-vruler'), {
    paperSize: opts.paperSize || 'a4',
    orientation: opts.orientation || 'portrait',
    margins: opts.margins || { top: 2.0, bottom: 2.0 },
    zoom,
    guideHostEl,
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
      renderWordCanvas(container);
      showToast(`Margin atas ${top.toFixed(1)} cm · bawah ${bottom.toFixed(1)} cm diterapkan`, 'info');
    }
  });
  syncZoomedPaperBox({
    zoomBoxEl: container.querySelector('#word-paper-zoom-box'),
    stackEl: container.querySelector('#word-sheet-wrapper'),
    paperSize: opts.paperSize || 'a4',
    orientation: opts.orientation || 'portrait',
    zoom
  });
}

function renderWordNavPanel(container) {
  const navBody = container.querySelector('#word-nav-body');
  if (!navBody) return;
  const activeTabBtn = container.querySelector('[data-word-nav-tab].is-active');
  const mode = activeTabBtn?.dataset?.wordNavTab || 'pages';
  const query = (container.querySelector('#word-nav-search-input')?.value || '').trim().toLowerCase();
  const wrappers = [...container.querySelectorAll('.word-page-wrapper')];

  if (mode === 'pages') {
    const showKop = store.getLetterOptions().showKop !== false;
    const kopUrl = container.querySelector('#sheet-kop-image')?.src || DEFAULT_KOP_DATA_URL;
    const items = wrappers.map((w, idx) => {
      const txt = (w.querySelector('.sheet-content-editable')?.innerText || '').replace(/\s+/g, ' ').trim();
      return { w, idx, txt };
    }).filter(it => !query || it.txt.toLowerCase().includes(query) || String(it.idx + 1).includes(query));

    if (items.length === 0) {
      navBody.innerHTML = `<div class="ws-outline-empty">Tidak ada halaman yang cocok dengan "${escapeHtml(query)}".</div>`;
      return;
    }

    navBody.innerHTML = `
      <div class="ws-thumb-list">
        ${items.map(({ idx, txt }) => `
          <button type="button" class="ws-page-thumb-btn ${idx === 0 ? 'is-active' : ''}" data-word-jump-page="${idx}" title="Buka Halaman ${idx + 1}">
            <div class="ws-page-thumb-card">
              ${idx === 0 && showKop ? `
                <div class="ws-thumb-kop-bar">
                  <img src="${kopUrl}" alt="" class="ws-thumb-kop-logo" />
                  <div class="ws-thumb-kop-lines"><span></span><span></span></div>
                </div>
              ` : ''}
              ${txt
                ? `<div class="ws-thumb-snippet">${escapeHtml(txt.slice(0, 260))}</div>`
                : `<div class="ws-thumb-skeleton"><span style="width:72%"></span><span style="width:94%"></span><span style="width:84%"></span><span style="width:55%"></span></div>`}
            </div>
            <span class="ws-page-thumb-num">${idx + 1}</span>
          </button>
        `).join('')}
      </div>
    `;
    navBody.querySelectorAll('[data-word-jump-page]').forEach(btn => {
      btn.onclick = () => {
        const idx = Number(btn.dataset.wordJumpPage || 0);
        navBody.querySelectorAll('.ws-page-thumb-btn').forEach(b => b.classList.toggle('is-active', b === btn));
        wrappers[idx]?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      };
    });
  } else {
    const sheetWrap = container.querySelector('#word-sheet-wrapper');
    const outlineItems = extractDocumentOutline(sheetWrap, { pageSelector: '.sheet-content-editable' })
      .filter(it => !query || it.text.toLowerCase().includes(query));

    if (outlineItems.length === 0) {
      navBody.innerHTML = `<div class="ws-outline-empty">${query ? `Tidak ada bagian yang cocok dengan "${escapeHtml(query)}".` : 'Belum ada heading atau judul bagian terdeteksi.'}</div>`;
      return;
    }

    navBody.innerHTML = `
      <div class="ws-outline-list">
        ${outlineItems.map((it, idx) => `
          <button type="button" class="ws-outline-item lvl-${it.level}" data-word-outline-idx="${idx}" title="${escapeHtml(it.text)}">
            <span style="overflow:hidden;text-overflow:ellipsis;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;">${escapeHtml(it.text)}</span>
            <span class="ws-outline-pg">Hal ${it.pageIdx + 1}</span>
          </button>
        `).join('')}
      </div>
    `;
    navBody.querySelectorAll('[data-word-outline-idx]').forEach(btn => {
      btn.onclick = () => {
        const item = outlineItems[Number(btn.dataset.wordOutlineIdx)];
        item?.el?.scrollIntoView?.({ behavior: 'smooth', block: 'center' });
      };
    });
  }
}

/**
 * Event handler Zoom Controls (Khusus Lembar Kanvas)
 */
function bindZoomControls(container) {
  const zoomSlider = container.querySelector('#input-zoom-slider');
  const zoomLabel = container.querySelector('#label-zoom-val');
  const sheetWrapper = container.querySelector('#word-sheet-wrapper');
  const btnZoomIn = container.querySelector('#btn-zoom-in');
  const btnZoomOut = container.querySelector('#btn-zoom-out');
  const btnZoomFit = container.querySelector('#btn-zoom-fit');
  const btnZoomFitPage = container.querySelector('#word-zoom-fit-page');

  const updateZoom = (val, { fromUser = true } = {}) => {
    const clamped = Math.max(50, Math.min(150, Math.round(val)));
    sheetWrapper.style.transform = `scale(${clamped / 100})`;
    zoomSlider.value = clamped;
    zoomLabel.textContent = `${clamped}%`;
    store.setZoomLevel(clamped, { fromUser });
    renderWordRulers(container, clamped);
  };

  renderWordRulers(container, parseFloat(zoomSlider.value) || 100);

  zoomSlider.addEventListener('input', () => {
    updateZoom(parseFloat(zoomSlider.value), { fromUser: true });
  });

  btnZoomIn.addEventListener('click', () => {
    updateZoom(parseFloat(zoomSlider.value) + 10, { fromUser: true });
  });

  btnZoomOut.addEventListener('click', () => {
    updateZoom(parseFloat(zoomSlider.value) - 10, { fromUser: true });
  });

  zoomLabel?.addEventListener('click', () => {
    updateZoom(100, { fromUser: true });
  });

  btnZoomFit.addEventListener('click', () => {
    const desk = container.querySelector('#word-desk-container');
    const sheet = container.querySelector('.word-paper-sheet');
    const availableWidth = desk.clientWidth - 72;
    const sheetWidth = sheet?.offsetWidth || (210 * 3.78);
    const fitZoom = Math.round((availableWidth / sheetWidth) * 100);
    updateZoom(Math.max(50, Math.min(130, fitZoom)), { fromUser: true });
  });

  btnZoomFitPage?.addEventListener('click', () => {
    const desk = container.querySelector('#word-desk-container');
    const sheet = container.querySelector('.word-paper-sheet');
    if (!desk || !sheet) return;
    const ratioW = (desk.clientWidth - 72) / sheet.offsetWidth;
    const ratioH = (desk.clientHeight - 76) / sheet.offsetHeight;
    updateZoom(Math.max(50, Math.min(120, Math.round(Math.min(ratioW, ratioH) * 100))), { fromUser: true });
  });

  const deskEl = container.querySelector('#word-desk-container');
  const pinchHudEl = container.querySelector('#word-pinch-zoom-hud');
  if (deskEl) {
    attachCanvasPinchAndWheelZoom({
      deskEl,
      hudEl: pinchHudEl,
      minZoom: 0.5,
      maxZoom: 1.5,
      getZoom: () => (parseFloat(zoomSlider?.value) || 100) / 100,
      onZoomChange: (nextZoom) => {
        const clamped = Math.max(50, Math.min(150, Math.round(nextZoom * 100)));
        sheetWrapper.style.transform = `scale(${clamped / 100})`;
        if (zoomSlider) zoomSlider.value = String(clamped);
        if (zoomLabel) zoomLabel.textContent = `${clamped}%`;
      },
      onZoomCommit: (finalZoom) => {
        updateZoom(Math.round(finalZoom * 100), { fromUser: true });
      }
    });
  }

  let resizeRaf = null;
  const onViewportResize = () => {
    if (!sheetWrapper.isConnected) {
      window.removeEventListener('resize', onViewportResize);
      return;
    }
    if (store.getState().zoomUserAdjusted) return;
    if (resizeRaf) cancelAnimationFrame(resizeRaf);
    resizeRaf = requestAnimationFrame(() => {
      const nextIdeal = computeDefaultDesktopZoom();
      if (Math.round(parseFloat(zoomSlider.value)) !== nextIdeal) {
        updateZoom(nextIdeal, { fromUser: false });
      }
    });
  };
  window.addEventListener('resize', onViewportResize);
}

/**
 * Event handler Gudang Kop Surat (Kop Gallery)
 */
function bindKopGalleryModal(container) {
  const modal = container.querySelector('#modal-kop-gallery');
  const btnOpen = container.querySelector('#btn-open-kop-gallery');
  const btnCloseHeader = container.querySelector('#btn-close-kop-modal');
  const btnCloseFooter = container.querySelector('#btn-close-kop-modal-footer');
  const cardsContainer = container.querySelector('#kop-gallery-cards-container');
  const triggerUploadBtn = container.querySelector('#btn-trigger-upload-modal');
  const uploadInput = container.querySelector('#input-modal-upload-kop');

  const renderGalleryCards = () => {
    const gallery = store.getKopGallery();
    const currentKopUrl = container.querySelector('#sheet-kop-image')?.src;

    cardsContainer.innerHTML = gallery.map(item => {
      const isCurrentlyActive = item.dataUrl === currentKopUrl;
      return `
        <div class="card" style="border: 2px solid ${isCurrentlyActive ? 'var(--primary)' : 'var(--border)'}; border-radius: 6px; padding: 12px; background: white; transition: all 0.15s;">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 8px;">
            <div style="display: flex; align-items: center; gap: 8px;">
              <span style="background: #e2e8f0; color: #334155; font-size: 10px; font-weight: 700; padding: 2px 6px; border-radius: 4px;">${escapeHtml(item.category || 'Umum')}</span>
              <strong style="font-size: 13.5px; color: var(--dark);">${escapeHtml(item.name)}</strong>
              ${isCurrentlyActive ? '<span style="background: #dcfce7; color: #166534; font-size: 10.5px; font-weight: 600; padding: 1px 6px; border-radius: 4px;">✓ Digunakan di Lembar</span>' : ''}
            </div>
            <div style="display: flex; gap: 6px;">
              <button class="btn btn-sm ${isCurrentlyActive ? 'btn-success' : 'btn-primary'} btn-select-kop-item" data-id="${item.id}">
                ${isCurrentlyActive ? '✓ Sudah Aktif' : 'Terapkan Kop Ini'}
              </button>
              ${!item.isDefault ? `
                <button class="btn btn-sm btn-danger btn-delete-kop-item" data-id="${item.id}">🗑</button>
              ` : ''}
            </div>
          </div>

          <!-- Pratinjau Banner Kop -->
          <div style="border: 1px solid #e2e8f0; border-radius: 4px; overflow: hidden; background: #fafafa; padding: 6px;">
            <img src="${item.dataUrl}" alt="${escapeHtml(item.name)}" style="width: 100%; height: auto; max-height: 85px; object-fit: contain; display: block;">
          </div>
          <p style="font-size: 11.5px; color: var(--text-muted); margin-top: 6px;">${escapeHtml(item.description || '')}</p>
        </div>
      `;
    }).join('');

    // Bind event tombol terapkan
    cardsContainer.querySelectorAll('.btn-select-kop-item').forEach(btn => {
      btn.addEventListener('click', () => {
        const id = btn.dataset.id;
        store.applyKopFromGallery(id);
        const kop = store.getKopGallery().find(k => k.id === id);
        if (kop) {
          const kopImg = container.querySelector('#sheet-kop-image');
          kopImg.src = kop.dataUrl;
          container.querySelector('#sheet-kop-container').classList.remove('hidden');
          showToast(`Kop surat diubah ke: ${kop.name}`, 'success');
          scheduleSync(container);
        }
        modal.classList.add('hidden');
      });
    });

    // Bind event hapus
    cardsContainer.querySelectorAll('.btn-delete-kop-item').forEach(btn => {
      btn.addEventListener('click', () => {
        const id = btn.dataset.id;
        if (confirm('Hapus kop surat ini dari galeri tersimpan?')) {
          store.removeKopGalleryEntry(id);
          showToast('Kop dihapus dari galeri.', 'info');
          renderGalleryCards();
        }
      });
    });
  };

  btnOpen.addEventListener('click', () => {
    renderGalleryCards();
    modal.classList.remove('hidden');
  });

  const closeModal = () => modal.classList.add('hidden');
  btnCloseHeader.addEventListener('click', closeModal);
  btnCloseFooter.addEventListener('click', closeModal);

  // Upload baru ke galeri
  triggerUploadBtn.addEventListener('click', () => uploadInput.click());
  uploadInput.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (!file) return;

    if (file.size > 3 * 1024 * 1024) {
      showToast('Ukuran gambar kop melebihi 3 MB.', 'error');
      return;
    }

    const reader = new FileReader();
    reader.onload = (ev) => {
      const dataUrl = ev.target.result;
      const customName = prompt('Beri nama kop surat baru ini:', file.name.replace(/\.[^.]+$/, '')) || 'Kop Sekolah Baru';

      store.addKopGalleryEntry({
        name: customName,
        dataUrl,
        category: 'Kustom Pengguna'
      });

      showToast(`Kop "${customName}" berhasil ditambahkan ke galeri!`, 'success');
      renderGalleryCards();
    };
    reader.readAsDataURL(file);
  });
}

/**
 * Event handler Modal Pengaturan Dokumen Lengkap (Ukuran, Orientasi, Margin, Font, Kop)
 */
function bindDocSettingsModal(container) {
  const modal = container.querySelector('#modal-doc-settings');
  const btnOpen = container.querySelector('#btn-open-doc-settings');
  const btnClose = container.querySelector('#btn-close-settings-modal');
  const btnCancel = container.querySelector('#btn-cancel-doc-settings');
  const btnSave = container.querySelector('#btn-save-doc-settings');

  if (!modal) return;

  const closeModal = () => modal.classList.add('hidden');
  const openModal = () => modal.classList.remove('hidden');

  if (btnOpen) btnOpen.addEventListener('click', openModal);
  if (btnClose) btnClose.addEventListener('click', closeModal);
  if (btnCancel) btnCancel.addEventListener('click', closeModal);

  // Preset Margin Buttons di dalam Modal
  modal.querySelectorAll('.btn-modal-preset-margin').forEach(btn => {
    btn.addEventListener('click', () => {
      modal.querySelector('#modal-set-m-top').value = btn.dataset.top;
      modal.querySelector('#modal-set-m-bottom').value = btn.dataset.bottom;
      modal.querySelector('#modal-set-m-left').value = btn.dataset.left;
      modal.querySelector('#modal-set-m-right').value = btn.dataset.right;
    });
  });

  // Tombol Simpan Pengaturan
  if (btnSave) {
    btnSave.addEventListener('click', () => {
      const paperSize = modal.querySelector('#modal-set-paper-size').value;
      const orientation = modal.querySelector('#modal-set-orientation').value;
      const top = parseFloat(modal.querySelector('#modal-set-m-top').value) || 2.0;
      const bottom = parseFloat(modal.querySelector('#modal-set-m-bottom').value) || 2.0;
      const left = parseFloat(modal.querySelector('#modal-set-m-left').value) || 2.5;
      const right = parseFloat(modal.querySelector('#modal-set-m-right').value) || 2.0;
      const fontFamily = modal.querySelector('#modal-set-font-family').value;
      const fontSize = modal.querySelector('#modal-set-font-size').value;
      const lineSpacing = modal.querySelector('#modal-set-line-spacing').value;
      const paragraphSpacing = modal.querySelector('#modal-set-para-spacing')?.value || '6';
      const showKop = modal.querySelector('#modal-set-show-kop').checked;
      const pageNumbering = {
        enabled: Boolean(modal.querySelector('#modal-set-pn-enabled')?.checked),
        position: modal.querySelector('#modal-set-pn-pos')?.value || 'bottom-center',
        format: modal.querySelector('#modal-set-pn-fmt')?.value || 'decimal',
        startAt: Math.max(1, parseInt(modal.querySelector('#modal-set-pn-start')?.value || '1', 10) || 1)
      };

      const headerFooter = {
        headerText: modal.querySelector('#modal-set-hf-header-text')?.value || '',
        headerAlign: modal.querySelector('#modal-set-hf-header-align')?.value || 'right',
        footerText: modal.querySelector('#modal-set-hf-footer-text')?.value || '',
        footerAlign: modal.querySelector('#modal-set-hf-footer-align')?.value || 'left',
        showOnFirstPage: Boolean(modal.querySelector('#modal-set-hf-first-page')?.checked)
      };
      const watermark = {
        enabled: Boolean(modal.querySelector('#modal-set-wm-enabled')?.checked),
        text: modal.querySelector('#modal-set-wm-text')?.value || 'DRAFT',
        color: modal.querySelector('#modal-set-wm-color')?.value || '#94A3B8',
        opacity: Number(modal.querySelector('#modal-set-wm-opacity')?.value || 0.16)
      };

      store.updateLetterOptions({
        paperSize,
        orientation,
        margins: { top, bottom, left, right },
        fontFamily,
        fontSize,
        lineSpacing,
        paragraphSpacing,
        pageNumbering,
        headerFooter,
        watermark,
        showKop
      });
      syncGlobalPrintPageStyle(store.getLetterOptions());

      closeModal();
      showToast('✓ Pengaturan format, tipografi & nomor halaman berhasil diterapkan!', 'success');
      renderWordCanvas(container);
    });
  }
}

/**
 * Memicu proses perapihan dokumen yang berantakan dengan AI
 */
async function triggerAiDocumentPolishing(container) {
  const activeDocx = store.getState().activeUploadedDocx;
  const currentDoc = store.getState().document;

  let textToPolish = '';
  if (activeDocx && activeDocx.paragraphs) {
    textToPolish = activeDocx.paragraphs.map(p => p.currentText || p.originalText).filter(Boolean).join('\n\n');
  } else if (currentDoc) {
    const title = currentDoc.metadata?.title || currentDoc.blocks?.find(b => b.type === 'letterTitle')?.title || '';
    const nomor = currentDoc.metadata?.nomorSurat || currentDoc.blocks?.find(b => b.type === 'letterTitle')?.nomor || '';
    const paras = (currentDoc.blocks || [])
      .filter(b => b.type === 'paragraph')
      .map(b => b.runs ? b.runs.map(r => r.text).join('') : (b.text || ''))
      .filter(Boolean)
      .join('\n\n');
    const tableRows = (currentDoc.blocks || [])
      .find(b => b.type === 'identityTable')
      ?.rows?.map(r => `${r.label}: ${r.value}`)
      .join('\n') || '';
    textToPolish = `${title}\n${nomor}\n\n${paras}\n\n${tableRows}`;
  }

  if (!textToPolish || textToPolish.trim().length < 10) {
    showToast('Dokumen masih kosong atau terlalu pendek untuk dirapihkan oleh AI.', 'warning');
    return;
  }

  showToast('✨ AI sedang menganalisis & menata ulang dokumen ke format dinas baku...', 'info');

  try {
    const polishedDoc = await polishMessyDocumentWithAi(textToPolish, {
      schoolProfile: store.getSchoolProfile(),
      paperSize: store.getLetterOptions().paperSize,
      margins: store.getLetterOptions().margins,
      preferredApiId: store.getState().activeApiId
    });

    store.clearActiveUploadedDocx();
    store.setState({ document: polishedDoc }, true);
    showToast('✓ Berhasil! Dokumen yang berantakan telah dirapihkan oleh AI ke standar resmi.', 'success');
    renderWordCanvas(container);
  } catch (err) {
    showToast(`❌ Gagal merapihkan dokumen dengan AI: ${err.message}`, 'error');
  }
}

/**
 * Event handler AI Copilot
 */
function bindCopilotDrawer(container) {
  const promptInput = container.querySelector('#copilot-prompt-input');
  const btnRun = container.querySelector('#btn-run-copilot');
  const btnEditOpen = container.querySelector('#btn-edit-open-copilot');
  const statusArea = container.querySelector('#copilot-status');
  const statusText = container.querySelector('#copilot-status-text');
  const statusTip = container.querySelector('#copilot-status-tip');
  const btnCancel = container.querySelector('#btn-cancel-copilot');
  const modelSelect = container.querySelector('#select-copilot-model');
  const linkVault = container.querySelector('#link-open-vault-from-copilot');

  // Quick AI Edit Bar di atas lembar kerja
  const quickEditInput = container.querySelector('#input-quick-ai-edit');
  const btnRunQuickEdit = container.querySelector('#btn-run-quick-ai-edit');
  const quickEditStatus = container.querySelector('#quick-ai-edit-status');
  const quickEditStatusText = container.querySelector('#quick-ai-edit-status-text');

  container.querySelectorAll('[data-switch-doc-unit]').forEach(unitBtn => {
    unitBtn.addEventListener('click', () => {
      const nextUnit = unitBtn.dataset.switchDocUnit === 'smp' ? 'smp' : 'smk';
      const st = store.getState();
      const targetSchool = resolveSchoolProfileForUnit(nextUnit, st.schoolProfile, st.kopGallery || []);
      const curDoc = buildModelFromCanvas(container);
      const adaptedDoc = adaptDocumentModelForUnit(curDoc, nextUnit, {
        activeSchoolProfile: st.schoolProfile,
        kopGallery: st.kopGallery || []
      });
      let nextUpload = st.activeUploadedDocx ? JSON.parse(JSON.stringify(st.activeUploadedDocx)) : null;
      if (nextUpload) {
        nextUpload.targetUnitId = nextUnit;
        nextUpload.targetSchoolProfile = targetSchool;
        if (nextUpload.parsedMeta) {
          nextUpload.parsedMeta = {
            ...nextUpload.parsedMeta,
            title: adaptTextForSchoolUnit(nextUpload.parsedMeta.title || '', nextUnit),
            nomor: adaptTextForSchoolUnit(nextUpload.parsedMeta.nomor || '', nextUnit),
            signer: targetSchool.principalName
          };
        }
        if (st.activeUploadedDocx?.rawBytes) {
          nextUpload.rawBytes = st.activeUploadedDocx.rawBytes;
        }
      }
      store.setState({
        document: adaptedDoc,
        ...(nextUpload ? { activeUploadedDocx: nextUpload } : {})
      }, true);
      renderWordCanvas(container);
      showToast(`Kop, nomor & Kepsek surat diubah ke ${nextUnit === 'smp' ? 'SMP IT Al-Hawari - Cibiuk (Yangyang Budiman, S.Pd.)' : 'SMK IT Al-Hawari (Dian Nurhamdani, S.Pd.)'}.`, 'success');
    });
  });

  let copilotAbortController = null;

  const executePromptEditOnOpenDoc = async (instructionText, fromQuickBar = false) => {
    const cleanInstruction = String(instructionText || '').trim();
    if (!cleanInstruction) {
      showToast('Ketik instruksi penambahan atau perbaikan terlebih dahulu.', 'warning');
      return;
    }

    const selectedApiId = modelSelect ? modelSelect.value : store.getState().activeApiId;
    const vault = store.getApiVault();
    const activeEntry = vault.find(v => v.id === selectedApiId) || store.getActiveApi();
    const modelLabel = activeEntry?.label || activeEntry?.model || 'AI';

    copilotAbortController = new AbortController();
    if (btnRun) btnRun.disabled = true;
    if (btnEditOpen) btnEditOpen.disabled = true;
    if (btnRunQuickEdit) btnRunQuickEdit.disabled = true;

    if (fromQuickBar && quickEditStatus) {
      quickEditStatus.classList.remove('hidden');
      if (quickEditStatusText) quickEditStatusText.textContent = `Menerapkan instruksi edit dengan ${modelLabel}...`;
    } else if (statusArea) {
      statusArea.classList.remove('hidden');
      if (statusText) statusText.textContent = `Mengedit dokumen terbuka (${modelLabel})...`;
    }

    try {
      const state = store.getState();
      const hasDomCanvas = Boolean(container.querySelector('#editable-doc-title') || container.querySelector('#sheet-dynamic-blocks'));
      const currentDocModel = hasDomCanvas
        ? buildModelFromCanvas(container)
        : JSON.parse(JSON.stringify(state.document || buildModelFromCanvas(container)));
      const allowLayoutRestructure = shouldAllowLayoutRestructure(cleanInstruction);
      const hasExistingContent = !currentDocModel.isBlankDraft && (currentDocModel.blocks || []).some(
        (b) => b && (b.type === 'table' || b.type === 'identityTable' || (b.type === 'paragraph' && String(b.text || b.runs?.map(r => r.text).join('') || '').trim()))
      );

      if (hasExistingContent) {
        const curOpts = normalizePageSetupOptions(store.getLetterOptions());
        const indexObj = buildSurgicalIndexFromDocModel(currentDocModel, { letterOptions: curOpts });
        const effectiveDocSchool = store.getEffectiveSchoolForDocument(currentDocModel);
        const explicitSwitchUnit = detectTargetUnitFromText(cleanInstruction, null);
        const editedData = await editDocumentWithAi(indexObj.snapshot, cleanInstruction, {
          schoolProfile: effectiveDocSchool,
          preferredApiId: selectedApiId,
          allowLayoutRestructure,
          signal: copilotAbortController.signal
        });

        const patchResult = applySurgicalPatchesToDocModel(currentDocModel, editedData, {
          allowLayoutRestructure,
          letterOptions: curOpts
        });
        if (patchResult.pageSetupUpdates) {
          store.updateLetterOptions(patchResult.pageSetupUpdates);
          syncGlobalPrintPageStyle(store.getLetterOptions());
        }
        if (patchResult.mode === 'restructure_needed') {
          const fallbackSnap = extractCanvasSnapshot(container);
          applyEditedResultToCanvas(container, { ...editedData, ...(explicitSwitchUnit ? { _targetUnitId: explicitSwitchUnit } : {}) }, fallbackSnap);
        } else {
          let patchedDoc = {
            ...patchResult.docModel,
            ...(state.document?.verification ? { verification: state.document.verification } : {}),
            ...(state.document?.qrPlacement ? { qrPlacement: state.document.qrPlacement } : {})
          };
          if (explicitSwitchUnit) {
            patchedDoc = adaptDocumentModelForUnit(patchedDoc, explicitSwitchUnit, {
              activeSchoolProfile: state.schoolProfile,
              kopGallery: state.kopGallery || []
            });
          }
          store.clearActiveUploadedDocx();
          store.setState({ document: patchedDoc, docxViewMode: 'canvas' }, true);
          renderWordCanvas(container);
        }

        const baseNote = editedData.summaryOfChanges || 'Instruksi penambahan/perbaikan berhasil diterapkan!';
        const changeNote = patchResult.appliedCount > 0 && patchResult.mode !== 'restructure_needed'
          ? `${baseNote} (${patchResult.appliedCount} bagian diperbarui, tata letak & tabel tetap terjaga)`
          : baseNote;
        showToast(`✓ ${changeNote}`, 'success');
      } else {
        const currentSnapshot = extractCanvasSnapshot(container);
        const explicitTargetUnit = detectTargetUnitFromText(cleanInstruction, null);
        const targetQuickSchool = explicitTargetUnit
          ? resolveSchoolProfileForUnit(explicitTargetUnit, state.schoolProfile, state.kopGallery || [])
          : store.getEffectiveSchoolForDocument();
        const editedData = await editDocumentWithAi(currentSnapshot, cleanInstruction, {
          schoolProfile: targetQuickSchool,
          preferredApiId: selectedApiId,
          allowLayoutRestructure,
          signal: copilotAbortController.signal
        });

        applyEditedResultToCanvas(container, { ...editedData, ...(explicitTargetUnit ? { _targetUnitId: explicitTargetUnit } : {}) }, currentSnapshot);
        const changeNote = editedData.summaryOfChanges || 'Instruksi penambahan/perbaikan berhasil diterapkan!';
        showToast(`✓ ${changeNote}`, 'success');
      }
      if (fromQuickBar && quickEditInput) {
        quickEditInput.value = '';
      }
    } catch (err) {
      if (!copilotAbortController?.signal?.aborted) {
        showToast(`Gagal mengedit dokumen: ${err.message}`, 'error');
      }
    } finally {
      copilotAbortController = null;
      if (btnRun) btnRun.disabled = false;
      if (btnEditOpen) btnEditOpen.disabled = false;
      if (btnRunQuickEdit) btnRunQuickEdit.disabled = false;
      if (quickEditStatus) quickEditStatus.classList.add('hidden');
      if (statusArea) statusArea.classList.add('hidden');
    }
  };

  if (btnRunQuickEdit && quickEditInput) {
    btnRunQuickEdit.addEventListener('click', () => {
      executePromptEditOnOpenDoc(quickEditInput.value, true);
    });
    quickEditInput.addEventListener('keydown', (e) => {
      if (e.isComposing) return;
      if (e.key === 'Enter') {
        e.preventDefault();
        e.stopPropagation();
        executePromptEditOnOpenDoc(quickEditInput.value, true);
      }
    });
  }

  container.querySelectorAll('.quick-ai-chip').forEach(chip => {
    chip.addEventListener('click', () => {
      if (quickEditInput) {
        quickEditInput.value = chip.dataset.edit || '';
        quickEditInput.focus();
      }
    });
  });

  if (btnEditOpen) {
    btnEditOpen.addEventListener('click', () => {
      executePromptEditOnOpenDoc(promptInput.value, false);
    });
  }

  // Banner Feedback Revisi Kepala Sekolah (bila dibuka dari Antrean ACC ditolak)
  const wcRevBanner = container.querySelector('#wc-kepsek-revision-banner');
  if (wcRevBanner) {
    const rev = store.getPendingKepsekRevision();
    if (rev) {
      wcRevBanner.classList.remove('hidden');
      wcRevBanner.innerHTML = `
        <div class="smart-rev-head">
          <div>
            <span class="status-chip status-chip-red" style="font-size:10.5px;">📝 Catatan Revisi Kepala Sekolah</span>
            <strong style="margin-left:6px; font-size:13px; color:#0f172a;">${escapeHtml(rev.title || 'Surat')} (${escapeHtml(rev.nomorSurat || '-')})</strong>
          </div>
          <button type="button" class="smart-tbl-btn" id="wc-rev-dismiss">✕ Tutup</button>
        </div>
        <div class="smart-rev-reason">"${escapeHtml(rev.reason || 'Perlu revisi sebelum ACC QR.')}"</div>
        <div class="smart-rev-actions">
          <button type="button" class="btn btn-sm btn-primary" id="wc-rev-auto-ai">🤖 Perbaiki Otomatis Sesuai Catatan (AI Surgical)</button>
          <button type="button" class="btn btn-sm btn-success" id="wc-rev-resubmit-acc">📨 Kirim Ajukan Ulang ACC Ini</button>
        </div>
      `;
      wcRevBanner.querySelector('#wc-rev-dismiss').onclick = () => {
        store.clearPendingKepsekRevision();
        wcRevBanner.classList.add('hidden');
      };
      const runWcRevFix = () => executePromptEditOnOpenDoc(
        `Lakukan perbaikan bedah (surgical) sesuai catatan revisi Kepala Sekolah berikut TANPA merombak tata letak atau tabel dokumen: "${rev.reason}".`,
        true
      );
      wcRevBanner.querySelector('#wc-rev-auto-ai').onclick = runWcRevFix;
      wcRevBanner.querySelector('#wc-rev-resubmit-acc').onclick = async (e) => {
        const btn = e.currentTarget;
        btn.disabled = true;
        btn.textContent = 'Mengirim ACC Ulang...';
        try {
          const liveModel = buildModelFromCanvas(container);
          const titleB = (liveModel.blocks || []).find(b => b.type === 'letterTitle');
          const res = await requestAccCloud({
            outgoingId: rev.outgoingId,
            signerRole: rev.signerRole || 'kepala_sekolah',
            requestNote: `Sudah direvisi sesuai catatan Kepsek: ${rev.reason}`.slice(0, 200),
            title: titleB?.title || liveModel.meta?.title || rev.title,
            documentSnapshot: liveModel
          });
          if (!res.ok || !res.item) throw new Error(res.error || 'Gagal mengajukan ulang ACC.');
          store.upsertOutgoingLetterFromCloud(res.item);
          if (res.syncRev) setLastKnownSyncRev(res.syncRev);
          store.clearPendingKepsekRevision();
          wcRevBanner.classList.add('hidden');
          showToast('📨 Surat hasil revisi berhasil diajukan ulang ke Antrean ACC Kepala Sekolah!', 'success');
        } catch (err) {
          btn.disabled = false;
          btn.textContent = '📨 Kirim Ajukan Ulang ACC Ini';
          showToast(err.message, 'error');
        }
      };
      if (rev.autoRunAi) {
        store.setPendingKepsekRevision({ ...rev, autoRunAi: false });
        setTimeout(() => runWcRevFix(), 180);
      }
    }
  }

  // Pasang Antarmuka AI Copilot Enterprise (Terpadu dengan AI Asisten & Floating Toolbar)
  const copilotDrawerEl = container.querySelector('#copilot-drawer');
  let wordCopilotCtrl = null;
  if (copilotDrawerEl) {
    wordCopilotCtrl = mountCompactChatDrawer(copilotDrawerEl, {
      editorKind: 'canvas',
      title: 'AI Copilot',
      getSnapshot: () => {
        const hasDomCanvas = Boolean(container.querySelector('#editable-doc-title') || container.querySelector('#sheet-dynamic-blocks'));
        const curDoc = hasDomCanvas ? buildModelFromCanvas(container) : store.getState().document;
        const hasExisting = curDoc && !curDoc.isBlankDraft && (curDoc.blocks || []).some(
          b => b && (b.type === 'table' || b.type === 'identityTable' || b.type === 'list' || (b.type === 'paragraph' && String(b.text || b.runs?.map(r => r.text).join('') || '').trim()))
        );
        if (!hasExisting) return null;
        return buildSurgicalIndexFromDocModel(curDoc, { letterOptions: store.getLetterOptions() }).snapshot;
      },
      getSelectedText: () => {
        const sel = window.getSelection();
        if (!sel || sel.isCollapsed) return '';
        return sel.toString().trim();
      },
      onApplyCreateDraft: (draft, unitCtx = {}) => {
        const prevDoc = store.getState().document ? JSON.parse(JSON.stringify(store.getState().document)) : null;
        const prevOpts = store.getLetterOptions();
        const mergedDraft = {
          ...draft,
          ...(unitCtx.targetUnitId && !draft?._targetUnitId ? { _targetUnitId: unitCtx.targetUnitId } : {}),
          ...(unitCtx.schoolProfile && !draft?._targetSchoolProfile ? { _targetSchoolProfile: unitCtx.schoolProfile } : {})
        };
        store.setActiveVaultId(null, 'standard');
        store.clearActiveUploadedDocx();
        if (!container.querySelector('#editable-doc-title') || !container.querySelector('#sheet-dynamic-blocks')) {
          store.setState({ docxViewMode: 'canvas' }, false);
          renderWordCanvas(container);
        }
        applyAiResultToCanvas(container, mergedDraft);
        updateWordVaultBadge(container);
        return {
          appliedCount: 1,
          changes: [{ targetLabel: 'Surat Baru', before: '-', after: draft?.letterTitle || 'Draf diterapkan ke Lembar Kerja' }],
          warnings: [],
          undoBackup: { workspace: 'canvas', prevDocument: prevDoc, prevOpts }
        };
      },
      onApplySurgicalEdit: (editPlan, userInstruction, unitCtx = {}) => {
        const stateNow = store.getState();
        const hasDomCanvas = Boolean(container.querySelector('#editable-doc-title') || container.querySelector('#sheet-dynamic-blocks'));
        const curDoc = hasDomCanvas ? buildModelFromCanvas(container) : JSON.parse(JSON.stringify(stateNow.document || buildModelFromCanvas(container)));
        const prevDoc = JSON.parse(JSON.stringify(curDoc));
        const prevOpts = store.getLetterOptions();
        const allowLayoutRestructure = shouldAllowLayoutRestructure(userInstruction || '');
        const explicitSwitchUnit = detectTargetUnitFromText(userInstruction || '', null);
        const targetUnit = explicitSwitchUnit || unitCtx.targetUnitId || curDoc?.targetUnitId || '';
        const patchResult = applySurgicalPatchesToDocModel(curDoc, editPlan, {
          allowLayoutRestructure,
          letterOptions: prevOpts
        });
        if (patchResult.pageSetupUpdates) {
          store.updateLetterOptions(patchResult.pageSetupUpdates);
          syncGlobalPrintPageStyle(store.getLetterOptions());
        }
        if (patchResult.mode === 'restructure_needed') {
          const fallbackSnap = extractCanvasSnapshot(container);
          applyEditedResultToCanvas(container, { ...editPlan, ...(targetUnit ? { _targetUnitId: targetUnit } : {}) }, fallbackSnap);
          return {
            appliedCount: 1,
            changes: [{ targetLabel: 'Dokumen Lengkap', before: 'Struktur lama', after: editPlan?.summaryOfChanges || 'Diperbarui' }],
            warnings: patchResult.warnings || [],
            undoBackup: { workspace: 'canvas', prevDocument: prevDoc, prevOpts }
          };
        }
        if ((patchResult.appliedCount || 0) === 0 && !patchResult.pageSetupUpdates) {
          return {
            appliedCount: 0,
            changes: [],
            warnings: patchResult.warnings || [],
            undoBackup: null
          };
        }
        let patchedDoc = {
          ...patchResult.docModel,
          ...(stateNow.document?.verification ? { verification: stateNow.document.verification } : {}),
          ...(stateNow.document?.qrPlacement ? { qrPlacement: stateNow.document.qrPlacement } : {})
        };
        if (explicitSwitchUnit) {
          patchedDoc = adaptDocumentModelForUnit(patchedDoc, explicitSwitchUnit, {
            activeSchoolProfile: stateNow.schoolProfile,
            kopGallery: stateNow.kopGallery || []
          });
        }
        store.clearActiveUploadedDocx();
        store.setState({ document: patchedDoc, docxViewMode: 'canvas' }, true);
        renderWordCanvas(container);
        return {
          appliedCount: patchResult.appliedCount || (patchResult.changes || []).length || 1,
          changes: patchResult.changes || [],
          warnings: patchResult.warnings || [],
          undoBackup: { workspace: 'canvas', prevDocument: prevDoc, prevOpts }
        };
      },
      onUndoAction: (backup) => {
        if (backup?.prevOpts) {
          store.updateLetterOptions(backup.prevOpts);
          syncGlobalPrintPageStyle(store.getLetterOptions());
        }
        if (backup?.prevDocument) {
          store.setState({ document: backup.prevDocument, docxViewMode: 'canvas' }, true);
          renderWordCanvas(container);
        }
      },
      onQuickAction: (act) => {
        if (act === 'polish') {
          triggerAiDocumentPolishing(container);
        } else if (act === 'puebi') {
          executePromptEditOnOpenDoc('Perbaiki seluruh kata, imbuhan, tanda baca, dan kalimat surat ini ke standar resmi kedinasan PUEBI tanpa mengubah substansi maupun rincian tabel.', true);
        } else if (act === 'today') {
          const sigDateEl = container.querySelector('#editable-sig-date');
          if (sigDateEl) {
            const city = store.getState().schoolProfile?.city || 'Garut';
            const todayFormatted = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
            sigDateEl.innerText = `${city}, ${todayFormatted}`;
            showToast('Tanggal surat diperbarui ke hari ini.', 'success');
            scheduleSync(container);
          }
        }
      },
      onClose: () => {
        copilotDrawerEl.classList.add('hidden');
        container.querySelector('#word-copilot-resizer')?.classList.add('hidden');
        isCopilotOpenState = false;
        container.querySelector('#btn-toggle-copilot')?.classList.remove('active', 'is-active');
      },
      onOpenVault: () => {
        document.querySelector('.nav-tab[data-tab="vault"]')?.click();
      }
    });
  }

  // =========================================================================
  // ENTERPRISE SHELL INTERACTIONS (RIBBON TABS, COLLAPSE, NAV, RESIZERS, FLOATING BAR)
  // =========================================================================
  const wsRoot = container.querySelector('#word-workspace-root');
  const ribbonShell = container.querySelector('#word-ribbon-shell');
  const btnCollapseRibbon = container.querySelector('#word-btn-collapse-ribbon');
  const navPanel = container.querySelector('#word-nav-panel');
  const navResizer = container.querySelector('#word-nav-resizer');
  const navReopenRail = container.querySelector('#word-nav-reopen-rail');
  const btnToggleNav = container.querySelector('#word-btn-toggle-nav');
  const copilotResizerEl = container.querySelector('#word-copilot-resizer');

  // Contextual Ribbon Tab Switch
  container.querySelectorAll('[data-word-ribbon-tab]').forEach(tabBtn => {
    tabBtn.addEventListener('click', () => {
      closeAllFixedRibbonPopovers();
      const targetKey = tabBtn.dataset.wordRibbonTab || 'home';
      container.querySelectorAll('[data-word-ribbon-tab]').forEach(b => {
        const active = b.dataset.wordRibbonTab === targetKey;
        b.classList.toggle('is-active', active);
        b.setAttribute('aria-selected', active ? 'true' : 'false');
      });
      container.querySelectorAll('[data-word-ribbon-panel]').forEach(p => {
        p.classList.toggle('is-active', p.dataset.wordRibbonPanel === targetKey);
      });
      if (ribbonShell?.classList.contains('is-collapsed')) {
        ribbonShell.classList.remove('is-collapsed');
        saveRibbonCollapsed(false);
        if (btnCollapseRibbon) btnCollapseRibbon.innerHTML = ICON_CHEVRON_UP;
      }
    });
  });

  // Quick Proxy Insert buttons on Beranda tab
  container.querySelectorAll('[data-word-proxy]').forEach(btn => {
    btn.addEventListener('mousedown', e => e.preventDefault());
    btn.addEventListener('click', () => {
      container.querySelector(btn.dataset.wordProxy)?.click();
    });
  });

  // Collapse / Expand Ribbon
  btnCollapseRibbon?.addEventListener('click', () => {
    const collapsed = ribbonShell?.classList.toggle('is-collapsed');
    saveRibbonCollapsed(Boolean(collapsed));
    btnCollapseRibbon.innerHTML = collapsed ? ICON_CHEVRON_DOWN : ICON_CHEVRON_UP;
  });

  // Clipboard Cut / Copy / Paste
  container.querySelector('#word-btn-cut')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#word-btn-cut')?.addEventListener('click', () => document.execCommand('cut'));
  container.querySelector('#word-btn-copy')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#word-btn-copy')?.addEventListener('click', () => document.execCommand('copy'));
  container.querySelector('#word-btn-paste')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#word-btn-paste')?.addEventListener('click', async () => {
    try {
      const txt = await navigator.clipboard.readText();
      if (txt) {
        document.execCommand('insertText', false, txt);
        scheduleSync(container);
        return;
      }
    } catch {}
    showToast('Gunakan Ctrl+V pada area dokumen untuk menempel isi clipboard.', 'info');
  });

  // Paragraph Borders toggle
  container.querySelector('#word-btn-para-borders')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#word-btn-para-borders')?.addEventListener('click', () => {
    const sel = window.getSelection();
    const anchor = sel?.anchorNode?.nodeType === 1 ? sel.anchorNode : sel?.anchorNode?.parentElement;
    const block = anchor?.closest?.('.editable-field, p, div[contenteditable="true"]');
    if (!block || !container.contains(block)) {
      showToast('Klik dulu paragraf di kertas yang ingin diberi garis tepi.', 'info');
      return;
    }
    const hasBorder = Boolean(block.style.border && block.style.border !== 'none');
    block.style.border = hasBorder ? '' : '1px solid #334155';
    block.style.padding = hasBorder ? '' : '6px 10px';
    scheduleSync(container);
  });

  // Styles Gallery
  container.querySelectorAll('[data-word-style]').forEach(card => {
    card.addEventListener('mousedown', e => e.preventDefault());
    card.addEventListener('click', () => {
      const tagVal = card.dataset.wordStyle || 'p';
      container.querySelectorAll('[data-word-style]').forEach(c => c.classList.toggle('is-active', c === card));
      document.execCommand('formatBlock', false, `<${tagVal}>`);
      scheduleSync(container);
      renderWordNavPanel(container);
    });
  });

  // Insert Link, Header/Footer, Page Background, Export DOCX
  container.querySelector('#word-btn-insert-link')?.addEventListener('mousedown', e => e.preventDefault());
  container.querySelector('#word-btn-insert-link')?.addEventListener('click', () => {
    const url = prompt('Masukkan alamat tautan (URL):');
    if (!url || !url.trim()) return;
    const safeUrl = /^https?:\/\//i.test(url.trim()) ? url.trim() : `https://${url.trim()}`;
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      const range = sel.getRangeAt(0);
      const a = document.createElement('a');
      a.href = safeUrl;
      a.target = '_blank';
      a.rel = 'noopener noreferrer';
      if (!sel.isCollapsed) {
        a.appendChild(range.extractContents());
      } else {
        a.textContent = safeUrl;
      }
      range.insertNode(a);
    }
    scheduleSync(container);
  });

  container.querySelector('#word-btn-header-footer')?.addEventListener('click', () => {
    container.querySelector('#btn-open-doc-settings')?.click();
  });

  container.querySelector('#word-page-bg-select')?.addEventListener('change', (e) => {
    const color = e.target.value || '#FFFFFF';
    container.querySelectorAll('.word-paper-sheet').forEach(sh => {
      sh.style.backgroundColor = color;
    });
  });

  container.querySelector('#word-btn-export-docx')?.addEventListener('click', () => {
    triggerWordCanvasDownloadWithChoice(container);
  });

  // Contextual Inline Insert Menu (pengganti deretan tombol placeholder)
  container.querySelectorAll('[data-toggle-inline-insert]').forEach(btn => {
    const menu = btn.parentElement?.querySelector('[data-inline-insert-menu]');
    btn.addEventListener('click', (e) => {
      e.stopPropagation();
      if (menu) toggleFixedRibbonPopover(btn, menu);
    });
    menu?.querySelectorAll('button').forEach(item => {
      item.addEventListener('click', () => closeFixedRibbonPopover(menu));
    });
  });

  // Left Navigation Panel Show/Hide & Resize
  function setWordNavVisible(show) {
    const vis = Boolean(show);
    navPanel?.classList.toggle('hidden', !vis);
    navResizer?.classList.toggle('hidden', !vis);
    navReopenRail?.classList.toggle('hidden', vis);
    btnToggleNav?.classList.toggle('is-active', vis);
    saveNavCollapsed(!vis);
    if (vis) renderWordNavPanel(container);
  }

  btnToggleNav?.addEventListener('click', () => setWordNavVisible(navPanel?.classList.contains('hidden')));
  container.querySelector('#word-nav-close')?.addEventListener('click', () => setWordNavVisible(false));
  container.querySelector('#word-nav-reopen-btn')?.addEventListener('click', () => setWordNavVisible(true));
  container.querySelector('#word-status-pages')?.addEventListener('click', () => setWordNavVisible(navPanel?.classList.contains('hidden')));

  container.querySelectorAll('[data-word-nav-tab]').forEach(btn => {
    btn.addEventListener('click', () => {
      const target = btn.dataset.wordNavTab || 'pages';
      container.querySelectorAll('[data-word-nav-tab]').forEach(b => {
        const active = b.dataset.wordNavTab === target;
        b.classList.toggle('is-active', active);
        b.setAttribute('aria-selected', active ? 'true' : 'false');
      });
      renderWordNavPanel(container);
    });
  });

  let wordNavSearchTimer = null;
  container.querySelector('#word-nav-search-input')?.addEventListener('input', () => {
    clearTimeout(wordNavSearchTimer);
    wordNavSearchTimer = setTimeout(() => renderWordNavPanel(container), 120);
  });

  container.querySelector('#word-nav-add-page')?.addEventListener('click', () => {
    container.querySelector('#btn-ribbon-add-pagebreak')?.click();
  });
  container.querySelector('#word-nav-add-para')?.addEventListener('click', () => {
    container.querySelector('.ws-inline-insert-menu [data-canvas-insert="para"]')?.click();
  });

  attachPanelResizer({
    handleEl: navResizer,
    panelEl: navPanel,
    side: 'left',
    minWidth: 168,
    maxWidth: 300,
    storageKey: STORAGE_KEYS.navWidth
  });

  attachPanelResizer({
    handleEl: copilotResizerEl,
    panelEl: copilotDrawerEl,
    side: 'right',
    minWidth: 310,
    maxWidth: 540,
    storageKey: STORAGE_KEYS.copilotWidth
  });

  // Status bar Spellcheck, Focus Mode, Fullscreen
  let wordSpellOn = true;
  container.querySelector('#word-btn-spellcheck')?.addEventListener('click', () => {
    wordSpellOn = !wordSpellOn;
    container.querySelectorAll('[contenteditable="true"]').forEach(el => {
      el.spellcheck = wordSpellOn;
    });
    const lbl = container.querySelector('#word-spellcheck-label');
    if (lbl) lbl.textContent = wordSpellOn ? 'Pemeriksa Ejaan: Aktif' : 'Pemeriksa Ejaan: Nonaktif';
    container.querySelector('#word-btn-spellcheck')?.classList.toggle('status-spell-ok', wordSpellOn);
  });

  // AutoRecover IndexedDB & Unified ProseMirror Engine untuk Lembar Kerja
  if (typeof window !== 'undefined') {
    window.__wordAutoRecoverCtrl?.dispose?.();
    const wordAutoRecoverCtrl = createAutoRecoverController({
      docKey: 'lembar-kerja-active',
      intervalMs: 30000,
      captureSnapshot: () => {
        if (!container.isConnected) return null;
        const curDoc = store.getState().document;
        if (!curDoc || !Array.isArray(curDoc.blocks)) return null;
        const plain = curDoc.blocks.map(b => b?.text || (b?.runs || []).map(r => r.text).join('') || '').join(' ').trim();
        return {
          title: curDoc.meta?.title || 'Dokumen Lembar Kerja',
          wordCount: plain ? plain.split(/\s+/).length : 0,
          pageCount: Math.max(1, container.querySelectorAll('.word-paper-sheet').length || 1),
          pages: [{ id: 'wc-doc', html: JSON.stringify(curDoc.blocks.length) }],
          docModel: curDoc,
          letterOptions: store.getLetterOptions?.() || {}
        };
      }
    });
    window.__wordAutoRecoverCtrl = wordAutoRecoverCtrl;

    container.querySelector('#word-btn-autorecover')?.addEventListener('click', () => {
      openAutoRecoverModal({
        docKey: 'lembar-kerja-active',
        docLabel: 'Lembar Kerja',
        onCaptureNow: () => wordAutoRecoverCtrl.saveNow('manual', true),
        onRestore: (snap) => {
          if (snap?.docModel) {
            store.setState({ document: snap.docModel }, true);
            renderWordCanvas(container);
          }
        }
      });
    });

    container.querySelector('#word-btn-prosemirror')?.addEventListener('click', () => {
      const curDoc = store.getState().document;
      if (!curDoc) return;
      wordAutoRecoverCtrl.saveNow('manual', false).catch(() => {});
      openProseMirrorWorkspaceModal({
        docModel: curDoc,
        title: `Lembar Kerja (ProseMirror) — ${curDoc.meta?.title || 'Dokumen'}`,
        onApplyDocModel: (nextModel) => {
          store.setState({ document: nextModel }, true);
          renderWordCanvas(container);
        }
      });
    });
  }

  const wordViewPrintBtn = container.querySelector('#word-view-print');
  const wordTwoPageBtn = container.querySelector('#word-btn-two-page-view');
  const wordFocusBtn = container.querySelector('#word-btn-focus-mode');
  const setWordTwoPageView = (active) => {
    const stack = container.querySelector('#word-sheet-wrapper');
    if (!stack) return;
    const isTwo = Boolean(active);
    stack.classList.toggle('is-two-page-view', isTwo);
    wordTwoPageBtn?.classList.toggle('is-active', isTwo);
    wordViewPrintBtn?.classList.toggle('is-active', !isTwo && !wsRoot?.classList.contains('is-focus-mode'));
    const sliderEl = container.querySelector('#input-zoom-slider');
    const lblEl = container.querySelector('#label-zoom-val');
    let nextZoomPct = Number(sliderEl?.value || store.getState().zoomLevel || 100);
    if (isTwo && nextZoomPct > 75) {
      nextZoomPct = 70;
    } else if (!isTwo && nextZoomPct < 80) {
      nextZoomPct = 100;
    }
    stack.style.transform = `scale(${nextZoomPct / 100})`;
    if (sliderEl) sliderEl.value = String(nextZoomPct);
    if (lblEl) lblEl.textContent = `${nextZoomPct}%`;
    store.setZoomLevel(nextZoomPct, { fromUser: true });
    renderWordRulers(container, nextZoomPct);
    if (isTwo) showToast('Mode 2 Halaman Berdampingan aktif pada Lembar Kerja.', 'info');
  };
  const setWordFocusMode = (active) => {
    wsRoot?.classList.toggle('is-focus-mode', active);
    wordFocusBtn?.classList.toggle('is-active', active);
    wordViewPrintBtn?.classList.toggle('is-active', !active && !wordTwoPageBtn?.classList.contains('is-active'));
  };
  wordViewPrintBtn?.addEventListener('click', () => {
    setWordFocusMode(false);
    setWordTwoPageView(false);
  });
  wordTwoPageBtn?.addEventListener('click', () => {
    setWordFocusMode(false);
    setWordTwoPageView(!container.querySelector('#word-sheet-wrapper')?.classList.contains('is-two-page-view'));
  });
  wordFocusBtn?.addEventListener('click', () => setWordFocusMode(!wsRoot?.classList.contains('is-focus-mode')));

  container.querySelector('#word-btn-fullscreen')?.addEventListener('click', async () => {
    const isFs = await toggleAppFullscreen();
    container.querySelector('#word-btn-fullscreen')?.classList.toggle('is-active', isFs);
  });

  // Floating Selection Toolbar untuk Lembar Kerja
  const wordSheetWrap = container.querySelector('#word-sheet-wrapper');
  if (wordSheetWrap) {
    attachFloatingSelectionToolbar({
      scopeEl: wordSheetWrap,
      onCommand: (cmd, val) => {
        document.execCommand(cmd, false, val);
        scheduleSync(container);
      },
      onAskAiSelection: (selectedText) => {
        if (copilotDrawerEl) {
          copilotDrawerEl.classList.remove('hidden');
          copilotResizerEl?.classList.remove('hidden');
          isCopilotOpenState = true;
          container.querySelector('#btn-toggle-copilot')?.classList.add('active', 'is-active');
        }
        wordCopilotCtrl?.focusWithSelection(selectedText);
      }
    });
  }

  renderWordNavPanel(container);
  const activeEntryStd = store.getActiveVaultEntry('standard');
  dispatchHeaderDocMeta({
    title: activeEntryStd?.title || activeEntryStd?.name || store.getState().activeUploadedDocx?.fileName || store.getState().document?.meta?.title || 'Surat Dinas Sekolah',
    saveStatus: 'Tersimpan otomatis',
    saveState: 'saved',
    editorKind: 'canvas'
  });
}

function applyNewMargins(container, margins) {
  container.querySelectorAll('.word-paper-sheet').forEach(sheet => {
    sheet.style.setProperty('--margin-top', `${margins.top}cm`);
    sheet.style.setProperty('--margin-bottom', `${margins.bottom}cm`);
    sheet.style.setProperty('--margin-left', `${margins.left}cm`);
    sheet.style.setProperty('--margin-right', `${margins.right}cm`);
  });

  const btnMarginMenu = container.querySelector('#btn-margin-menu');
  if (btnMarginMenu) {
    btnMarginMenu.innerHTML = `${ICON_RULER} <span>Margin (${margins.left}•${margins.top})</span>`;
  }
  store.updateLetterOptions({ margins });
  syncGlobalPrintPageStyle(store.getLetterOptions());
  showToast(`Margin lembar diatur: Kiri ${margins.left}cm, Kanan ${margins.right}cm, Atas ${margins.top}cm, Bawah ${margins.bottom}cm`, 'success');
  scheduleSync(container);
  scheduleWordPagination(container);
}

/**
 * Sinkronisasi pengeditan langsung di lembar kerja
 */
function bindCanvasLiveEditing(container) {
  const editables = container.querySelectorAll('[contenteditable="true"]');
  const metaWrapper = container.querySelector('#sheet-meta-recipient-wrapper');
  const metaEl = container.querySelector('#editable-meta-recipient');
  const btnClearMeta = container.querySelector('#btn-clear-meta-recipient');
  const btnRestoreMeta = container.querySelector('#btn-restore-meta-recipient');

  const syncMetaEmptyState = () => {
    if (!metaEl || !metaWrapper) return;
    // Bersihkan sub-elemen kosong bila user menghapus sebagian lewat Backspace/Delete
    const tbl = metaEl.querySelector('.meta-perihal-table');
    if (tbl && tbl.innerText.replace(/[:\s\u00a0]/g, '') === '') {
      tbl.remove();
    }
    const addr = metaEl.querySelector('.recipient-address-block');
    if (addr && addr.innerText.replace(/\s|\u00a0/g, '') === '') {
      addr.remove();
    }

    const plain = metaEl.innerText.replace(/\s|\u00a0/g, '');
    if (!plain) {
      metaEl.innerHTML = '';
      metaWrapper.classList.add('is-empty');
      if (btnClearMeta) btnClearMeta.classList.add('hidden');
      if (btnRestoreMeta) btnRestoreMeta.classList.remove('hidden');
    } else {
      metaWrapper.classList.remove('is-empty');
      if (btnClearMeta) btnClearMeta.classList.remove('hidden');
      if (btnRestoreMeta) btnRestoreMeta.classList.add('hidden');
    }
  };

  if (btnClearMeta && metaEl) {
    btnClearMeta.addEventListener('click', (e) => {
      e.preventDefault();
      metaEl.innerHTML = '';
      syncMetaEmptyState();
      scheduleSync(container);
      updateWordCount(container);
      showToast('Bagian Sifat, Perihal & Kepada Yth dihapus dari kanvas.', 'info');
    });
  }

  if (btnRestoreMeta && metaEl) {
    btnRestoreMeta.addEventListener('click', (e) => {
      e.preventDefault();
      metaEl.innerHTML = buildMetaRecipientInnerHtml(
        [
          { label: 'Sifat', value: 'Penting' },
          { label: 'Perihal', value: 'Undangan Rapat' }
        ],
        [
          'Kepada',
          'Yth. ...............',
          '__________________',
          'Di',
          'Tempat'
        ]
      );
      syncMetaEmptyState();
      scheduleSync(container);
      updateWordCount(container);
      showToast('Bagian Sifat, Perihal & Kepada Yth ditampilkan kembali.', 'success');
    });
  }

  // Dropdown Pemilih Cepat Kode Nomor Surat (UND, TU, KEP, KET, ST, PGL, dll)
  const quickKodeSelect = container.querySelector('#select-quick-kode-surat');
  if (quickKodeSelect) {
    quickKodeSelect.addEventListener('change', () => {
      const selectedCode = quickKodeSelect.value;
      if (!selectedCode) return;
      const nomorEl = container.querySelector('#editable-doc-nomor');
      if (nomorEl) {
        const currentNomor = nomorEl.innerText.trim();
        const updatedNomor = formatSmartNomorSurat({
          rawNomor: currentNomor,
          forcedTypeCode: selectedCode,
          sequenceNumber: store.getNextOutgoingSequence(),
          schoolCode: getSchoolCodeFromProfile(store.getSchoolProfile())
        });
        nomorEl.innerText = `Nomor: ${updatedNomor}`;
        showToast(`Kode nomor surat diubah ke ${selectedCode} (${updatedNomor})`, 'success');
        scheduleSync(container);
      }
      quickKodeSelect.value = '';
    });
  }

  editables.forEach(el => {
    el.addEventListener('input', () => {
      if (el === metaEl) {
        syncMetaEmptyState();
      }
      scheduleSync(container);
      updateWordCount(container);
      scheduleWordPagination(container);
    });
  });

  bindDynamicBlockControls(container);
}

function preserveSpacesHtml(str = '') {
  return escapeHtml(str)
    .replace(/ (?= )/g, '&nbsp;')
    .replace(/^ /, '&nbsp;')
    .replace(/\u00a0/g, '&nbsp;')
    .replace(/\r?\n/g, '<br>');
}

function extractCssColorHex(style = '', prop = 'color') {
  const m = new RegExp(`(?:^|;)\\s*${prop}\\s*:\\s*([^;]+)`, 'i').exec(style);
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

function runsToWordSafeHtml(runs = []) {
  if (!Array.isArray(runs) || runs.length === 0) return '';
  return runs.map((r) => {
    let html = preserveSpacesHtml(r.text || '');
    if (r.bold) html = `<b>${html}</b>`;
    if (r.italic) html = `<i>${html}</i>`;
    if (r.underline) html = `<u>${html}</u>`;
    if (r.strike) html = `<s>${html}</s>`;
    if (r.sup) html = `<sup>${html}</sup>`;
    if (r.sub) html = `<sub>${html}</sub>`;
    const styleParts = [];
    if (r.color) styleParts.push(`color:#${String(r.color).replace(/^#/, '')}`);
    if (r.highlight) styleParts.push(`background-color:#${String(r.highlight).replace(/^#/, '')}`);
    if (r.fontFamily) styleParts.push(`font-family:'${escapeHtml(r.fontFamily)}', serif`);
    if (styleParts.length > 0) html = `<span style="${styleParts.join(';')}">${html}</span>`;
    return html;
  }).join('');
}

function extractWordInlineRuns(rootEl, inherited = {}) {
  const runs = [];
  if (!rootEl) return runs;

  for (const child of rootEl.childNodes || []) {
    if (child.nodeType === 3) {
      const txt = child.nodeValue || '';
      if (txt) {
        runs.push({
          text: txt,
          ...(inherited.bold ? { bold: true } : {}),
          ...(inherited.italic ? { italic: true } : {}),
          ...(inherited.underline ? { underline: true } : {}),
          ...(inherited.strike ? { strike: true } : {}),
          ...(inherited.sup ? { sup: true } : {}),
          ...(inherited.sub ? { sub: true } : {}),
          ...(inherited.color ? { color: inherited.color } : {}),
          ...(inherited.highlight ? { highlight: inherited.highlight } : {}),
          ...(inherited.fontFamily ? { fontFamily: inherited.fontFamily } : {})
        });
      }
      continue;
    }
    if (child.nodeType !== 1) continue;
    const tag = child.tagName.toLowerCase();
    if (tag === 'br') {
      runs.push({ text: '\n', ...inherited });
      continue;
    }
    const style = (child.getAttribute('style') || '').toLowerCase();
    const color = extractCssColorHex(style, 'color') || inherited.color;
    const highlight = extractCssColorHex(style, 'background(?:-color)?') || (tag === 'mark' ? 'FEF08A' : inherited.highlight);
    const ffMatch = style.match(/(?:^|;)\s*font-family\s*:\s*['"]?([^;'"]+)/i);
    const nextFmt = {
      bold: inherited.bold || tag === 'b' || tag === 'strong' || /font-weight\s*:\s*(bold|700|800|900)/.test(style),
      italic: inherited.italic || tag === 'i' || tag === 'em' || /font-style\s*:\s*italic/.test(style),
      underline: inherited.underline || tag === 'u' || /text-decoration[^;]*underline/.test(style),
      strike: inherited.strike || tag === 's' || tag === 'strike' || tag === 'del' || /text-decoration[^;]*line-through/.test(style),
      sup: inherited.sup || tag === 'sup',
      sub: inherited.sub || tag === 'sub',
      ...(color ? { color } : {}),
      ...(highlight ? { highlight } : {}),
      ...(ffMatch && ffMatch[1]?.trim() ? { fontFamily: ffMatch[1].trim() } : (inherited.fontFamily ? { fontFamily: inherited.fontFamily } : {}))
    };
    runs.push(...extractWordInlineRuns(child, nextFmt));
  }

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
      (prev.color || '') === (r.color || '') &&
      (prev.highlight || '') === (r.highlight || '') &&
      (prev.fontFamily || '') === (r.fontFamily || '')
    ) {
      prev.text += r.text;
    } else {
      merged.push({ ...r });
    }
  }
  return merged;
}

/**
 * Merender blok paragraf tunggal beserta tombol aksi cepat (Tambah Teks Atas/Bawah, Sisipkan Tabel, Hapus Area)
 */
function buildParagraphBlockHtml({
  text = '',
  runs = null,
  anchorIndex = '',
  alignment = 'justify',
  isBold = false,
  isImported = false,
  fontSizeHalfPt = 0,
  fontSizePt = 0,
  spacingBefore = undefined,
  spacingAfter = undefined,
  firstLineIndentCm = undefined,
  leftIndentCm = undefined,
  lineSpacing = undefined
} = {}) {
  const cleanText = String(text || '');
  const innerHtml = Array.isArray(runs) && runs.length > 0
    ? runsToWordSafeHtml(runs)
    : preserveSpacesHtml(cleanText);
  const checkStr = Array.isArray(runs) && runs.length > 0
    ? runs.map(r => r.text || '').join('')
    : cleanText;
  const isEmpty = checkStr.replace(/[\s\u00a0\u200b]/g, '').length === 0;
  const alignCss = alignment === 'center' ? 'center' : alignment === 'right' ? 'right' : alignment === 'left' ? 'left' : 'justify';
  const anchorAttr = (anchorIndex !== '' && anchorIndex !== undefined && anchorIndex !== -1)
    ? `data-anchor-index="${anchorIndex}"`
    : '';
  const resolvedFontPt = Number(fontSizePt) || (fontSizeHalfPt ? Math.round((Number(fontSizeHalfPt) / 2) * 10) / 10 : 0);
  const styleParts = [
    `line-height: ${lineSpacing && Number(lineSpacing) >= 0.8 ? Number(lineSpacing) : 1.35}`,
    `text-align: ${alignCss}`
  ];
  if (isBold) styleParts.push('font-weight: bold');
  if (resolvedFontPt > 0) styleParts.push(`font-size: ${resolvedFontPt}pt`);
  if (firstLineIndentCm && Number(firstLineIndentCm) > 0) styleParts.push(`text-indent: ${Number(firstLineIndentCm)}cm`);
  if (leftIndentCm && Number(leftIndentCm) > 0) styleParts.push(`padding-left: ${Number(leftIndentCm)}cm`);
  if (spacingBefore && Number(spacingBefore) > 0) styleParts.push(`margin-top: ${(Number(spacingBefore) / 20).toFixed(1)}pt`);
  if (spacingAfter && Number(spacingAfter) > 0) styleParts.push(`margin-bottom: ${(Number(spacingAfter) / 20).toFixed(1)}pt`);
  const spaceAttrs = `${spacingBefore !== undefined ? ` data-space-before="${Number(spacingBefore) || 0}"` : ''}${spacingAfter !== undefined ? ` data-space-after="${Number(spacingAfter) || 0}"` : ''}${resolvedFontPt > 0 ? ` data-font-size-pt="${resolvedFontPt}"` : ''}`;

  return `
    <div class="canvas-block-item paragraph-box-wrapper ${isEmpty ? 'is-empty-para' : ''}">
      <div class="block-hover-tools no-print">
        <button type="button" class="btn-block-tool" data-block-action="add-para-above" title="Tambah area teks di atas">+ Teks Atas</button>
        <button type="button" class="btn-block-tool" data-block-action="add-para-below" title="Tambah area teks di bawah (atau tekan Enter)">+ Teks Bawah</button>
        <button type="button" class="btn-block-tool" data-block-action="add-table-below" title="Sisipkan tabel rincian di bawah">+ Rincian</button>
        <button type="button" class="btn-block-tool btn-block-del" data-block-action="delete-block" title="Hapus area teks ini (atau tekan Backspace saat kosong)">✕ Hapus</button>
      </div>
      <div contenteditable="true" class="editable-field paragraph-box ${isImported ? 'imported-field' : ''}" ${anchorAttr}${spaceAttrs} data-empty="${isEmpty ? 'true' : 'false'}" data-placeholder="Ketik teks di sini... (Tekan Backspace/Delete atau klik ✕ Hapus untuk menghapus area kosong ini)" style="${styleParts.join('; ')};" spellcheck="false">${isEmpty ? '' : innerHtml}</div>
    </div>
  `;
}

function buildInlineSignatureBlockHtml(sig = {}, schoolProfile = {}) {
  const city = sig.city || schoolProfile.city || 'Garut';
  const date = sig.date || new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
  const title = sig.title || schoolProfile.principalTitle || 'Kepala Sekolah';
  const name = sig.name || schoolProfile.principalName || 'Dian Nurhamdani, S.Pd.';
  const nipRaw = sig.nip && sig.nip !== '-' ? sig.nip : (schoolProfile.principalNip || '-');
  return `
    <div class="canvas-block-item sheet-inline-sig-wrapper" data-block-type="inline-sig">
      <div class="block-hover-tools no-print">
        <button type="button" class="btn-block-tool" data-block-action="add-para-below" title="Tambah area teks di bawah">+ Teks Bawah</button>
        <button type="button" class="btn-block-tool btn-block-del" data-block-action="delete-block" title="Hapus blok TTD ini">✕ Hapus</button>
      </div>
      <div class="sheet-signature-wrapper" style="margin-top: 12px;">
        <div class="sig-box">
          <div contenteditable="true" class="editable-field text-left inline-sig-date" spellcheck="false">${escapeHtml(`${city}, ${date}`)}</div>
          <div contenteditable="true" class="editable-field text-left inline-sig-title" spellcheck="false">${escapeHtml(`${title},`)}</div>
          <div class="sig-space-holder"></div>
          <div contenteditable="true" class="editable-field text-left font-bold-underline inline-sig-name" spellcheck="false">${escapeHtml(name)}</div>
          <div contenteditable="true" class="editable-field text-left font-nip inline-sig-nip" spellcheck="false">${escapeHtml(formatSignerNipLine(nipRaw))}</div>
        </div>
      </div>
    </div>
  `;
}

function buildCellParagraphTagHtml(p = {}) {
  const spParts = [];
  if (p.align) spParts.push(`text-align: ${p.align === 'both' ? 'justify' : p.align}`);
  if (p.bold) spParts.push('font-weight: 700');
  if (p.italic) spParts.push('font-style: italic');
  if (p.underline) spParts.push('text-decoration: underline');
  if (p.fontSizeHalfPt && p.fontSizeHalfPt !== 24) {
    spParts.push(`font-size: ${Math.round((Number(p.fontSizeHalfPt) / 2) * 10) / 10}pt`);
  }
  if (p.spacingBefore > 0) spParts.push(`margin-top: ${(Number(p.spacingBefore) / 20).toFixed(1)}pt`);
  if (p.spacingAfter > 0) spParts.push(`margin-bottom: ${(Number(p.spacingAfter) / 20).toFixed(1)}pt`);
  const attrs = [
    p.spacingBefore !== undefined ? `data-space-before="${Number(p.spacingBefore) || 0}"` : '',
    p.spacingAfter !== undefined ? `data-space-after="${Number(p.spacingAfter) || 0}"` : '',
    p.fontSizeHalfPt ? `data-font-halfpt="${Number(p.fontSizeHalfPt)}"` : '',
    p.qrSlot ? 'data-qr-slot="true"' : '',
    p.qrCaption ? `data-qr-caption="${escapeHtml(p.qrCaption)}"` : '',
    spParts.length > 0 ? `style="margin-left:0;margin-right:0;${spParts.join('; ')};"` : 'style="margin:0 0 2px 0;"'
  ].filter(Boolean).join(' ');
  const inner = Array.isArray(p.runs) && p.runs.length > 0
    ? runsToWordSafeHtml(p.runs)
    : preserveSpacesHtml(p.text ?? '');
  return `<p ${attrs}>${p.qrSlot ? '' : (inner || '<br>')}</p>`;
}

/**
 * Merender blok Tabel Grid Berbingkai (multi-kolom fleksibel ala Microsoft Word)
 */
function buildCustomGridTableBlockHtml(b = {}) {
  const rows = Array.isArray(b.rows) && b.rows.length > 0
    ? b.rows
    : [
        [{ text: 'No', align: 'center' }, { text: 'Nama', align: 'center' }, { text: 'Jabatan / Keterangan', align: 'center' }],
        [{ text: '1', align: 'left' }, { text: '....................................', align: 'left' }, { text: 'Guru', align: 'center' }]
      ];
  const borderStyle = b.borderStyle || 'grid';
  const borderLine = ['solid', 'dashed', 'dotted', 'double'].includes(b.borderLine) ? b.borderLine : 'solid';
  const borderWidthPx = Math.max(0.5, Math.min(4, Number(b.borderWidthPx) || 1));
  const borderColor = b.borderColor ? normalizeHexColor(b.borderColor, '#000000') : '#000000';
  const tableAlign = ['left', 'center', 'right'].includes(b.tableAlign) ? b.tableAlign : 'left';
  const cellPadding = ['compact', 'normal', 'relaxed'].includes(b.cellPadding) ? b.cellPadding : 'normal';
  const headerShading = b.headerShading !== false;
  const headerBold = b.headerBold !== false;
  const headerRow = b.headerRow !== false;
  const colWidths = Array.isArray(b.colWidthsPct) && b.colWidthsPct.length > 0 ? b.colWidthsPct.join(',') : '';
  const colgroupHtml = Array.isArray(b.colWidthsPct) && b.colWidthsPct.length > 0
    ? `<colgroup>${b.colWidthsPct.map(w => `<col style="width: ${w}%;">`).join('')}</colgroup>`
    : '';
  const tableWidthPct = Number(b.tableWidthPct) || 0;

  const tblStyleParts = [];
  if (tableWidthPct >= 30 && tableWidthPct < 100) tblStyleParts.push(`width: ${tableWidthPct}%;`);
  if (borderLine !== 'solid') tblStyleParts.push(`--tbl-bs: ${borderLine};`);
  if (borderWidthPx !== 1) tblStyleParts.push(`--tbl-bw: ${borderWidthPx}px;`);
  if (borderColor !== '#000000') tblStyleParts.push(`--tbl-bc: ${borderColor};`);
  if (tableAlign === 'center') tblStyleParts.push('margin-left: auto; margin-right: auto;');
  else if (tableAlign === 'right') tblStyleParts.push('margin-left: auto; margin-right: 0;');

  const borderCls = ['sppd', 'box', 'horizontal', 'header-only', 'none'].includes(borderStyle)
    ? `grid-border-${borderStyle}`
    : '';

  const tblExtraAttrs = [
    borderStyle !== 'grid' ? `data-border-style="${escapeHtml(borderStyle)}"` : 'data-border-style="grid"',
    `data-header-shading="${headerShading ? 'true' : 'false'}"`,
    `data-header-bold="${headerBold ? 'true' : 'false'}"`,
    `data-header-row="${headerRow ? 'true' : 'false'}"`,
    borderLine !== 'solid' ? `data-border-line="${escapeHtml(borderLine)}"` : '',
    borderWidthPx !== 1 ? `data-border-width="${borderWidthPx}"` : '',
    borderColor !== '#000000' ? `data-border-color="${escapeHtml(borderColor)}"` : '',
    tableAlign !== 'left' ? `data-table-align="${escapeHtml(tableAlign)}"` : '',
    cellPadding !== 'normal' ? `data-cell-padding="${escapeHtml(cellPadding)}"` : '',
    colWidths ? `data-col-widths="${colWidths}"` : '',
    (tableWidthPct >= 30 && tableWidthPct < 100) ? `data-table-width-pct="${tableWidthPct}"` : '',
    tblStyleParts.length > 0 ? `style="${tblStyleParts.join(' ')}"` : ''
  ].filter(Boolean).join(' ');

  const renderCellHtml = (c, tag) => {
    const isObj = c && typeof c === 'object' && !Array.isArray(c);
    const cs = isObj && c.colspan > 1 ? ` colspan="${c.colspan}"` : '';
    const rs = isObj && c.rowspan > 1 ? ` rowspan="${c.rowspan}"` : '';
    const styleParts = [];
    if (isObj && c.align) styleParts.push(`text-align: ${c.align === 'both' ? 'justify' : c.align};`);
    if (isObj && c.vAlign) styleParts.push(`vertical-align: ${c.vAlign === 'center' ? 'middle' : c.vAlign};`);
    if (isObj && c.bold) styleParts.push('font-weight: 700;');
    const shadeHex = isObj && c.shade ? normalizeHexColor(c.shade, '') : '';
    if (shadeHex) styleParts.push(`background-color: ${shadeHex};`);

    let cellBordersAttr = '';
    if (isObj && c.borders && typeof c.borders === 'object') {
      const cleanBorders = {};
      for (const side of ['top', 'bottom', 'left', 'right']) {
        if (c.borders[side]) {
          cleanBorders[side] = String(c.borders[side]);
          styleParts.push(`border-${side}: ${c.borders[side]};`);
        }
      }
      if (Object.keys(cleanBorders).length > 0) {
        cellBordersAttr = ` data-cell-borders="${escapeHtml(JSON.stringify(cleanBorders))}"`;
      }
    }

    const vAlignAttr = isObj && c.vAlign ? ` data-v-align="${escapeHtml(c.vAlign)}"` : '';
    const shadeAttr = shadeHex ? ` data-cell-shade="${escapeHtml(shadeHex)}"` : '';
    const styleAttr = styleParts.length > 0 ? ` style="${styleParts.join(' ')}"` : '';

    if (isObj && Array.isArray(c.paragraphs) && c.paragraphs.length > 0) {
      const innerParas = c.paragraphs.map(p => buildCellParagraphTagHtml(p)).join('');
      return `<${tag} contenteditable="true" spellcheck="false"${cs}${rs}${vAlignAttr}${shadeAttr}${cellBordersAttr}${styleAttr}>${innerParas}</${tag}>`;
    }
    const txt = isObj ? (c.text ?? '') : String(c ?? '');
    return `<${tag} contenteditable="true" spellcheck="false"${cs}${rs}${vAlignAttr}${shadeAttr}${cellBordersAttr}${styleAttr}>${escapeHtml(txt).replace(/\r?\n/g, '<br>')}</${tag}>`;
  };

  const rowsHtml = rows.map((rowEntry, idx) => {
    const isObj = rowEntry && typeof rowEntry === 'object' && !Array.isArray(rowEntry);
    const cells = isObj ? (rowEntry.cells || []) : (Array.isArray(rowEntry) ? rowEntry : []);
    const isHead = isObj && 'isHeader' in rowEntry ? Boolean(rowEntry.isHeader) : (headerRow && idx === 0);
    const minH = isObj && Number(rowEntry.minHeightCm) > 0 ? Number(rowEntry.minHeightCm) : 0;
    const trAttrs = [
      isHead ? 'data-header="true"' : '',
      minH > 0 ? `data-min-height="${minH}" style="height: ${minH}cm;"` : ''
    ].filter(Boolean).join(' ');
    const tag = isHead ? 'th' : 'td';
    return `<tr${trAttrs ? ` ${trAttrs}` : ''}>${cells.map(c => renderCellHtml(c, tag)).join('')}</tr>`;
  }).join('');

  return `
    <div class="canvas-block-item sheet-custom-table-wrapper" data-block-type="custom-table">
      <div class="block-hover-tools no-print">
        <button type="button" class="btn-block-tool" data-grid-act="add-row" title="Tambah baris ke tabel ini">+ Baris</button>
        <button type="button" class="btn-block-tool" data-grid-act="del-row" title="Hapus baris terakhir">− Baris</button>
        <button type="button" class="btn-block-tool" data-grid-act="add-col" title="Tambah kolom di sebelah kanan">+ Kolom</button>
        <button type="button" class="btn-block-tool" data-grid-act="del-col" title="Hapus kolom paling kanan">− Kolom</button>
        <button type="button" class="btn-block-tool" data-grid-act="cycle-border" title="Ganti preset garis tabel (Penuh / SPPD / Box / Horizontal / Header / Tanpa Garis)">Gaya Garis</button>
        <button type="button" class="btn-block-tool" data-grid-act="toggle-header-bg" title="Aktif/nonaktifkan warna latar abu header">Header Abu/Putih</button>
        <button type="button" class="btn-block-tool" data-block-action="add-para-below" title="Tambah paragraf di bawah tabel">+ Teks Bawah</button>
        <button type="button" class="btn-block-tool btn-block-del" data-block-action="delete-block" title="Hapus tabel ini">✕ Hapus</button>
      </div>
      <table class="word-custom-grid-table ${borderCls} ${headerShading ? '' : 'grid-no-header-bg'} ${headerBold ? '' : 'grid-no-header-bold'}" ${tblExtraAttrs}>
        ${colgroupHtml}
        <tbody>${rowsHtml}</tbody>
      </table>
    </div>
  `;
}

/**
 * Merender blok pemisah halaman manual (Page Break) di Lembar Kerja
 */
function buildPageBreakBlockHtml() {
  return `
    <div class="canvas-block-item sheet-pagebreak-wrapper" data-block-type="pagebreak">
      <div class="word-pagebreak-divider no-print">
        <span>✂ Pindah Halaman Baru (Page Break)</span>
        <button type="button" class="btn-block-tool btn-block-del" data-block-action="delete-block" title="Hapus pemisah halaman ini">✕ Hapus</button>
      </div>
    </div>
  `;
}

/**
 * Merender blok Tabel Rincian Identitas / Jadwal beserta tombol aksi baris & blok
 */
function buildIdentityTableBlockHtml(rows = [], colWidthsPct = null) {
  const safeRows = (Array.isArray(rows) && rows.length > 0) ? rows : [
    { label: 'Nama / Hari', value: ': ...........................' },
    { label: 'Keterangan / Tempat', value: ': ...........................' }
  ];
  const hasCustomW = Array.isArray(colWidthsPct) && colWidthsPct.length >= 2;
  const w0 = hasCustomW ? Number(colWidthsPct[0]) || 28 : 28;
  const w1 = hasCustomW ? Number(colWidthsPct[1]) || 72 : 72;

  return `
    <div class="canvas-block-item sheet-identity-wrapper" id="sheet-identity-wrapper">
      <div class="block-hover-tools no-print">
        <button type="button" class="btn-block-tool" data-block-action="add-table-row" title="Tambah baris rincian baru di tabel ini">+ Baris</button>
        <button type="button" class="btn-block-tool" data-block-action="add-para-above" title="Tambah area teks di atas tabel">+ Teks Atas</button>
        <button type="button" class="btn-block-tool" data-block-action="add-para-below" title="Tambah area teks di bawah tabel">+ Teks Bawah</button>
        <button type="button" class="btn-block-tool btn-block-del" data-block-action="delete-block" title="Hapus tabel rincian ini">✕ Hapus Tabel</button>
      </div>
      <table class="identity-table-word"${hasCustomW ? ` data-col-widths="${w0},${w1}"` : ''}>
        <tbody>
          ${safeRows.map(r => buildIdentityRowHtml(r, hasCustomW ? [w0, w1] : null)).join('')}
        </tbody>
      </table>
    </div>
  `;
}

function buildIdentityRowHtml(r = {}, colWidthsPct = null) {
  const rawVal = String(r.value || '').replace(/^[\r\n]+|[\r\n]+$/g, '');
  const trimmedVal = rawVal.trimStart();
  const formattedVal = trimmedVal ? (trimmedVal.startsWith(':') ? rawVal : `: ${rawVal}`) : ': ';
  const anchorAttr = (r.index !== undefined && r.index !== -1) ? `data-anchor-index="${r.index}"` : '';
  const hasCustomW = Array.isArray(colWidthsPct) && colWidthsPct.length >= 2;
  return `
    <tr ${anchorAttr}>
      <td class="id-label" contenteditable="true" spellcheck="false"${hasCustomW ? ` style="width: ${colWidthsPct[0]}%;"` : ''}>${preserveSpacesHtml(String(r.label || '').replace(/^[\r\n]+|[\r\n]+$/g, ''))}</td>
      <td class="id-val" contenteditable="true" spellcheck="false"${hasCustomW ? ` style="width: ${colWidthsPct[1]}%;"` : ''}>${preserveSpacesHtml(formattedVal)}</td>
      <td class="id-row-action-cell no-print">
        <button type="button" class="btn-row-mini" data-row-action="add-row-below" title="Tambah baris di bawah">+</button>
        <button type="button" class="btn-row-mini btn-row-del" data-row-action="delete-row" title="Hapus baris ini">✕</button>
      </td>
    </tr>
  `;
}

/**
 * Merender daftar blok dinamis untuk dokumen standar / hasil konversi / AI
 * Otomatis menyaring paragraf kosong bawaan agar tidak menimbulkan jarak renggang
 */
function buildListBlockHtml(b = {}) {
  const spec = getListStyleSpec(b.listStyle, b.ordered !== false);
  const startNum = Math.max(1, parseInt(b.startAt || 1, 10) || 1);
  const typeAttr = spec.htmlType ? ` type="${spec.htmlType}"` : '';
  const startAttr = spec.htmlTag === 'ol' && startNum > 1 ? ` start="${startNum}"` : '';
  const liHtml = (b.items || []).map((item) => {
    const txt = typeof item === 'string'
      ? item
      : (Array.isArray(item) ? item.map(r => r.text || '').join('') : String(item?.text ?? ''));
    return `<li>${preserveSpacesHtml(txt)}</li>`;
  }).join('');

  return `
    <div class="canvas-block-item sheet-list-wrapper" data-block-type="list">
      <div class="block-hover-tools no-print">
        <button type="button" class="btn-block-tool" data-block-action="add-para-above" title="Tambah area teks di atas">+ Teks Atas</button>
        <button type="button" class="btn-block-tool" data-block-action="add-para-below" title="Tambah area teks di bawah">+ Teks Bawah</button>
        <button type="button" class="btn-block-tool btn-block-del" data-block-action="delete-block" title="Hapus daftar ini">✕ Hapus</button>
      </div>
      <${spec.htmlTag} contenteditable="true" class="editable-field word-dynamic-list" data-list-style="${spec.key}"${typeAttr}${startAttr} style="list-style-type: ${spec.cssType};" spellcheck="false">${liHtml || '<li>Poin pertama</li>'}</${spec.htmlTag}>
    </div>
  `;
}

function buildImageCanvasBlockHtml(b = {}) {
  return `
    <div class="canvas-block-item sheet-image-wrapper" data-block-type="image">
      <div class="block-hover-tools no-print">
        <button type="button" class="btn-block-tool" data-block-action="add-para-above" title="Tambah area teks di atas gambar">+ Teks Atas</button>
        <button type="button" class="btn-block-tool" data-block-action="add-para-below" title="Tambah area teks di bawah gambar">+ Teks Bawah</button>
        <button type="button" class="btn-block-tool btn-block-del" data-block-action="delete-block" title="Hapus gambar ini">✕ Hapus Gambar</button>
      </div>
      ${buildDocImageFigureHtml(b)}
    </div>
  `;
}

function buildDividerCanvasBlockHtml(b = {}) {
  return `
    <div class="canvas-block-item sheet-divider-wrapper" data-block-type="divider">
      <div class="block-hover-tools no-print">
        <button type="button" class="btn-block-tool" data-block-action="add-para-above">+ Teks Atas</button>
        <button type="button" class="btn-block-tool" data-block-action="add-para-below">+ Teks Bawah</button>
        <button type="button" class="btn-block-tool btn-block-del" data-block-action="delete-block">✕ Hapus Garis</button>
      </div>
      <hr class="doc-divider-line${b.double ? ' is-double' : ''}">
    </div>
  `;
}

function buildCalloutCanvasBlockHtml(b = {}) {
  const inner = b.runs ? runsToWordSafeHtml(b.runs) : preserveSpacesHtml(b.text || 'Catatan / Pengumuman Penting: ...');
  return `
    <div class="canvas-block-item sheet-callout-wrapper" data-block-type="callout">
      <div class="block-hover-tools no-print">
        <button type="button" class="btn-block-tool" data-block-action="add-para-above">+ Teks Atas</button>
        <button type="button" class="btn-block-tool" data-block-action="add-para-below">+ Teks Bawah</button>
        <button type="button" class="btn-block-tool btn-block-del" data-block-action="delete-block">✕ Hapus Kotak</button>
      </div>
      <blockquote class="editable-field doc-callout-box" contenteditable="true" spellcheck="false">${inner}</blockquote>
    </div>
  `;
}

function renderDynamicStandardBlocksHtml(doc, { includeInlineSignature = false, schoolProfile = {} } = {}) {
  const rawBlocks = Array.isArray(doc?.blocks) ? doc.blocks : [];
  const bodyItems = rawBlocks.filter(b =>
    b.type === 'paragraph' || b.type === 'list' || b.type === 'identityTable' || b.type === 'table' || b.type === 'image' || b.type === 'divider' || b.type === 'callout' || b.type === 'blockquote' || b.type === 'pageBreak' || (includeInlineSignature && b.type === 'letterSignature')
  );

  const htmlParts = [];
  for (const b of bodyItems) {
    if (b.type === 'pageBreak') {
      htmlParts.push(buildPageBreakBlockHtml());
    } else if (b.type === 'image' && b.src) {
      htmlParts.push(buildImageCanvasBlockHtml(b));
    } else if (b.type === 'divider') {
      htmlParts.push(buildDividerCanvasBlockHtml(b));
    } else if (b.type === 'callout' || b.type === 'blockquote') {
      htmlParts.push(buildCalloutCanvasBlockHtml(b));
    } else if (b.type === 'letterSignature' && includeInlineSignature) {
      htmlParts.push(buildInlineSignatureBlockHtml(b, schoolProfile));
    } else if (b.type === 'list') {
      htmlParts.push(buildListBlockHtml(b));
    } else if (b.type === 'paragraph') {
      const text = (b.runs ? b.runs.map(r => r.text).join('') : (b.text || ''));
      if (!text.trim()) continue; // Abaikan kotak kosong bawaan supaya tidak ada celah jauh
      const firstBoldRun = Array.isArray(b.runs) && b.runs.length === 1 && b.runs[0]?.bold;
      const firstHalfPt = Array.isArray(b.runs) && b.runs.length === 1 ? b.runs[0]?.fontSizeHalfPt : 0;
      htmlParts.push(buildParagraphBlockHtml({
        text,
        runs: b.runs || null,
        alignment: b.alignment || 'justify',
        isBold: Boolean(b.isBold || b.bold || firstBoldRun),
        fontSizePt: b.fontSizePt || 0,
        fontSizeHalfPt: b.fontSizeHalfPt || firstHalfPt || 0,
        spacingBefore: b.spacingBefore,
        spacingAfter: b.spacingAfter,
        firstLineIndentCm: b.firstLineIndentCm,
        leftIndentCm: b.leftIndentCm,
        lineSpacing: b.lineSpacing
      }));
    } else if (b.type === 'identityTable' && Array.isArray(b.rows) && b.rows.length > 0) {
      htmlParts.push(buildIdentityTableBlockHtml(b.rows, b.colWidthsPct || null));
    } else if (b.type === 'table' && Array.isArray(b.rows) && b.rows.length > 0) {
      htmlParts.push(buildCustomGridTableBlockHtml(b));
    }
  }

  // Jika dokumen masih kosong/baru, tampilkan satu area teks bersih siap ketik tanpa isi dummy
  if (htmlParts.length === 0) {
    htmlParts.push(buildParagraphBlockHtml({ text: '' }));
  }

  return htmlParts.join('');
}

/**
 * Merender daftar blok dinamis untuk dokumen .docx impor
 */
function renderDynamicImportedBlocksHtml(docxBodyList = [], docxIdentityRows = [], docxClosing = null) {
  const htmlParts = [];

  for (const p of docxBodyList) {
    const text = (p.currentText !== undefined ? p.currentText : (p.text || p.originalText || '')).trim();
    if (!text) continue; // Lewati paragraf kosong agar tidak ada jarak renggang
    htmlParts.push(buildParagraphBlockHtml({
      text,
      anchorIndex: p.index,
      alignment: p.alignment || 'justify',
      isBold: Boolean(p.isBold),
      isImported: true
    }));
  }

  if (Array.isArray(docxIdentityRows) && docxIdentityRows.length > 0) {
    htmlParts.push(buildIdentityTableBlockHtml(docxIdentityRows));
  }

  if (docxClosing) {
    const closingText = (docxClosing.currentText !== undefined ? docxClosing.currentText : (docxClosing.text || '')).trim();
    if (closingText) {
      htmlParts.push(buildParagraphBlockHtml({
        text: closingText,
        anchorIndex: docxClosing.index,
        alignment: 'justify',
        isImported: true
      }));
    }
  }

  if (htmlParts.length === 0) {
    htmlParts.push(buildParagraphBlockHtml({ text: '' }));
  }

  return htmlParts.join('');
}

/**
 * Mengumpulkan seluruh blok dinamis (.paragraph-box-wrapper & .sheet-identity-wrapper)
 * di seluruh halaman Lembar Kerja secara berurutan, sekaligus menggabungkan kembali
 * tabel/paragraf yang terbelah lintas halaman.
 */
function collectAllDynamicBlockNodes(container) {
  return [...container.querySelectorAll('.sheet-dynamic-blocks > .canvas-block-item')];
}

function collectMergedDynamicItems(container) {
  const nodes = collectAllDynamicBlockNodes(container);
  const items = [];
  for (const wrapper of nodes) {
    if (wrapper.classList.contains('sheet-pagebreak-wrapper')) {
      items.push({ type: 'pageBreak' });
      continue;
    }
    if (wrapper.classList.contains('sheet-image-wrapper')) {
      const fig = wrapper.querySelector('.doc-img-block') || wrapper.querySelector('img');
      const imgBlk = readImageBlockFromElement(fig);
      if (imgBlk) items.push(imgBlk);
      continue;
    }
    if (wrapper.classList.contains('sheet-divider-wrapper')) {
      const hrEl = wrapper.querySelector('hr');
      items.push({ type: 'divider', ...(hrEl?.classList?.contains('is-double') ? { double: true } : {}) });
      continue;
    }
    if (wrapper.classList.contains('sheet-callout-wrapper')) {
      const box = wrapper.querySelector('.doc-callout-box');
      const runs = box ? extractWordInlineRuns(box) : [];
      const txt = box?.innerText?.trim() || '';
      if (txt || runs.length > 0) {
        items.push({ type: 'callout', alignment: 'left', runs: runs.length > 0 ? runs : [{ text: txt }] });
      }
      continue;
    }
    if (wrapper.classList.contains('sheet-inline-sig-wrapper')) {
      const dateStr = wrapper.querySelector('.inline-sig-date')?.innerText.trim() || '';
      const titleStr = wrapper.querySelector('.inline-sig-title')?.innerText.trim().replace(/,$/, '') || 'Kepala Sekolah';
      const nameStr = wrapper.querySelector('.inline-sig-name')?.innerText.trim() || '';
      const nipStr = wrapper.querySelector('.inline-sig-nip')?.innerText.trim().replace(/^NIP\.?\s*/i, '') || '-';
      items.push({
        type: 'letterSignature',
        city: dateStr.split(',')[0]?.trim() || 'Garut',
        date: dateStr.split(',')[1]?.trim() || '',
        title: titleStr,
        name: nameStr,
        nip: nipStr
      });
      continue;
    }
    if (wrapper.classList.contains('sheet-list-wrapper')) {
      const listEl = wrapper.querySelector('ol, ul');
      if (listEl) {
        const isOrdered = listEl.tagName.toLowerCase() === 'ol';
        const rawType = listEl.getAttribute('data-list-style') || listEl.getAttribute('type') || '';
        const listStyle = rawType === 'A'
          ? 'upper-alpha'
          : (rawType === 'I' ? 'upper-roman' : (rawType || (isOrdered ? 'decimal' : 'bullet')));
        const startAt = Math.max(1, parseInt(listEl.getAttribute('start') || '1', 10) || 1);
        const listItems = [...listEl.querySelectorAll('li')]
          .map((li) => li.innerText.replace(/\u00a0/g, ' ').trim())
          .filter(Boolean);
        if (listItems.length > 0) {
          items.push({
            type: 'list',
            ordered: listStyle !== 'bullet',
            listStyle,
            ...(startAt > 1 ? { startAt } : {}),
            items: listItems
          });
        }
      }
    } else if (wrapper.classList.contains('paragraph-box-wrapper')) {
      const pBox = wrapper.querySelector('.paragraph-box');
      const rawText = pBox ? pBox.innerText.replace(/^[\r\n]+|[\r\n]+$/g, '') : '';
      const text = rawText.trim() ? rawText : '';
      const runs = pBox ? extractWordInlineRuns(pBox) : [];
      const alignCss = (pBox?.style?.textAlign || '').toLowerCase();
      const alignment = alignCss === 'justify' ? 'both' : (alignCss || 'both');
      const fontSizePt = parseFloat(pBox?.dataset?.fontSizePt || pBox?.style?.fontSize || '0') || 0;
      const spaceBeforeAttr = pBox?.dataset?.spaceBefore !== undefined ? parseInt(pBox.dataset.spaceBefore, 10) : undefined;
      const spaceAfterAttr = pBox?.dataset?.spaceAfter !== undefined ? parseInt(pBox.dataset.spaceAfter, 10) : undefined;
      const indentCm = parseFloat(pBox?.style?.textIndent || '0') || 0;
      const leftCm = parseFloat(pBox?.style?.paddingLeft || '0') || 0;
      const groupId = wrapper.dataset.splitParaGroup || '';
      if (text) {
        const prev = items[items.length - 1];
        if (groupId && prev && prev.type === 'paragraph' && prev._splitParaGroup === groupId) {
          prev.text = `${prev.text} ${text}`;
          prev.runs = [...(prev.runs || [{ text: prev.text }]), { text: ' ' }, ...runs];
        } else {
          items.push({
            type: 'paragraph',
            text,
            runs,
            alignment,
            ...(fontSizePt > 0 ? { fontSizePt } : {}),
            ...(spaceBeforeAttr !== undefined && !Number.isNaN(spaceBeforeAttr) ? { spacingBefore: spaceBeforeAttr } : {}),
            ...(spaceAfterAttr !== undefined && !Number.isNaN(spaceAfterAttr) ? { spacingAfter: spaceAfterAttr } : {}),
            ...(indentCm > 0 ? { firstLineIndentCm: indentCm } : {}),
            ...(leftCm > 0 ? { leftIndentCm: leftCm } : {}),
            _splitParaGroup: groupId
          });
        }
      }
    } else if (wrapper.classList.contains('sheet-identity-wrapper')) {
      const idTbl = wrapper.querySelector('.identity-table-word');
      const idColRaw = (idTbl?.dataset?.colWidths || '').trim();
      const idColWidths = idColRaw
        ? idColRaw.split(',').map(n => parseFloat(n)).filter(n => !Number.isNaN(n) && n > 0)
        : [];
      const rows = [];
      wrapper.querySelectorAll('.identity-table-word tr').forEach(tr => {
        const label = tr.querySelector('.id-label')?.innerText.replace(/^[\r\n]+|[\r\n]+$/g, '') || '';
        const val = tr.querySelector('.id-val')?.innerText.replace(/^[\r\n]+|[\r\n]+$/g, '') || '';
        if (label.trim() || val.trim().replace(/^:\s*/, '')) {
          rows.push({ label, value: val });
        }
      });
      const groupId = wrapper.dataset.splitGroup || '';
      if (rows.length > 0) {
        const prev = items[items.length - 1];
        if (groupId && prev && prev.type === 'identityTable' && prev._splitGroup === groupId) {
          prev.rows.push(...rows);
        } else {
          items.push({
            type: 'identityTable',
            ...(idColWidths.length >= 2 ? { colWidthsPct: idColWidths } : {}),
            rows,
            _splitGroup: groupId
          });
        }
      }
    } else if (wrapper.classList.contains('sheet-custom-table-wrapper')) {
      const tbl = wrapper.querySelector('table.word-custom-grid-table');
      if (!tbl) continue;
      const borderStyle = tbl.dataset.borderStyle
        || (tbl.classList.contains('grid-border-sppd') ? 'sppd'
          : tbl.classList.contains('grid-border-none') ? 'none'
            : tbl.classList.contains('grid-border-box') ? 'box'
              : tbl.classList.contains('grid-border-horizontal') ? 'horizontal'
                : tbl.classList.contains('grid-border-header-only') ? 'header-only'
                  : 'grid');
      const borderLine = tbl.dataset.borderLine || 'solid';
      const borderWidthPx = parseFloat(tbl.dataset.borderWidth || '1') || 1;
      const borderColor = tbl.dataset.borderColor || '#000000';
      const tableAlign = tbl.dataset.tableAlign || 'left';
      const cellPadding = tbl.dataset.cellPadding || 'normal';
      const headerShading = tbl.dataset.headerShading !== 'false' && !tbl.classList.contains('grid-no-header-bg');
      const headerBold = tbl.dataset.headerBold !== 'false' && !tbl.classList.contains('grid-no-header-bold');
      const headerRow = tbl.dataset.headerRow !== 'false';
      const tableWidthPct = parseFloat(tbl.dataset.tableWidthPct || '0') || 0;
      const colWidthsRaw = (tbl.dataset.colWidths || '').trim();
      const colWidthsPct = colWidthsRaw
        ? colWidthsRaw.split(',').map(n => parseFloat(n)).filter(n => !Number.isNaN(n) && n > 0)
        : [];
      const rows = [];
      tbl.querySelectorAll('tr').forEach((tr) => {
        const isHead = tr.dataset.header === 'true' || Boolean(tr.closest('thead')) || Boolean(tr.querySelector(':scope > th'));
        const minH = parseFloat(tr.dataset.minHeight || '0') || 0;
        const cells = [...tr.children].filter(el => el.tagName === 'TD' || el.tagName === 'TH').map((td) => {
          const cs = Math.max(1, parseInt(td.getAttribute('colspan') || '1', 10) || 1);
          const rs = Math.max(1, parseInt(td.getAttribute('rowspan') || '1', 10) || 1);
          const al = (td.style?.textAlign || '').toLowerCase();
          const alignVal = al === 'justify' ? 'both' : al;
          const vAl = (td.getAttribute('data-v-align') || td.style?.verticalAlign || '').toLowerCase();
          const vAlignVal = vAl === 'middle' ? 'center' : (vAl === 'top' || vAl === 'bottom' || vAl === 'center' ? vAl : '');
          const bold = /700|bold/i.test(td.style?.fontWeight || '');
          const rawShade = td.getAttribute('data-cell-shade') || td.style?.backgroundColor || '';
          const shadeVal = rawShade ? normalizeHexColor(rawShade, '') : '';
          const cellBorders = readCellBordersMap(td);
          const hasBorders = Object.keys(cellBorders).length > 0;
          const pNodes = [...td.children].filter(el => el.tagName === 'P');
          if (pNodes.length > 0) {
            const paragraphs = pNodes.map(pEl => {
              const pAlign = (pEl.style?.textAlign || '').toLowerCase();
              const pBold = /700|bold/i.test(pEl.style?.fontWeight || '');
              const pItalic = /italic/i.test(pEl.style?.fontStyle || '');
              const pUnderline = /underline/i.test(pEl.style?.textDecoration || '');
              const pFontHalf = parseInt(pEl.getAttribute('data-font-halfpt') || '0', 10) || 0;
              const pSb = pEl.getAttribute('data-space-before') !== null ? parseInt(pEl.getAttribute('data-space-before'), 10) : undefined;
              const pSa = pEl.getAttribute('data-space-after') !== null ? parseInt(pEl.getAttribute('data-space-after'), 10) : undefined;
              const isQrSlot = pEl.getAttribute('data-qr-slot') === 'true';
              const qrCap = pEl.getAttribute('data-qr-caption') || '';
              const pText = pEl.innerText.replace(/\u00a0/g, ' ').trim();
              const pRuns = extractWordInlineRuns(pEl);
              return {
                text: isQrSlot ? '' : pText,
                ...(pRuns.length > 0 && !isQrSlot ? { runs: pRuns } : {}),
                ...(pAlign ? { align: pAlign === 'justify' ? 'both' : pAlign } : {}),
                ...(pBold ? { bold: true } : {}),
                ...(pItalic ? { italic: true } : {}),
                ...(pUnderline ? { underline: true } : {}),
                ...(pFontHalf ? { fontSizeHalfPt: pFontHalf } : {}),
                ...(pSb !== undefined && !Number.isNaN(pSb) ? { spacingBefore: pSb } : {}),
                ...(pSa !== undefined && !Number.isNaN(pSa) ? { spacingAfter: pSa } : {}),
                ...(isQrSlot ? { qrSlot: true } : {}),
                ...(qrCap ? { qrCaption: qrCap } : {})
              };
            });
            return {
              paragraphs,
              ...(cs > 1 ? { colspan: cs } : {}),
              ...(rs > 1 ? { rowspan: rs } : {}),
              ...(alignVal ? { align: alignVal } : {}),
              ...(vAlignVal ? { vAlign: vAlignVal } : {}),
              ...(bold ? { bold: true } : {}),
              ...(shadeVal ? { shade: shadeVal } : {}),
              ...(hasBorders ? { borders: cellBorders } : {})
            };
          }
          const cellText = td.innerText.replace(/\u00a0/g, ' ').trim();
          if (cs > 1 || rs > 1 || alignVal || vAlignVal || bold || shadeVal || hasBorders || cellText.includes('\n')) {
            return {
              text: cellText,
              ...(cs > 1 ? { colspan: cs } : {}),
              ...(rs > 1 ? { rowspan: rs } : {}),
              ...(alignVal ? { align: alignVal } : {}),
              ...(vAlignVal ? { vAlign: vAlignVal } : {}),
              ...(bold ? { bold: true } : {}),
              ...(shadeVal ? { shade: shadeVal } : {}),
              ...(hasBorders ? { borders: cellBorders } : {})
            };
          }
          return cellText;
        });
        rows.push((isHead || minH > 0) ? { isHeader: isHead, ...(minH > 0 ? { minHeightCm: minH } : {}), cells } : cells);
      });
      const groupId = wrapper.dataset.splitGroup || '';
      if (rows.length > 0) {
        const prev = items[items.length - 1];
        if (groupId && prev && prev.type === 'table' && prev._splitGroup === groupId) {
          prev.rows.push(...rows);
        } else {
          items.push({
            type: 'table',
            borderStyle,
            ...(borderLine !== 'solid' ? { borderLine } : {}),
            ...(borderWidthPx !== 1 ? { borderWidthPx } : {}),
            ...(borderColor && borderColor.toUpperCase() !== '#000000' ? { borderColor } : {}),
            ...(tableAlign !== 'left' ? { tableAlign } : {}),
            ...(cellPadding !== 'normal' ? { cellPadding } : {}),
            headerRow,
            headerShading,
            ...(headerBold === false ? { headerBold: false } : {}),
            ...(colWidthsPct.length > 0 ? { colWidthsPct } : {}),
            ...(tableWidthPct >= 30 && tableWidthPct < 100 ? { tableWidthPct } : {}),
            rows,
            _splitGroup: groupId
          });
        }
      }
    }
  }
  return items.map(({ _splitGroup, _splitParaGroup, ...clean }) => clean);
}

function getActiveWordPageIndex(container) {
  const active = document.activeElement?.closest('.word-paper-sheet');
  if (active && container.contains(active)) {
    return Math.max(0, Number(active.dataset.wordPage || 0));
  }
  return 0;
}

function updateWordPageIndicators(container) {
  const wrapperEl = container?.querySelector('#word-sheet-wrapper');
  if (!wrapperEl) return;
  const pageWrappers = [...wrapperEl.querySelectorAll('.word-page-wrapper')];
  const totalPages = Math.max(1, pageWrappers.length);
  const latestOpts = store.getLetterOptions();
  pageWrappers.forEach((pw, idx) => {
    pw.dataset.wordPage = String(idx);
    const sheet = pw.querySelector('.word-paper-sheet');
    if (sheet) {
      sheet.dataset.wordPage = String(idx);
      applyWordSheetDecorations(sheet, idx, latestOpts);
    }
    const blocks = pw.querySelector('.sheet-dynamic-blocks');
    if (blocks) blocks.dataset.pageBlocks = String(idx);
    const headerBar = pw.querySelector('.word-page-header-bar');
    const pill = pw.querySelector('.word-page-pill');
    if (pill) pill.textContent = `Halaman ${idx + 1} dari ${totalPages}`;
    if (headerBar) headerBar.classList.toggle('hidden', totalPages <= 1);
  });

  const activeIdx = Math.min(getActiveWordPageIndex(container), totalPages - 1);
  const statusPagesEl = container.querySelector('#word-status-pages');
  if (statusPagesEl) {
    statusPagesEl.textContent = `Halaman ${activeIdx + 1} dari ${totalPages}`;
  }
  renderWordNavPanel(container);
}

function createContinuationWordPage(container, pageIdx) {
  const baseSheet = container.querySelector('#word-sheet');
  const opts = store.getLetterOptions();
  const paperSize = opts.paperSize || 'a4';
  const orientation = opts.orientation || 'portrait';
  const margins = opts.margins || { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 };
  const fontFamily = opts.fontFamily || 'Times New Roman';
  const fontSize = opts.fontSize || '12';
  const lineSpacing = opts.lineSpacing || '1.15';
  const cssLine = lineSpacing === '1.0' ? '1.15' : (lineSpacing === '1.5' ? '1.6' : (lineSpacing === '2.0' ? '2.0' : '1.35'));
  const hasPilcrow = Boolean(baseSheet?.classList.contains('show-pilcrow-marks'));

  const dims = computePrintableDimsMm({ paperSize, orientation, margins });
  const pw = document.createElement('div');
  pw.className = 'word-page-wrapper';
  pw.dataset.wordPage = String(pageIdx);
  pw.innerHTML = `
    <div class="word-page-header-bar no-print">
      <span class="word-page-pill">Halaman ${pageIdx + 1}</span>
    </div>
    <div class="word-paper-sheet paper-${paperSize} ${orientation === 'landscape' ? 'landscape' : ''} ${hasPilcrow ? 'show-pilcrow-marks' : ''}"
      data-word-page="${pageIdx}"
      style="
        --margin-top: ${margins.top}cm;
        --margin-bottom: ${margins.bottom}cm;
        --margin-left: ${margins.left}cm;
        --margin-right: ${margins.right}cm;
        --printable-h-mm: ${dims.printableHeightMm}mm;
        font-family: ${fontFamily};
        font-size: ${fontSize}pt;
      ">
      <div class="sheet-content-editable" style="line-height: ${cssLine};">
        <div class="sheet-dynamic-blocks word-continuation-blocks" data-page-blocks="${pageIdx}"></div>
      </div>
      <div class="floating-qr-stage" data-qr-page="${pageIdx}"></div>
    </div>
  `;
  return pw;
}

function captureCanvasCaretState(rootEl) {
  const sel = window.getSelection();
  const activeEl = document.activeElement?.closest('[contenteditable="true"]');
  if (!activeEl || !rootEl.contains(activeEl)) return null;
  if (!sel || sel.rangeCount === 0 || !activeEl.contains(sel.anchorNode)) {
    return { el: activeEl, offset: (activeEl.textContent || '').length };
  }
  const range = sel.getRangeAt(0);
  const pre = document.createRange();
  pre.selectNodeContents(activeEl);
  pre.setEnd(range.startContainer, range.startOffset);
  return { el: activeEl, offset: pre.toString().length };
}

function restoreCanvasCaretState(rootEl, saved) {
  if (!saved || !saved.el || !saved.el.isConnected || !rootEl.contains(saved.el)) return;
  if (document.activeElement === saved.el) {
    const curSel = window.getSelection();
    if (curSel && curSel.rangeCount > 0 && saved.el.contains(curSel.anchorNode)) return;
  }
  const target = saved.el;
  let remaining = saved.offset;
  const walker = document.createTreeWalker(target, NodeFilter.SHOW_TEXT, null);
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
      target.focus();
      target.closest('tr, .paragraph-box-wrapper')?.scrollIntoView({ block: 'nearest' });
      return;
    }
    remaining -= len;
  }
  const sel = window.getSelection();
  const r = document.createRange();
  if (!(target.textContent || '').trim()) {
    r.setStart(target, 0);
    r.collapse(true);
  } else {
    r.selectNodeContents(target);
    r.collapse(false);
  }
  sel.removeAllRanges();
  sel.addRange(r);
  target.focus();
  target.closest('tr, .paragraph-box-wrapper')?.scrollIntoView({ block: 'nearest' });
}

function collapseToSingleWordPage(container) {
  const sheetWrapper = container?.querySelector('#word-sheet-wrapper');
  if (!sheetWrapper) return;
  const firstBody = sheetWrapper.querySelector('.word-page-wrapper[data-word-page="0"] .sheet-content-editable');
  const firstBlocks = sheetWrapper.querySelector('#sheet-dynamic-blocks');
  if (!firstBody || !firstBlocks) return;

  const extraPages = [...sheetWrapper.querySelectorAll('.word-page-wrapper:not([data-word-page="0"])')];
  extraPages.forEach(pw => {
    const blocksEl = pw.querySelector('.sheet-dynamic-blocks');
    if (blocksEl) {
      while (blocksEl.firstElementChild) {
        const node = blocksEl.firstElementChild;
        const prev = firstBlocks.lastElementChild;
        if (node.classList.contains('sheet-identity-wrapper') && node.dataset.splitGroup &&
            prev?.classList.contains('sheet-identity-wrapper') && prev.dataset.splitGroup === node.dataset.splitGroup) {
          const prevTbody = prev.querySelector('tbody');
          const curTbody = node.querySelector('tbody');
          if (prevTbody && curTbody) {
            while (curTbody.firstElementChild) prevTbody.appendChild(curTbody.firstElementChild);
            node.remove();
            continue;
          }
        }
        if (node.classList.contains('sheet-custom-table-wrapper') && node.dataset.splitGroup &&
            prev?.classList.contains('sheet-custom-table-wrapper') && prev.dataset.splitGroup === node.dataset.splitGroup) {
          const prevTbody = prev.querySelector('tbody');
          const curTbody = node.querySelector('tbody');
          if (prevTbody && curTbody) {
            while (curTbody.firstElementChild) prevTbody.appendChild(curTbody.firstElementChild);
            node.remove();
            continue;
          }
        }
        if (node.classList.contains('paragraph-box-wrapper') && node.dataset.splitParaGroup &&
            prev?.classList.contains('paragraph-box-wrapper') && prev.dataset.splitParaGroup === node.dataset.splitParaGroup) {
          const prevBox = prev.querySelector('.paragraph-box');
          const curBox = node.querySelector('.paragraph-box');
          if (prevBox && curBox) {
            prevBox.innerText = `${prevBox.innerText.trimEnd()} ${curBox.innerText.trimStart()}`.trim();
            node.remove();
            continue;
          }
        }
        firstBlocks.appendChild(node);
      }
    }
    const addBar = pw.querySelector('.canvas-add-block-bar');
    const sigWrap = pw.querySelector('.sheet-signature-wrapper');
    if (addBar) firstBody.appendChild(addBar);
    if (sigWrap) firstBody.appendChild(sigWrap);
    pw.remove();
  });
  updateWordPageIndicators(container);
}

function scheduleWordPagination(container) {
  if (!container) return;
  clearTimeout(wordPaginateTimer);
  wordPaginateTimer = setTimeout(() => {
    reflowWordCanvasPagination(container);
  }, 40);
}

/**
 * Mesin Paginasi Multi-Halaman ala Microsoft Word untuk Lembar Kerja:
 * - Menjamin setiap lembar kertas menghormati margin atas/bawah kertas (A4, F4, Letter, Legal).
 * - Ketika teks/tabel melebihi batas margin bawah Halaman i, otomatis membuat Halaman i+1
 *   dan memindahkan baris/blok yang meluap dengan posisi kursor tetap terjaga.
 */
function reflowWordCanvasPagination(container) {
  if (isWordPaginating || !container) return;
  const sheetWrapper = container.querySelector('#word-sheet-wrapper');
  if (!sheetWrapper || sheetWrapper.querySelector('#docx-native-preview-card')) return;
  const basePage = sheetWrapper.querySelector('.word-page-wrapper[data-word-page="0"]');
  if (!basePage) return;

  isWordPaginating = true;
  const savedCaret = captureCanvasCaretState(sheetWrapper);

  try {
    const addBar = sheetWrapper.querySelector('.canvas-add-block-bar');
    const sigWrapper = sheetWrapper.querySelector('.sheet-signature-wrapper');

    const getBottomInSheet = (el, sheetRect, scale) => {
      if (!el || !scale) return 0;
      return (el.getBoundingClientRect().bottom - sheetRect.top) / scale;
    };

    const getTopInSheet = (el, sheetRect, scale) => {
      if (!el || !scale) return 0;
      return (el.getBoundingClientRect().top - sheetRect.top) / scale;
    };

    const ensureNextPage = (curPageIdx, pagesArr) => {
      if (pagesArr[curPageIdx + 1]) return pagesArr[curPageIdx + 1];
      const nextPw = createContinuationWordPage(container, curPageIdx + 1);
      pagesArr[curPageIdx].insertAdjacentElement('afterend', nextPw);
      return nextPw;
    };

    let guard = 0;
    while (guard < 80) {
      guard++;
      let moved = false;
      const pages = [...sheetWrapper.querySelectorAll('.word-page-wrapper')];

      for (let i = 0; i < pages.length; i++) {
        const curPw = pages[i];
        const sheet = curPw.querySelector('.word-paper-sheet');
        const curBody = sheet?.querySelector('.sheet-content-editable');
        const curBlocksEl = curBody?.querySelector('.sheet-dynamic-blocks');
        if (!sheet || !curBody || !curBlocksEl) continue;

        const cs = getComputedStyle(sheet);
        const minH = parseFloat(cs.minHeight) || 0;
        const padBottom = parseFloat(cs.paddingBottom) || 0;
        if (!minH || minH < 100) continue;

        const sheetRect = sheet.getBoundingClientRect();
        const scale = sheet.offsetWidth > 0 ? sheetRect.width / sheet.offsetWidth : 1;
        if (scale <= 0) continue;
        const maxBottomPx = minH - padBottom - 4;

        // 1A-0. Cek apakah ada pemisah halaman manual (.sheet-pagebreak-wrapper) sebelum blok paling akhir
        const manualBreakNode = curBlocksEl.querySelector('.sheet-pagebreak-wrapper');
        if (manualBreakNode && manualBreakNode.nextElementSibling) {
          const nextPw = ensureNextPage(i, pages);
          const nextBody = nextPw.querySelector('.sheet-content-editable');
          const nextBlocksEl = nextBody.querySelector('.sheet-dynamic-blocks');
          if (addBar && addBar.parentNode === curBody) nextBody.appendChild(addBar);
          if (sigWrapper && sigWrapper.parentNode === curBody) nextBody.appendChild(sigWrapper);

          const trailingNodes = [];
          let cursor = manualBreakNode.nextElementSibling;
          while (cursor) {
            trailingNodes.push(cursor);
            cursor = cursor.nextElementSibling;
          }
          for (let tIdx = trailingNodes.length - 1; tIdx >= 0; tIdx--) {
            nextBlocksEl.insertBefore(trailingNodes[tIdx], nextBlocksEl.firstChild);
          }
          moved = true;
          break;
        }

        // 1A. Jika blok TTD berada di halaman ini dan melewati batas margin bawah -> pindahkan ke halaman berikutnya
        if (sigWrapper && sigWrapper.parentNode === curBody && !sigWrapper.classList.contains('hidden')) {
          if (getBottomInSheet(sigWrapper, sheetRect, scale) > maxBottomPx || manualBreakNode) {
            const nextPw = ensureNextPage(i, pages);
            const nextBody = nextPw.querySelector('.sheet-content-editable');
            if (addBar && addBar.parentNode === curBody) nextBody.appendChild(addBar);
            nextBody.appendChild(sigWrapper);
            moved = true;
            break;
          }
        }

        // 1B. Cek blok konten paling bawah di .sheet-dynamic-blocks
        const lastBlock = curBlocksEl.lastElementChild;
        if (lastBlock && getBottomInSheet(lastBlock, sheetRect, scale) > maxBottomPx) {
          const nextPw = ensureNextPage(i, pages);
          const nextBody = nextPw.querySelector('.sheet-content-editable');
          const nextBlocksEl = nextBody.querySelector('.sheet-dynamic-blocks');

          // Jaga urutan dokumen: pastikan addBar & sigWrapper berada setelah seluruh blok
          if (addBar && addBar.parentNode === curBody) nextBody.appendChild(addBar);
          if (sigWrapper && sigWrapper.parentNode === curBody) nextBody.appendChild(sigWrapper);

          if (lastBlock.classList.contains('sheet-identity-wrapper')) {
            const tbody = lastBlock.querySelector('tbody');
            const rows = tbody ? [...tbody.querySelectorAll('tr')] : [];
            const firstRowFits = rows.length > 0 && getBottomInSheet(rows[0], sheetRect, scale) <= maxBottomPx;

            if (rows.length > 1 && (firstRowFits || curBlocksEl.children.length === 1)) {
              const groupId = lastBlock.dataset.splitGroup || `wtbl-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
              lastBlock.dataset.splitGroup = groupId;
              let destWrapper = nextBlocksEl.firstElementChild;
              if (!destWrapper || !destWrapper.classList.contains('sheet-identity-wrapper') || destWrapper.dataset.splitGroup !== groupId) {
                const shell = document.createElement('div');
                shell.innerHTML = buildIdentityTableBlockHtml([{ label: '', value: '' }]).trim();
                destWrapper = shell.firstElementChild;
                destWrapper.removeAttribute('id');
                destWrapper.dataset.splitGroup = groupId;
                const destBody = destWrapper.querySelector('tbody');
                if (destBody) destBody.innerHTML = '';
                nextBlocksEl.insertBefore(destWrapper, nextBlocksEl.firstChild);
              }
              const destTbody = destWrapper.querySelector('tbody');
              destTbody?.insertBefore(rows[rows.length - 1], destTbody.firstChild);
              moved = true;
              break;
            }
          }

          if (lastBlock.classList.contains('paragraph-box-wrapper')) {
            const pBox = lastBlock.querySelector('.paragraph-box');
            const fullText = pBox ? pBox.innerText : '';
            const words = fullText.split(/\s+/).filter(Boolean);
            const blockTopPx = getTopInSheet(lastBlock, sheetRect, scale);
            const blockBottomPx = getBottomInSheet(lastBlock, sheetRect, scale);
            const blockHeightPx = blockBottomPx - blockTopPx;

            // Jika 1 paragraf sangat panjang menyilang jauh dari bagian tengah kertas -> pecah rapi per kata
            if (words.length >= 18 && blockHeightPx > 110 && blockTopPx < maxBottomPx - 80) {
              const availH = Math.max(40, maxBottomPx - blockTopPx - 8);
              const splitIdx = Math.max(4, Math.min(words.length - 4, Math.floor(words.length * (availH / blockHeightPx) * 0.92)));
              const keepText = words.slice(0, splitIdx).join(' ');
              const tailText = words.slice(splitIdx).join(' ');
              const groupId = lastBlock.dataset.splitParaGroup || `wpara-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
              lastBlock.dataset.splitParaGroup = groupId;
              pBox.innerText = keepText;

              let destParaWrapper = nextBlocksEl.firstElementChild;
              if (destParaWrapper && destParaWrapper.classList.contains('paragraph-box-wrapper') && destParaWrapper.dataset.splitParaGroup === groupId) {
                const destBox = destParaWrapper.querySelector('.paragraph-box');
                if (destBox) destBox.innerText = `${tailText} ${destBox.innerText}`.trim();
              } else {
                const tmp = document.createElement('div');
                tmp.innerHTML = buildParagraphBlockHtml({ text: tailText }).trim();
                destParaWrapper = tmp.firstElementChild;
                destParaWrapper.dataset.splitParaGroup = groupId;
                nextBlocksEl.insertBefore(destParaWrapper, nextBlocksEl.firstChild);
              }
              moved = true;
              break;
            }
          }

          // Pindahkan seluruh blok ke halaman berikutnya selama bukan satu-satunya blok yang buntu
          if (curBlocksEl.children.length > 1 || i === 0) {
            nextBlocksEl.insertBefore(lastBlock, nextBlocksEl.firstChild);
            moved = true;
            break;
          }
        }

        // 2. UNDERFLOW CHECK: Tarik kembali elemen dari halaman i+1 bila kini cukup ruang pada halaman i
        const nextPw = pages[i + 1];
        if (!nextPw) continue;
        if (curBlocksEl.querySelector('.sheet-pagebreak-wrapper')) continue;
        const nextBody = nextPw.querySelector('.sheet-content-editable');
        const nextBlocksEl = nextBody?.querySelector('.sheet-dynamic-blocks');
        if (!nextBlocksEl) continue;

        const firstNextBlock = nextBlocksEl.firstElementChild;
        if (firstNextBlock) {
          const curLastBlock = curBlocksEl.lastElementChild;

          // 2A. Gabung kembali baris tabel terbelah
          if (firstNextBlock.classList.contains('sheet-identity-wrapper') &&
              firstNextBlock.dataset.splitGroup &&
              curLastBlock?.classList.contains('sheet-identity-wrapper') &&
              curLastBlock.dataset.splitGroup === firstNextBlock.dataset.splitGroup) {
            const nextTbody = firstNextBlock.querySelector('tbody');
            const curTbody = curLastBlock.querySelector('tbody');
            const candidateRow = nextTbody?.firstElementChild;
            if (curTbody && candidateRow) {
              curTbody.appendChild(candidateRow);
              if (getBottomInSheet(candidateRow, sheetRect, scale) <= maxBottomPx) {
                if (nextTbody.children.length === 0) firstNextBlock.remove();
                moved = true;
                break;
              } else {
                nextTbody.insertBefore(candidateRow, nextTbody.firstChild);
              }
            }
          }

          // 2B. Gabung kembali paragraf terbelah
          if (firstNextBlock.classList.contains('paragraph-box-wrapper') &&
              firstNextBlock.dataset.splitParaGroup &&
              curLastBlock?.classList.contains('paragraph-box-wrapper') &&
              curLastBlock.dataset.splitParaGroup === firstNextBlock.dataset.splitParaGroup) {
            const curBox = curLastBlock.querySelector('.paragraph-box');
            const nextBox = firstNextBlock.querySelector('.paragraph-box');
            if (curBox && nextBox) {
              const prevText = curBox.innerText;
              curBox.innerText = `${prevText.trimEnd()} ${nextBox.innerText.trimStart()}`.trim();
              if (getBottomInSheet(curLastBlock, sheetRect, scale) <= maxBottomPx) {
                firstNextBlock.remove();
                moved = true;
                break;
              } else {
                curBox.innerText = prevText;
              }
            }
          }

          // 2C. Tarik kembali satu blok utuh dari halaman i+1
          const hasTrailingSigOnCur = Boolean(sigWrapper && sigWrapper.parentNode === curBody && !sigWrapper.classList.contains('hidden'));
          if (!hasTrailingSigOnCur) {
            curBlocksEl.appendChild(firstNextBlock);
            if (getBottomInSheet(firstNextBlock, sheetRect, scale) <= maxBottomPx) {
              moved = true;
              break;
            } else {
              nextBlocksEl.insertBefore(firstNextBlock, nextBlocksEl.firstChild);
            }
          }
        } else if (i + 1 === pages.length - 1) {
          // Halaman i+1 tidak punya blok lagi -> cek apakah addBar / TTD muat kembali ke halaman i
          const hasVisibleSig = Boolean(sigWrapper && sigWrapper.parentNode === nextBody && !sigWrapper.classList.contains('hidden'));
          const hasAddBar = Boolean(addBar && addBar.parentNode === nextBody);
          if (hasVisibleSig) {
            if (hasAddBar) curBody.appendChild(addBar);
            curBody.appendChild(sigWrapper);
            if (getBottomInSheet(sigWrapper, sheetRect, scale) <= maxBottomPx) {
              nextPw.remove();
              moved = true;
              break;
            } else {
              if (hasAddBar) nextBody.appendChild(addBar);
              nextBody.appendChild(sigWrapper);
            }
          } else if (hasAddBar) {
            curBody.appendChild(addBar);
            if (sigWrapper && sigWrapper.parentNode === nextBody) curBody.appendChild(sigWrapper);
            nextPw.remove();
            moved = true;
            break;
          }
        }
      }

      if (!moved) break;
    }

    // Bersihkan halaman lanjutan kosong yang tidak memiliki isi maupun TTD aktif
    const remainingPages = [...sheetWrapper.querySelectorAll('.word-page-wrapper')];
    for (let i = remainingPages.length - 1; i >= 1; i--) {
      const pw = remainingPages[i];
      const blocksEl = pw.querySelector('.sheet-dynamic-blocks');
      const hasBlocks = Boolean(blocksEl && blocksEl.children.length > 0);
      const hasSig = Boolean(pw.querySelector('.sheet-signature-wrapper:not(.hidden)'));
      const prevHasBreak = Boolean(i > 0 && remainingPages[i - 1]?.querySelector('.sheet-pagebreak-wrapper'));
      if (!hasBlocks && !hasSig && !prevHasBreak) {
        const firstBody = sheetWrapper.querySelector('.word-page-wrapper[data-word-page="0"] .sheet-content-editable');
        const addBarNode = pw.querySelector('.canvas-add-block-bar');
        const sigNode = pw.querySelector('.sheet-signature-wrapper');
        if (firstBody && addBarNode) firstBody.appendChild(addBarNode);
        if (firstBody && sigNode) firstBody.appendChild(sigNode);
        pw.remove();
      }
    }

    updateWordPageIndicators(container);
    refreshWordFloatingQrOverlay(container);
  } finally {
    isWordPaginating = false;
    restoreCanvasCaretState(sheetWrapper, savedCaret);
  }
}

function refreshWordFloatingQrOverlay(container) {
  if (!container || !document.body.contains(container)) return;
  const st = store.getState();
  const doc = st.document || {};
  const verification = doc.verification || null;
  const opts = store.getLetterOptions();
  const dims = computePrintableDimsMm(opts);

  const sheets = [...container.querySelectorAll('.word-paper-sheet')];
  sheets.forEach((sh, idx) => {
    sh.style.setProperty('--printable-h-mm', `${dims.printableHeightMm}mm`);
    let stage = sh.querySelector(':scope > .floating-qr-stage');
    if (!stage) {
      stage = document.createElement('div');
      stage.className = 'floating-qr-stage';
      stage.dataset.qrPage = String(idx);
      sh.appendChild(stage);
    }
    stage.dataset.qrPage = String(idx);
  });

  const stages = sheets.map(sh => sh.querySelector(':scope > .floating-qr-stage')).filter(Boolean);
  const toggleBtn = container.querySelector('#btn-toggle-word-qr-canvas');

  const mounted = mountInteractiveFloatingQr({
    stages,
    verification,
    rawPlacement: doc.qrPlacement || null,
    docModel: doc,
    school: store.getEffectiveSchoolForDocument(doc) || st.schoolProfile || {},
    getZoomScale: () => {
      const zPct = Number(container.querySelector('#input-zoom-slider')?.value || store.getState().zoomLevel || 100);
      return Math.max(0.4, zPct / 100);
    },
    onPlacementChange: (nextPlacement) => {
      store.setActiveQrPlacement(nextPlacement, 'standard');
      updateCanvasQrToggleButton(toggleBtn, {
        verification: store.getState().document?.verification,
        placement: nextPlacement
      });
    },
    onRefreshQr: async ({ placement: curPlace, verification: curVer }) => {
      const liveDoc = buildModelFromCanvas(container);
      const docSchool = store.getEffectiveSchoolForDocument(liveDoc) || store.getSchoolProfile();
      const refreshed = await refreshActiveCanvasQr({
        entryBase: {
          nomorSurat: curVer?.nomorSurat || liveDoc?.letterData?.formData?.nomorSurat || '-',
          title: liveDoc?.meta?.title || 'SURAT DINAS',
          perihal: liveDoc?.meta?.title || 'SURAT DINAS',
          recipientName: 'Umum',
          document: liveDoc,
          qrPlacement: curPlace
        },
        school: docSchool,
        existingVerification: curVer,
        existingPlacement: curPlace,
        syncActiveDocMode: 'standard'
      });
      if (refreshed) refreshWordFloatingQrOverlay(container);
    },
    onRemoveQr: async ({ verification: curVer }) => {
      const removed = await removeActiveCanvasQr({
        existingVerification: curVer,
        syncActiveDocMode: 'standard'
      });
      if (removed) refreshWordFloatingQrOverlay(container);
    }
  });

  const prevQp = doc.qrPlacement;
  const shouldSyncCalibrated = mounted && verification?.isVerifiedSah && (
    !prevQp || (
      !prevQp.customPositioned && (
        mounted.pageIndex !== prevQp.pageIndex ||
        Math.abs(mounted.xPct - prevQp.xPct) > 0.5 ||
        Math.abs(mounted.yPct - prevQp.yPct) > 0.5 ||
        mounted.sizePx !== prevQp.sizePx
      )
    )
  );
  if (shouldSyncCalibrated) {
    store.setActiveQrPlacement(mounted, 'standard');
  }
  updateCanvasQrToggleButton(toggleBtn, {
    verification,
    placement: store.getState().document?.qrPlacement || mounted
  });
}

/**
 * Mengatur interaksi keyboard (Backspace/Delete untuk hapus kotak kosong, Enter untuk tambah kotak baru)
 * serta tombol aksi cepat (+ Teks Atas, + Teks Bawah, + Tabel, ✕ Hapus) lintas seluruh halaman kanvas
 */
function bindDynamicBlockControls(container) {
  const sheetWrapper = container.querySelector('#word-sheet-wrapper');
  const firstBlocksContainer = container.querySelector('#sheet-dynamic-blocks');
  if (!sheetWrapper || !firstBlocksContainer) return;

  const getAllBlockNodes = () => collectAllDynamicBlockNodes(container);
  const getLastBlocksContainer = () => {
    const all = [...sheetWrapper.querySelectorAll('.sheet-dynamic-blocks')];
    return all[all.length - 1] || firstBlocksContainer;
  };

  const isCaretAtStart = (el) => {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || !sel.isCollapsed) return false;
    const range = sel.getRangeAt(0);
    const preRange = range.cloneRange();
    preRange.selectNodeContents(el);
    preRange.setEnd(range.startContainer, range.startOffset);
    return preRange.toString().replace(/[\u200b]/g, '').length === 0;
  };

  const isCaretAtEnd = (el) => {
    const sel = window.getSelection();
    if (!sel || !sel.rangeCount || !sel.isCollapsed) return false;
    const range = sel.getRangeAt(0);
    const postRange = range.cloneRange();
    postRange.selectNodeContents(el);
    postRange.setStart(range.endContainer, range.endOffset);
    return postRange.toString().replace(/[\u200b]/g, '').length === 0;
  };

  const focusAtEdge = (el, toEnd = true) => {
    if (!el) return;
    el.focus();
    const sel = window.getSelection();
    if (!sel) return;
    const range = document.createRange();
    range.selectNodeContents(el);
    range.collapse(!toEnd);
    sel.removeAllRanges();
    sel.addRange(range);
  };

  const syncParaEmptyAttr = (paraEl) => {
    if (!paraEl) return;
    const plain = paraEl.innerText.replace(/[\s\u00a0\u200b]/g, '');
    const isEmpty = plain.length === 0;
    paraEl.setAttribute('data-empty', isEmpty ? 'true' : 'false');
    const wrapper = paraEl.closest('.paragraph-box-wrapper');
    if (wrapper) {
      wrapper.classList.toggle('is-empty-para', isEmpty);
    }
    if (isEmpty && paraEl.innerHTML !== '') {
      paraEl.innerHTML = '';
    }
  };

  const clearImportedAnchorIfRemoved = (elOrWrapper) => {
    const active = store.getState().activeUploadedDocx;
    if (!active || !Array.isArray(active.paragraphs)) return;
    const anchorEls = [];
    if (elOrWrapper.hasAttribute && elOrWrapper.hasAttribute('data-anchor-index')) {
      anchorEls.push(elOrWrapper);
    }
    if (elOrWrapper.querySelectorAll) {
      elOrWrapper.querySelectorAll('[data-anchor-index]').forEach(n => anchorEls.push(n));
    }
    let changed = false;
    anchorEls.forEach(node => {
      const idx = parseInt(node.dataset.anchorIndex, 10);
      if (!isNaN(idx)) {
        const found = active.paragraphs.find(p => p.index === idx);
        if (found) {
          found.currentText = '';
          changed = true;
        }
      }
    });
    if (changed) store.setActiveUploadedDocx(active);
  };

  const removeBlockWrapper = (wrapper, focusDirection = 'prev') => {
    if (!wrapper) return;
    const allNodesBefore = getAllBlockNodes();
    const idx = allNodesBefore.indexOf(wrapper);
    const prevBlock = idx > 0 ? allNodesBefore[idx - 1] : null;
    const nextBlock = (idx >= 0 && idx < allNodesBefore.length - 1) ? allNodesBefore[idx + 1] : null;

    clearImportedAnchorIfRemoved(wrapper);
    wrapper.remove();

    // Jika semua blok di seluruh halaman habis dihapus, sisakan 1 kotak kosong di Halaman 1
    if (getAllBlockNodes().length === 0) {
      const temp = document.createElement('div');
      temp.innerHTML = buildParagraphBlockHtml({ text: '' }).trim();
      const freshWrapper = temp.firstElementChild;
      firstBlocksContainer.appendChild(freshWrapper);
      const freshPara = freshWrapper.querySelector('.paragraph-box');
      focusAtEdge(freshPara, false);
    } else if (focusDirection === 'prev' && prevBlock) {
      const target = prevBlock.querySelector('.paragraph-box') || prevBlock.querySelector('.id-val, [contenteditable="true"]');
      focusAtEdge(target, true);
    } else if (nextBlock) {
      const target = nextBlock.querySelector('.paragraph-box') || nextBlock.querySelector('.id-label, [contenteditable="true"]');
      focusAtEdge(target, false);
    } else if (prevBlock) {
      const target = prevBlock.querySelector('.paragraph-box') || prevBlock.querySelector('.id-val, [contenteditable="true"]');
      focusAtEdge(target, true);
    }

    scheduleSync(container);
    updateWordCount(container);
    scheduleWordPagination(container);
  };

  const insertParagraphBlock = (refWrapper, position = 'after', initialText = '') => {
    const temp = document.createElement('div');
    temp.innerHTML = buildParagraphBlockHtml({ text: initialText }).trim();
    const newWrapper = temp.firstElementChild;
    const hostContainer = refWrapper?.closest('.sheet-dynamic-blocks') || getLastBlocksContainer();

    if (refWrapper && refWrapper.parentNode === hostContainer) {
      if (position === 'before') {
        hostContainer.insertBefore(newWrapper, refWrapper);
      } else {
        refWrapper.insertAdjacentElement('afterend', newWrapper);
      }
    } else {
      hostContainer.appendChild(newWrapper);
    }

    const newPara = newWrapper.querySelector('.paragraph-box');
    syncParaEmptyAttr(newPara);
    focusAtEdge(newPara, false);
    scheduleSync(container);
    updateWordCount(container);
    reflowWordCanvasPagination(container);
    return newWrapper;
  };

  let wordTableTools = null;

  const insertTableBlock = (refWrapper, position = 'after', customRows = null) => {
    const temp = document.createElement('div');
    const idRows = Array.isArray(customRows) && customRows.length > 0
      ? customRows
      : [
          { label: 'Hari / Tanggal', value: ': ...........................' },
          { label: 'Waktu', value: ': 08.00 WIB s.d Selesai' },
          { label: 'Tempat', value: ': SMK IT Al-Hawari' }
        ];
    temp.innerHTML = buildIdentityTableBlockHtml(idRows).trim();
    const newWrapper = temp.firstElementChild;
    const hostContainer = refWrapper?.closest('.sheet-dynamic-blocks') || getLastBlocksContainer();

    if (refWrapper && refWrapper.parentNode === hostContainer) {
      if (position === 'before') {
        hostContainer.insertBefore(newWrapper, refWrapper);
      } else {
        refWrapper.insertAdjacentElement('afterend', newWrapper);
      }
    } else {
      hostContainer.appendChild(newWrapper);
    }

    const firstCell = newWrapper.querySelector('.id-label');
    focusAtEdge(firstCell, true);
    scheduleSync(container);
    updateWordCount(container);
    reflowWordCanvasPagination(container);
    return newWrapper;
  };

  const insertGridTableBlock = (refWrapper, position = 'after', customModel = null) => {
    const temp = document.createElement('div');
    temp.innerHTML = buildCustomGridTableBlockHtml(customModel || {
      borderStyle: 'grid',
      headerRow: true,
      headerShading: false,
      rows: [
        [{ text: 'No', align: 'center' }, { text: 'Nama', align: 'center' }, { text: 'Jabatan / Keterangan', align: 'center' }],
        [{ text: '1', align: 'left' }, { text: 'Nama Pegawai / Peserta', align: 'left' }, { text: 'Guru', align: 'center' }],
        [{ text: '2', align: 'left' }, { text: 'Nama Pegawai / Peserta', align: 'left' }, { text: 'Guru', align: 'center' }]
      ]
    }).trim();
    const newWrapper = temp.firstElementChild;
    const hostContainer = refWrapper?.closest('.sheet-dynamic-blocks') || getLastBlocksContainer();

    if (refWrapper && refWrapper.parentNode === hostContainer) {
      if (position === 'before') hostContainer.insertBefore(newWrapper, refWrapper);
      else refWrapper.insertAdjacentElement('afterend', newWrapper);
    } else {
      hostContainer.appendChild(newWrapper);
    }

    const firstCell = newWrapper.querySelector('th, td');
    if (firstCell) {
      focusAtEdge(firstCell, true);
      wordTableTools?.updateForCell?.(firstCell);
    }
    scheduleSync(container);
    updateWordCount(container);
    reflowWordCanvasPagination(container);
    return newWrapper;
  };

  const insertPageBreakBlock = (refWrapper, position = 'after') => {
    const temp = document.createElement('div');
    temp.innerHTML = buildPageBreakBlockHtml().trim();
    const newWrapper = temp.firstElementChild;
    const hostContainer = refWrapper?.closest('.sheet-dynamic-blocks') || getLastBlocksContainer();

    if (refWrapper && refWrapper.parentNode === hostContainer) {
      if (position === 'before') hostContainer.insertBefore(newWrapper, refWrapper);
      else refWrapper.insertAdjacentElement('afterend', newWrapper);
    } else {
      hostContainer.appendChild(newWrapper);
    }

    insertParagraphBlock(newWrapper, 'after', '');
    scheduleSync(container);
    updateWordCount(container);
    reflowWordCanvasPagination(container);
    return newWrapper;
  };

  const insertImageBlockFromData = (imgData, refWrapper = null, position = 'after') => {
    const temp = document.createElement('div');
    temp.innerHTML = buildImageCanvasBlockHtml({
      src: imgData.src,
      widthCm: imgData.widthCm,
      heightCm: imgData.heightCm,
      alignment: imgData.alignment || 'center',
      caption: imgData.caption || '',
      border: Boolean(imgData.border)
    }).trim();
    const newWrapper = temp.firstElementChild;
    const hostContainer = refWrapper?.closest('.sheet-dynamic-blocks') || getLastBlocksContainer();
    if (refWrapper && refWrapper.parentNode === hostContainer) {
      if (position === 'before') hostContainer.insertBefore(newWrapper, refWrapper);
      else refWrapper.insertAdjacentElement('afterend', newWrapper);
    } else {
      hostContainer.appendChild(newWrapper);
    }
    scheduleSync(container);
    updateWordCount(container);
    reflowWordCanvasPagination(container);
    return newWrapper;
  };

  const insertDividerBlock = (refWrapper = null, position = 'after') => {
    const temp = document.createElement('div');
    temp.innerHTML = buildDividerCanvasBlockHtml({}).trim();
    const newWrapper = temp.firstElementChild;
    const hostContainer = refWrapper?.closest('.sheet-dynamic-blocks') || getLastBlocksContainer();
    if (refWrapper && refWrapper.parentNode === hostContainer) {
      if (position === 'before') hostContainer.insertBefore(newWrapper, refWrapper);
      else refWrapper.insertAdjacentElement('afterend', newWrapper);
    } else {
      hostContainer.appendChild(newWrapper);
    }
    scheduleSync(container);
    updateWordCount(container);
    reflowWordCanvasPagination(container);
    return newWrapper;
  };

  const insertCalloutBlock = (refWrapper = null, position = 'after') => {
    const temp = document.createElement('div');
    temp.innerHTML = buildCalloutCanvasBlockHtml({ text: 'Catatan / Pengumuman Penting: tulis di sini...' }).trim();
    const newWrapper = temp.firstElementChild;
    const hostContainer = refWrapper?.closest('.sheet-dynamic-blocks') || getLastBlocksContainer();
    if (refWrapper && refWrapper.parentNode === hostContainer) {
      if (position === 'before') hostContainer.insertBefore(newWrapper, refWrapper);
      else refWrapper.insertAdjacentElement('afterend', newWrapper);
    } else {
      hostContainer.appendChild(newWrapper);
    }
    const box = newWrapper.querySelector('.doc-callout-box');
    if (box) focusAtEdge(box, true);
    scheduleSync(container);
    updateWordCount(container);
    reflowWordCanvasPagination(container);
    return newWrapper;
  };

  const handleImageFilesForCanvas = async (files = [], refWrapper = null) => {
    const valid = [...files].filter(f => String(f?.type || '').startsWith('image/'));
    if (valid.length === 0) return false;
    let lastAnchor = refWrapper;
    for (const f of valid.slice(0, 4)) {
      const processed = await processEmbeddedImageSource(f, { maxDimensionPx: 1400 });
      lastAnchor = insertImageBlockFromData(processed, lastAnchor, 'after');
    }
    showToast('🖼️ Gambar ditambahkan ke Lembar Kerja! Klik gambar untuk ubah ukuran & posisi.', 'success');
    return true;
  };

  const bodyImgInput = container.querySelector('#input-word-body-img');
  if (bodyImgInput) {
    bodyImgInput.addEventListener('change', async (e) => {
      try {
        await handleImageFilesForCanvas(e.target.files || []);
      } catch (err) {
        showToast(`Gagal mengunggah gambar: ${err.message}`, 'error');
      }
      bodyImgInput.value = '';
    });
  }

  sheetWrapper.addEventListener('paste', async (e) => {
    const pastedImages = extractClipboardImageFiles(e.clipboardData);
    const plain = e.clipboardData?.getData('text/plain');
    const html = e.clipboardData?.getData('text/html');
    if (pastedImages.length > 0 && !(plain && plain.trim() && !html)) {
      e.preventDefault();
      const refWrapper = e.target?.closest?.('.canvas-block-item') || null;
      try {
        await handleImageFilesForCanvas(pastedImages, refWrapper);
      } catch (err) {
        showToast(`Gagal menempel gambar: ${err.message}`, 'error');
      }
      return;
    }
    if (html && e.target?.closest?.('.sheet-dynamic-blocks')) {
      e.preventDefault();
      if (e.shiftKey && plain) {
        document.execCommand('insertText', false, plain);
      } else {
        const cleanHtml = sanitizePastedHtml(html);
        if (cleanHtml) {
          document.execCommand('insertHTML', false, cleanHtml);
        } else if (plain) {
          document.execCommand('insertText', false, plain);
        }
      }
      scheduleSync(container);
      updateWordCount(container);
      scheduleWordPagination(container);
    }
  });

  sheetWrapper.addEventListener('dragover', (e) => {
    if (e.dataTransfer?.types?.includes('Files')) e.preventDefault();
  });

  sheetWrapper.addEventListener('drop', async (e) => {
    const files = [...(e.dataTransfer?.files || [])].filter(f => String(f.type || '').startsWith('image/'));
    if (files.length > 0) {
      e.preventDefault();
      const refWrapper = e.target?.closest?.('.canvas-block-item') || null;
      await handleImageFilesForCanvas(files, refWrapper);
    }
  });

  // Sinkronisasi status kosong awal pada semua paragraf
  sheetWrapper.querySelectorAll('.sheet-dynamic-blocks .paragraph-box').forEach(p => syncParaEmptyAttr(p));

  sheetWrapper.addEventListener('focusin', () => {
    updateWordPageIndicators(container);
  });

  // Event Delegation: Input di dalam seluruh .sheet-dynamic-blocks lintas halaman
  sheetWrapper.addEventListener('input', (e) => {
    if (!e.target.closest('.sheet-dynamic-blocks')) return;
    const paraEl = e.target.closest('.paragraph-box');
    if (paraEl) {
      syncParaEmptyAttr(paraEl);
      if (paraEl.classList.contains('imported-field')) {
        const anchorIdx = parseInt(paraEl.dataset.anchorIndex, 10);
        const active = store.getState().activeUploadedDocx;
        if (active && active.paragraphs && !isNaN(anchorIdx)) {
          const found = active.paragraphs.find(p => p.index === anchorIdx);
          if (found) {
            found.currentText = paraEl.innerText;
            store.setActiveUploadedDocx(active);
          }
        }
      }
    }
    scheduleSync(container);
    updateWordCount(container);
    scheduleWordPagination(container);
  });

  // Event Delegation: Keydown (Backspace, Delete, Enter) pada Paragraf & Baris Tabel lintas halaman
  sheetWrapper.addEventListener('keydown', (e) => {
    if (!e.target.closest('.sheet-dynamic-blocks')) return;
    const paraEl = e.target.closest('.paragraph-box');
    if (paraEl) {
      const wrapper = paraEl.closest('.paragraph-box-wrapper');
      const plain = paraEl.innerText.replace(/[\s\u00a0\u200b]/g, '');

      // 1. Jika area teks sudah kosong dan pengguna menekan Backspace atau Delete -> Hapus kotak teks ini!
      if ((e.key === 'Backspace' || e.key === 'Delete') && plain.length === 0) {
        e.preventDefault();
        removeBlockWrapper(wrapper, e.key === 'Backspace' ? 'prev' : 'next');
        return;
      }

      // 2. Jika menekan Backspace tepat di ujung awal paragraf (termasuk lintas batas halaman)
      if (e.key === 'Backspace' && isCaretAtStart(paraEl)) {
        const allNodes = getAllBlockNodes();
        const curIdx = allNodes.indexOf(wrapper);
        const prevWrapper = curIdx > 0 ? allNodes[curIdx - 1] : null;
        if (prevWrapper && prevWrapper.classList.contains('paragraph-box-wrapper')) {
          const prevPara = prevWrapper.querySelector('.paragraph-box');
          const prevPlain = prevPara ? prevPara.innerText.replace(/[\s\u00a0\u200b]/g, '') : '';
          e.preventDefault();
          if (prevPlain.length === 0) {
            removeBlockWrapper(prevWrapper, 'next');
          } else if (prevPara) {
            const prevText = prevPara.innerText.trimEnd();
            const currText = paraEl.innerText.trimStart();
            prevPara.innerText = currText ? `${prevText} ${currText}` : prevText;
            syncParaEmptyAttr(prevPara);
            removeBlockWrapper(wrapper, 'prev');
          }
          return;
        }
      }

      // 3. Jika menekan Delete tepat di ujung akhir paragraf (termasuk lintas batas halaman)
      if (e.key === 'Delete' && isCaretAtEnd(paraEl)) {
        const allNodes = getAllBlockNodes();
        const curIdx = allNodes.indexOf(wrapper);
        const nextWrapper = (curIdx >= 0 && curIdx < allNodes.length - 1) ? allNodes[curIdx + 1] : null;
        if (nextWrapper && nextWrapper.classList.contains('paragraph-box-wrapper')) {
          const nextPara = nextWrapper.querySelector('.paragraph-box');
          const nextPlain = nextPara ? nextPara.innerText.replace(/[\s\u00a0\u200b]/g, '') : '';
          e.preventDefault();
          if (nextPlain.length === 0) {
            removeBlockWrapper(nextWrapper, 'prev');
          } else if (nextPara) {
            const currText = paraEl.innerText.trimEnd();
            const nextText = nextPara.innerText.trimStart();
            paraEl.innerText = nextText ? `${currText} ${nextText}` : currText;
            syncParaEmptyAttr(paraEl);
            removeBlockWrapper(nextWrapper, 'prev');
          }
          return;
        }
      }

      // 3B. Tekan Tab -> Sisipkan 4 spasi non-breaking agar posisi sejajar seperti Word
      if (e.key === 'Tab') {
        e.preventDefault();
        document.execCommand('insertHTML', false, '&nbsp;&nbsp;&nbsp;&nbsp;');
        scheduleSync(container);
        return;
      }

      // 4. Tekan Enter (tanpa Shift) -> Buat area teks / paragraf baru tepat di bawahnya
      if (e.key === 'Enter' && !e.shiftKey) {
        e.preventDefault();
        let textAfterCursor = '';
        const sel = window.getSelection();
        if (sel && sel.rangeCount) {
          const range = sel.getRangeAt(0);
          const postRange = range.cloneRange();
          postRange.selectNodeContents(paraEl);
          postRange.setStart(range.endContainer, range.endOffset);
          textAfterCursor = postRange.toString().trim();
          if (textAfterCursor) {
            postRange.deleteContents();
            paraEl.innerText = paraEl.innerText.trimEnd();
            syncParaEmptyAttr(paraEl);
          }
        }
        insertParagraphBlock(wrapper, 'after', textAfterCursor);
        return;
      }
    }

    // Interaksi Keyboard di dalam Baris Tabel Identitas / Jadwal
    const tableCell = e.target.closest('.identity-table-word td[contenteditable="true"]');
    if (tableCell) {
      const tr = tableCell.closest('tr');
      const tbody = tr?.closest('tbody');
      if (tr && tbody) {
        if (e.key === 'Enter' && !e.shiftKey) {
          e.preventDefault();
          const temp = document.createElement('tbody');
          temp.innerHTML = buildIdentityRowHtml({ label: 'Label Baru', value: ': ...' }).trim();
          const newRow = temp.firstElementChild;
          tr.insertAdjacentElement('afterend', newRow);
          focusAtEdge(newRow.querySelector('.id-label'), true);
          scheduleSync(container);
          reflowWordCanvasPagination(container);
          return;
        }
        if ((e.key === 'Backspace' || e.key === 'Delete')) {
          const lblText = tr.querySelector('.id-label')?.innerText.replace(/[\s\u00a0]/g, '') || '';
          const valText = tr.querySelector('.id-val')?.innerText.replace(/[:\s\u00a0]/g, '') || '';
          if (!lblText && !valText) {
            e.preventDefault();
            if (tbody.querySelectorAll('tr').length > 1) {
              const prevRow = tr.previousElementSibling || tr.nextElementSibling;
              tr.remove();
              if (prevRow) focusAtEdge(prevRow.querySelector('.id-val'), true);
              scheduleSync(container);
              scheduleWordPagination(container);
            } else {
              removeBlockWrapper(tr.closest('.sheet-identity-wrapper'), 'prev');
            }
            return;
          }
        }
      }
    }
  });

  // Event Delegation: Klik Tombol Floating pada Blok & Tabel lintas halaman
  sheetWrapper.addEventListener('click', (e) => {
    if (!e.target.closest('.sheet-dynamic-blocks')) return;
    const blockBtn = e.target.closest('[data-block-action]');
    if (blockBtn) {
      e.preventDefault();
      const action = blockBtn.dataset.blockAction;
      const wrapper = blockBtn.closest('.canvas-block-item');
      if (!wrapper) return;

      if (action === 'delete-block') {
        removeBlockWrapper(wrapper, 'prev');
        showToast('Area dihapus dari lembar kerja.', 'info');
      } else if (action === 'add-para-above') {
        insertParagraphBlock(wrapper, 'before', '');
      } else if (action === 'add-para-below') {
        insertParagraphBlock(wrapper, 'after', '');
      } else if (action === 'add-table-below') {
        insertTableBlock(wrapper, 'after');
      } else if (action === 'add-table-row') {
        const tbody = wrapper.querySelector('.identity-table-word tbody');
        if (tbody) {
          const temp = document.createElement('tbody');
          temp.innerHTML = buildIdentityRowHtml({ label: 'Rincian Baru', value: ': ...........................' }).trim();
          const newRow = temp.firstElementChild;
          tbody.appendChild(newRow);
          focusAtEdge(newRow.querySelector('.id-label'), true);
          scheduleSync(container);
          reflowWordCanvasPagination(container);
        }
      }
      return;
    }

    const gridBtn = e.target.closest('[data-grid-act]');
    if (gridBtn) {
      e.preventDefault();
      const gAct = gridBtn.dataset.gridAct;
      const wrap = gridBtn.closest('.sheet-custom-table-wrapper');
      const tbl = wrap?.querySelector('table.word-custom-grid-table');
      const tbody = tbl?.querySelector('tbody') || tbl;
      if (!wrap || !tbl || !tbody) return;

      const allTrs = [...tbody.querySelectorAll('tr')];
      const maxCols = Math.max(1, ...(allTrs.map(tr =>
        [...tr.children].reduce((sum, el) => sum + (parseInt(el.getAttribute('colspan') || '1', 10) || 1), 0)
      )));

      if (gAct === 'add-row') {
        const tr = document.createElement('tr');
        for (let c = 0; c < maxCols; c++) {
          const td = document.createElement('td');
          td.contentEditable = 'true';
          td.spellcheck = false;
          td.innerText = c === 0 ? String(allTrs.length) : '...';
          tr.appendChild(td);
        }
        tbody.appendChild(tr);
        focusAtEdge(tr.querySelector('td'), true);
      } else if (gAct === 'del-row') {
        if (allTrs.length > 1) {
          allTrs[allTrs.length - 1].remove();
        } else {
          removeBlockWrapper(wrap, 'prev');
          return;
        }
      } else if (gAct === 'add-col') {
        allTrs.forEach((tr, rIdx) => {
          const isHead = tr.dataset.header === 'true' || Boolean(tr.querySelector('th'));
          const cell = document.createElement(isHead ? 'th' : 'td');
          cell.contentEditable = 'true';
          cell.spellcheck = false;
          cell.innerText = isHead ? `Kolom ${maxCols + 1}` : '...';
          tr.appendChild(cell);
        });
      } else if (gAct === 'del-col') {
        if (maxCols <= 1) {
          removeBlockWrapper(wrap, 'prev');
          return;
        }
        allTrs.forEach(tr => {
          const last = tr.lastElementChild;
          if (last) last.remove();
        });
      } else if (gAct === 'cycle-border') {
        const order = ['grid', 'sppd', 'box', 'horizontal', 'header-only', 'none'];
        const labels = {
          grid: 'Garis Penuh (Grid)',
          sppd: 'SPPD (Tanpa Samping)',
          box: 'Bingkai Luar Saja',
          horizontal: 'Garis Horizontal',
          'header-only': 'Header & Bawah',
          none: 'Tanpa Garis'
        };
        const cur = tbl.dataset.borderStyle || 'grid';
        const next = order[(order.indexOf(cur) + 1) % order.length];
        applyTableBorderStyle(tbl, { borderStyle: next }, { editorMode: 'word' });
        tbl.dataset.borderStyle = next;
        wordTableTools?.updateForCell?.(tbl.querySelector('th, td'));
        showToast(`Gaya garis tabel: ${labels[next] || next}`, 'info');
      } else if (gAct === 'toggle-header-bg') {
        const noBg = tbl.classList.toggle('grid-no-header-bg');
        tbl.dataset.headerShading = noBg ? 'false' : 'true';
      }
      scheduleSync(container);
      updateWordCount(container);
      reflowWordCanvasPagination(container);
      return;
    }

    const rowBtn = e.target.closest('[data-row-action]');
    if (rowBtn) {
      e.preventDefault();
      const action = rowBtn.dataset.rowAction;
      const tr = rowBtn.closest('tr');
      const tbody = tr?.closest('tbody');
      if (!tr || !tbody) return;

      if (action === 'add-row-below') {
        const temp = document.createElement('tbody');
        temp.innerHTML = buildIdentityRowHtml({ label: 'Rincian', value: ': ...........................' }).trim();
        const newRow = temp.firstElementChild;
        tr.insertAdjacentElement('afterend', newRow);
        focusAtEdge(newRow.querySelector('.id-label'), true);
        scheduleSync(container);
        reflowWordCanvasPagination(container);
      } else if (action === 'delete-row') {
        if (tbody.querySelectorAll('tr').length > 1) {
          tr.remove();
          scheduleSync(container);
          scheduleWordPagination(container);
        } else {
          removeBlockWrapper(tr.closest('.sheet-identity-wrapper'), 'prev');
        }
      }
    }
  });

  // Tombol Bar Tambah Area Teks / Tabel / Judul / Sifat / TTD di Bawah Konten
  container.querySelectorAll('[data-canvas-insert]').forEach(btn => {
    btn.addEventListener('click', (e) => {
      e.preventDefault();
      const type = btn.dataset.canvasInsert;
      if (type === 'image') {
        container.querySelector('#input-word-body-img')?.click();
      } else if (type === 'divider') {
        insertDividerBlock(null, 'after');
        showToast('Garis pembatas horizontal disisipkan.', 'info');
      } else if (type === 'callout') {
        insertCalloutBlock(null, 'after');
        showToast('Kotak catatan/pengumuman disisipkan.', 'info');
      } else if (type === 'table') {
        insertTableBlock(null, 'after');
        showToast('Tabel rincian baru ditambahkan.', 'info');
      } else if (type === 'grid-table') {
        openCustomTableBuilderModal({
          allowIdentity: true,
          onInsert: (model) => {
            if (model.type === 'identityTable') {
              insertTableBlock(null, 'after', model.rows);
              showToast('Tabel rincian tanpa garis berhasil disisipkan.', 'info');
            } else {
              insertGridTableBlock(null, 'after', model);
              showToast('Tabel kustom berhasil disisipkan — klik sel mana pun untuk membuka Alat Tabel lengkap.', 'info');
            }
          }
        });
      } else if (type === 'pagebreak') {
        insertPageBreakBlock(null, 'after');
        showToast('Pemisah halaman baru (Page Break) ditambahkan.', 'info');
      } else if (type === 'title') {
        const titleSec = container.querySelector('.sheet-section-title');
        const titleEl = container.querySelector('#editable-doc-title');
        const nomorEl = container.querySelector('#editable-doc-nomor');
        if (titleSec) titleSec.classList.remove('hidden');
        if (titleEl && !titleEl.innerText.trim()) titleEl.innerText = 'SURAT DINAS';
        if (nomorEl && !nomorEl.innerText.trim()) {
          const nextNomor = store.getNextFormattedOutgoingNomor({ title: titleEl?.innerText.trim() || 'SURAT DINAS' }).nomorSurat;
          nomorEl.innerText = `Nomor: ${nextNomor}`;
        }
        container.querySelector('[data-canvas-insert="title"]')?.classList.add('hidden');
        if (titleEl) focusAtEdge(titleEl, true);
        scheduleSync(container);
        updateWordCount(container);
        scheduleWordPagination(container);
      } else if (type === 'meta') {
        const metaWrap = container.querySelector('#sheet-meta-recipient-wrapper');
        if (metaWrap) metaWrap.classList.remove('hidden');
        container.querySelector('#btn-restore-meta-recipient')?.click();
        container.querySelector('[data-canvas-insert="meta"]')?.classList.add('hidden');
      } else if (type === 'sig') {
        const sigWrap = container.querySelector('.sheet-signature-wrapper');
        const school = store.getSchoolProfile();
        const sigDate = container.querySelector('#editable-sig-date');
        const sigTitle = container.querySelector('#editable-sig-title');
        const sigName = container.querySelector('#editable-sig-name');
        const sigNip = container.querySelector('#editable-sig-nip');
        if (sigWrap) sigWrap.classList.remove('hidden');
        if (sigDate && !sigDate.innerText.trim()) {
          const todayStr = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
          sigDate.innerText = `${school.city || 'Garut'}, ${todayStr}`;
        }
        if (sigTitle && !sigTitle.innerText.trim()) sigTitle.innerText = 'Kepala Sekolah,';
        if (sigName && !sigName.innerText.trim()) sigName.innerText = school.principalName || 'Dian Nurhadian, S.Pd.';
        if (sigNip && !sigNip.innerText.trim()) {
          sigNip.innerText = formatSignerNipLine(school.principalNip);
        }
        container.querySelector('[data-canvas-insert="sig"]')?.classList.add('hidden');
        scheduleSync(container);
        updateWordCount(container);
        scheduleWordPagination(container);
      } else {
        insertParagraphBlock(null, 'after', '');
      }
    });
  });

  // Hubungkan Move Handle (panah 4-arah pojok kiri atas), Resize Cursor (col/row), & Drag Boundary MS Word
  const wordDeskEl = container.querySelector('#word-desk-container');
  attachInteractiveImages(wordDeskEl, {
    onMutate: () => {
      scheduleSync(container);
      updateWordCount(container);
      reflowWordCanvasPagination(container);
    }
  });
  attachInteractiveSignatureElements(wordDeskEl, {
    onMutate: () => {
      scheduleSync(container);
    }
  });
  // Pasang Mesin Pengeditan Tabel Penuh ala MS Word (Alat Tabel kontekstual)
  wordTableTools = attachAdvancedTableController({
    container,
    scopeEl: sheetWrapper,
    barEl: container.querySelector('#wc-table-context-bar'),
    prefix: 'wc',
    editorMode: 'word',
    tableSelector: 'table.word-custom-grid-table',
    excludeTableSelector: '.meta-perihal-table',
    getTableUnitEl: (tbl) => tbl.closest('.sheet-custom-table-wrapper') || tbl,
    onAfterMutate: () => {
      scheduleSync(container);
      updateWordCount(container);
      reflowWordCanvasPagination(container);
    },
    onDeleteTable: (_, unitEl) => {
      removeBlockWrapper(unitEl, 'prev');
    }
  });

  attachInteractiveTables({
    deskEl: wordDeskEl,
    tableSelector: '.sheet-dynamic-blocks table',
    excludeTableSelector: '.meta-perihal-table',
    getMoveUnitEl: (tbl) => tbl.closest('.canvas-block-item') || tbl,
    getDropTargets: (draggedUnit) =>
      [...sheetWrapper.querySelectorAll('.sheet-dynamic-blocks > .canvas-block-item')].filter(
        el => el !== draggedUnit
      ),
    performMove: (unitEl, targetEl, position) => {
      unitEl.removeAttribute('data-split-group');
      targetEl.insertAdjacentElement(position === 'before' ? 'beforebegin' : 'afterend', unitEl);
    },
    onSelectWholeTable: (tbl) => {
      const firstCell = tbl?.querySelector('th, td');
      if (firstCell) wordTableTools.updateForCell(firstCell);
      showToast('Seluruh isi tabel dipilih — seret ikon panah 4-arah untuk pindah posisi, atau atur lewat Alat Tabel di atas.', 'info');
    },
    onMutate: (kind) => {
      if (kind === 'delete-table' && getAllBlockNodes().length === 0) {
        insertParagraphBlock(null, 'after', '');
      }
      scheduleSync(container);
      updateWordCount(container);
      reflowWordCanvasPagination(container);
    }
  });
}

function updateWordCount(container) {
  const allBodies = [...container.querySelectorAll('.sheet-content-editable')];
  const bodyText = allBodies.map(el => el.innerText || '').join(' ');
  const words = bodyText.trim().split(/\s+/).filter(w => w.length > 0).length;
  const chars = bodyText.replace(/\s+/g, '').length;
  const countEl = container.querySelector('#status-word-count');
  if (countEl) countEl.textContent = `Kata: ${words} | Karakter: ${chars}`;
  renderWordNavPanel(container);
}

function scheduleSync(container) {
  scheduleWordPagination(container);
  clearTimeout(syncTimer);
  syncTimer = setTimeout(() => {
    if (container) {
      const updatedDoc = buildModelFromCanvas(container);
      store.setState({ document: updatedDoc }, false);
    }
  }, 400);
}

/**
 * Helper pemformatan teks kustom
 */
function applyInlineStyleToSelection(cssProp, cssValue) {
  const sel = window.getSelection();
  if (!sel.rangeCount) return;
  const range = sel.getRangeAt(0);

  if (range.collapsed) return;

  const span = document.createElement('span');
  span.style[cssProp] = cssValue;
  try {
    range.surroundContents(span);
  } catch (e) {
    // Selection crosses multiple blocks
    document.execCommand('styleWithCSS', false, true);
    if (cssProp === 'font-size') {
      document.execCommand('fontSize', false, '3');
    }
  }
}

function adjustFontSize(delta) {
  const sel = window.getSelection();
  if (!sel.rangeCount) return;
  const range = sel.getRangeAt(0);
  let parent = range.commonAncestorContainer;
  if (parent.nodeType === 3) parent = parent.parentNode;

  const currentSize = parseFloat(window.getComputedStyle(parent).fontSize) || 16;
  const newSizePt = Math.max(8, Math.min(72, Math.round((currentSize * 0.75) + delta)));
  applyInlineStyleToSelection('font-size', `${newSizePt}pt`);
}

function toggleCaseOnSelection() {
  const sel = window.getSelection();
  if (!sel.rangeCount) return;
  const range = sel.getRangeAt(0);
  const text = range.toString();
  if (!text) return;

  let converted;
  if (text === text.toUpperCase()) {
    converted = text.toLowerCase();
  } else if (text === text.toLowerCase()) {
    converted = text.replace(/\b\w/g, c => c.toUpperCase());
  } else {
    converted = text.toUpperCase();
  }

  document.execCommand('insertText', false, converted);
}

/**
 * Menyusun Document Model dari isi lembar kerja saat ini (membaca urutan blok secara dinamis & mengabaikan kotak kosong)
 */
function buildModelFromCanvas(container) {
  const state = store.getState();
  const paperSize = state.letterOptions?.paperSize === 'f4' ? 'suratDinasF4' : 'suratDinas';
  const margins = state.letterOptions?.margins || { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 };
  const showKop = state.letterOptions?.showKop !== false;

  const titleSectionEl = container.querySelector('.sheet-section-title');
  const sigWrapperEl = container.querySelector('.sheet-signature-wrapper');
  const rawTitleText = container.querySelector('#editable-doc-title')?.innerText.trim() || '';
  const nomorText = container.querySelector('#editable-doc-nomor')?.innerText.trim() || '';
  const isTitleVisible = Boolean(titleSectionEl && !titleSectionEl.classList.contains('hidden') && (rawTitleText || nomorText));
  const titleText = rawTitleText || 'Dokumen Baru';

  // Parse Sifat, Perihal & Kepada Yth
  const metaEl = container.querySelector('#editable-meta-recipient');
  const rawMetaText = metaEl ? metaEl.innerText.replace(/\u00a0/g, ' ').trim() : '';
  let metaRecipientData = { isDeleted: true, metaRows: [], recipientLines: [] };

  if (metaEl && rawMetaText.length > 0) {
    const metaRows = [];
    const recipientLines = [];

    const tableEl = metaEl.querySelector('.meta-perihal-table');
    if (tableEl) {
      tableEl.querySelectorAll('tr').forEach(tr => {
        const lbl = tr.querySelector('.meta-label')?.innerText.trim() || '';
        const val = tr.querySelector('.meta-val')?.innerText.trim().replace(/^:\s*/, '') || '';
        if (lbl || val) {
          metaRows.push({ label: lbl, value: val });
        }
      });
    }

    const addrEl = metaEl.querySelector('.recipient-address-block');
    if (addrEl) {
      const lines = addrEl.innerText.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
      recipientLines.push(...lines);
    }

    if (!tableEl && !addrEl) {
      const allLines = rawMetaText.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
      for (const line of allLines) {
        const m = line.match(/^(sifat|lampiran|perihal|hal)\s*:\s*(.*)$/i);
        if (m) {
          metaRows.push({ label: m[1].trim(), value: m[2].trim() });
        } else {
          recipientLines.push(line);
        }
      }
    }

    if (metaRows.length > 0 || recipientLines.length > 0) {
      metaRecipientData = {
        isDeleted: false,
        metaRows,
        recipientLines,
        customHtml: metaEl.innerHTML
      };
    }
  }

  // Parse signature (hanya dianggap ada bila blok tanda tangan aktif & memiliki isi)
  const sigDateStr = container.querySelector('#editable-sig-date')?.innerText.trim() || '';
  const sigTitle = container.querySelector('#editable-sig-title')?.innerText.trim().replace(/,$/, '') || '';
  const sigName = container.querySelector('#editable-sig-name')?.innerText.trim() || '';
  const sigNip = container.querySelector('#editable-sig-nip')?.innerText.trim().replace(/^NIP\.?\s*/i, '') || '';
  const isSigVisible = Boolean(sigWrapperEl && !sigWrapperEl.classList.contains('hidden') && (sigDateStr || sigTitle || sigName || sigNip));

  const kopImgEl = container.querySelector('#sheet-kop-image');
  const resolvedDocSchool = resolveDocumentSchoolProfile(
    {
      ...state.document,
      nomorSurat: nomorText,
      signerName: sigName
    },
    state.schoolProfile,
    state.kopGallery || []
  );
  const kopImageUrl = kopImgEl?.src || resolvedDocSchool?.kopImage || DEFAULT_KOP_DATA_URL;

  // Twips conversion (1 cm ≈ 567 twips)
  const twipMargins = {
    top: Math.round(margins.top * 567),
    bottom: Math.round(margins.bottom * 567),
    left: Math.round(margins.left * 567),
    right: Math.round(margins.right * 567)
  };

  const blocks = [];

  // 1. Kop Surat
  if (showKop) {
    blocks.push({
      type: 'letterKop',
      school: resolvedDocSchool,
      image: kopImageUrl,
      widthCm: 16.5,
      heightCm: 3.3
    });
  }

  // 2. Title, Nomor & Sifat/Perihal/Kepada Yth
  if (isTitleVisible) {
    blocks.push({
      type: 'letterTitle',
      title: rawTitleText,
      nomor: nomorText,
      metaRecipient: metaRecipientData.isDeleted ? null : metaRecipientData
    });
  } else if (!metaRecipientData.isDeleted) {
    blocks.push({
      type: 'letterMetaRecipient',
      ...metaRecipientData
    });
  }

  // 3. Blok Isi Dinamis lintas seluruh halaman (tabel/paragraf terbelah digabung utuh)
  const dynamicItems = collectMergedDynamicItems(container);
  let bodyBlocksAdded = 0;
  let hasInlineSigCollected = false;
  for (const item of dynamicItems) {
    if (item.type === 'paragraph') {
      bodyBlocksAdded += 1;
      blocks.push({
        type: 'paragraph',
        style: 'letterBody',
        ...(item.alignment ? { alignment: item.alignment } : {}),
        ...(item.fontSizePt ? { fontSizePt: item.fontSizePt } : {}),
        ...(item.spacingBefore !== undefined ? { spacingBefore: item.spacingBefore } : {}),
        ...(item.spacingAfter !== undefined ? { spacingAfter: item.spacingAfter } : {}),
        ...(item.firstLineIndentCm ? { firstLineIndentCm: item.firstLineIndentCm } : {}),
        ...(item.leftIndentCm ? { leftIndentCm: item.leftIndentCm } : {}),
        text: item.text,
        runs: Array.isArray(item.runs) && item.runs.length > 0 ? item.runs : [{ text: item.text }]
      });
    } else if (item.type === 'letterSignature') {
      hasInlineSigCollected = true;
      blocks.push({
        type: 'letterSignature',
        city: item.city,
        date: item.date,
        title: item.title,
        name: item.name,
        nip: item.nip
      });
    } else if (item.type === 'list') {
      bodyBlocksAdded += 1;
      blocks.push({
        type: 'list',
        ordered: item.ordered,
        listStyle: item.listStyle,
        ...(item.startAt > 1 ? { startAt: item.startAt } : {}),
        items: item.items
      });
    } else if (item.type === 'identityTable') {
      bodyBlocksAdded += 1;
      blocks.push({
        type: 'identityTable',
        ...(Array.isArray(item.colWidthsPct) && item.colWidthsPct.length >= 2 ? { colWidthsPct: item.colWidthsPct } : {}),
        rows: item.rows
      });
    } else if (item.type === 'table') {
      bodyBlocksAdded += 1;
      blocks.push({
        type: 'table',
        borderStyle: item.borderStyle || 'grid',
        ...(item.borderLine && item.borderLine !== 'solid' ? { borderLine: item.borderLine } : {}),
        ...(item.borderWidthPx && item.borderWidthPx !== 1 ? { borderWidthPx: item.borderWidthPx } : {}),
        ...(item.borderColor && item.borderColor.toUpperCase() !== '#000000' ? { borderColor: item.borderColor } : {}),
        ...(item.tableAlign && item.tableAlign !== 'left' ? { tableAlign: item.tableAlign } : {}),
        ...(item.cellPadding && item.cellPadding !== 'normal' ? { cellPadding: item.cellPadding } : {}),
        headerRow: item.headerRow !== false,
        headerShading: item.headerShading !== false,
        ...(item.headerBold === false ? { headerBold: false } : {}),
        ...(Array.isArray(item.colWidthsPct) ? { colWidthsPct: item.colWidthsPct } : {}),
        ...(item.tableWidthPct ? { tableWidthPct: item.tableWidthPct } : {}),
        rows: item.rows
      });
    } else if (item.type === 'pageBreak') {
      bodyBlocksAdded += 1;
      blocks.push({ type: 'pageBreak' });
    } else if (item.type === 'image' && item.src) {
      bodyBlocksAdded += 1;
      blocks.push({
        type: 'image',
        src: item.src,
        widthCm: item.widthCm,
        heightCm: item.heightCm,
        alignment: item.alignment || 'center',
        caption: item.caption || '',
        border: Boolean(item.border)
      });
    } else if (item.type === 'divider') {
      bodyBlocksAdded += 1;
      blocks.push({ type: 'divider', ...(item.double ? { double: true } : {}) });
    } else if (item.type === 'callout') {
      bodyBlocksAdded += 1;
      blocks.push({ type: 'callout', alignment: item.alignment || 'left', runs: item.runs });
    }
  }

  // 4. Signature Block (bila aktif di bagian bawah & belum disimpan inline)
  if (isSigVisible && !hasInlineSigCollected) {
    blocks.push({
      type: 'letterSignature',
      city: sigDateStr.split(',')[0]?.trim() || resolvedDocSchool?.city || state.schoolProfile?.city || 'Garut',
      date: sigDateStr.split(',')[1]?.trim() || new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' }),
      title: sigTitle || 'Kepala Sekolah',
      name: sigName || resolvedDocSchool?.principalName || state.schoolProfile?.principalName || 'Dian Nurhamdani, S.Pd.',
      nip: sigNip
    });
  }

  const hasAnyContent = Boolean(isTitleVisible || !metaRecipientData.isDeleted || isSigVisible || hasInlineSigCollected || bodyBlocksAdded > 0);
  if (bodyBlocksAdded === 0 && !isTitleVisible && !isSigVisible && !hasInlineSigCollected) {
    blocks.push({
      type: 'paragraph',
      style: 'letterBody',
      text: '',
      runs: [{ text: '' }]
    });
  }

  const normSetup = normalizePageSetupOptions(state.letterOptions || {});

  return {
    targetUnitId: resolvedDocSchool?.unitId || state.schoolProfile?.unitId || 'smk',
    meta: {
      title: rawTitleText || titleText,
      author: resolvedDocSchool?.schoolName || sigName || state.schoolProfile?.principalName || 'SMK IT Al-Hawari',
      year: new Date().getFullYear().toString()
    },
    profile: paperSize,
    paperSize: normSetup.paperSize,
    orientation: normSetup.orientation,
    customMargins: twipMargins,
    fontFamily: normSetup.fontFamily,
    fontSize: normSetup.fontSize,
    lineSpacing: normSetup.lineSpacing,
    paragraphSpacing: normSetup.paragraphSpacing,
    pageNumbering: normSetup.pageNumbering,
    headerFooter: normSetup.headerFooter,
    watermark: normSetup.watermark,
    pageSetup: normSetup,
    isBlankDraft: !hasAnyContent,
    ...(state.document?.verification ? { verification: state.document.verification } : {}),
    letterData: {
      ...(state.document?.letterData?.templateId ? { templateId: state.document.letterData.templateId } : {}),
      schoolProfile: resolvedDocSchool,
      kopImage: kopImageUrl,
      metaRecipientDeleted: metaRecipientData.isDeleted,
      options: normSetup
    },
    blocks
  };
}

/**
 * Helper menyusun HTML dalam blok Sifat, Perihal & Kepada Yth
 */
function buildMetaRecipientInnerHtml(metaRows = [], recipientLines = []) {
  const hasMeta = Array.isArray(metaRows) && metaRows.length > 0;
  const hasRecipient = Array.isArray(recipientLines) && recipientLines.length > 0;
  if (!hasMeta && !hasRecipient) return '';

  const metaTableHtml = hasMeta ? `
    <table class="meta-perihal-table">
      <tbody>
        ${metaRows.map(r => {
          const lbl = (r.label || '').trim();
          const val = (r.value || '').trim().replace(/^:\s*/, '');
          const isPerihal = /^(perihal|hal)$/i.test(lbl);
          return `
            <tr>
              <td class="meta-label">${escapeHtml(lbl)}</td>
              <td class="meta-colon">:</td>
              <td class="meta-val">${isPerihal ? `<b><i>${escapeHtml(val)}</i></b>` : escapeHtml(val)}</td>
            </tr>
          `;
        }).join('')}
      </tbody>
    </table>
  ` : '';

  const recipientHtml = hasRecipient ? `
    <div class="recipient-address-block">
      ${recipientLines.map(line => {
        const t = (line || '').trim();
        const isDi = /^di$/i.test(t);
        const isLine = /^_{3,}$/.test(t);
        return `<div class="${isDi ? 'recipient-di' : (isLine ? 'recipient-line' : '')}">${escapeHtml(t)}</div>`;
      }).join('')}
    </div>
  ` : '';

  return `${metaTableHtml}${recipientHtml}`;
}

/**
 * Memasukkan hasil AI Copilot langsung ke lembar kerja Word secara dinamis (tanpa meninggalkan kotak kosong)
 */
function applyAiResultToCanvas(container, aiResult) {
  const stForUnit = store.getState();
  const baseSchool = stForUnit.schoolProfile;
  const aiUnitId = aiResult?._targetUnitId
    || aiResult?.targetUnit
    || detectTargetUnitFromText(`${aiResult?.letterTitle || ''} ${aiResult?.nomorSurat || ''} ${aiResult?.signer?.name || ''}`, null)
    || baseSchool?.unitId
    || 'smk';
  const targetSchool = aiResult?._targetSchoolProfile
    || resolveSchoolProfileForUnit(aiUnitId, baseSchool, stForUnit.kopGallery || []);

  if (aiResult?.templatePreset === 'surat_tugas_sppd') {
    const optsNow = store.getLetterOptions();
    const targetPaperSize = aiResult.paperSize || 'f4';
    const sppdDoc = buildSuratTugasSppdDocModel(
      aiResult.formData || aiResult,
      targetSchool,
      { ...optsNow, paperSize: targetPaperSize }
    );
    sppdDoc.targetUnitId = targetSchool.unitId;
    store.updateLetterOptions({ paperSize: targetPaperSize });
    syncGlobalPrintPageStyle(store.getLetterOptions());
    store.setActiveVaultId(null, 'standard');
    store.setState({
      activeUploadedDocx: null,
      docxViewMode: 'canvas',
      document: sppdDoc
    }, true);
    renderWordCanvas(container);
    showToast(`Paket Surat Tugas & SPPD (${targetSchool.unitLabel || targetSchool.schoolName}) berhasil diterapkan langsung di Lembar Kerja!`, 'success');
    return;
  }

  const extractedSetup = extractPageSetupFromAiPayload(aiResult, store.getLetterOptions());
  if (extractedSetup) {
    store.updateLetterOptions(extractedSetup.partial);
    syncGlobalPrintPageStyle(store.getLetterOptions());
  }

  const kopImgEl = container.querySelector('#sheet-kop-image');
  if (kopImgEl && targetSchool?.kopImage) {
    kopImgEl.src = targetSchool.kopImage;
  }

  const titleSectionEl = container.querySelector('.sheet-section-title');
  const sigWrapperEl = container.querySelector('.sheet-signature-wrapper');
  const titleEl = container.querySelector('#editable-doc-title');
  const nomorEl = container.querySelector('#editable-doc-nomor');
  const letterTitle = aiResult.letterTitle || 'SURAT DINAS';
  const smartNomor = formatSmartNomorSurat({
    rawNomor: aiResult.nomorSurat || '',
    contextText: `${letterTitle} ${aiResult.hal || ''} ${aiResult.perihal || ''} ${aiResult.title || ''}`,
    forcedTypeCode: aiResult.kodeJenisSurat || '',
    sequenceNumber: store.getNextOutgoingSequence(),
    schoolCode: getSchoolCodeFromProfile(targetSchool),
    numberingPattern: targetSchool?.numberingPattern || '',
    numberingPatternCustomized: Boolean(targetSchool?.numberingPatternCustomized)
  });

  if (titleSectionEl) titleSectionEl.classList.remove('hidden');
  if (titleEl) titleEl.innerText = letterTitle;
  if (nomorEl) nomorEl.innerText = `Nomor: ${smartNomor}`;

  // Sifat, Perihal & Kepada Yth
  const metaEl = container.querySelector('#editable-meta-recipient');
  const metaWrapper = container.querySelector('#sheet-meta-recipient-wrapper');
  if (metaEl) {
    const btnClear = container.querySelector('#btn-clear-meta-recipient');
    const btnRestore = container.querySelector('#btn-restore-meta-recipient');
    if (aiResult.hideMetaRecipient === true) {
      metaEl.innerHTML = '';
      if (metaWrapper) {
        metaWrapper.classList.add('is-empty', 'hidden');
      }
      if (btnClear) btnClear.classList.add('hidden');
      if (btnRestore) btnRestore.classList.remove('hidden');
    } else {
      const sifatVal = aiResult.sifat || 'Penting';
      const perihalVal = aiResult.hal || aiResult.perihal || aiResult.title || 'Undangan Rapat';
      const tujuanVal = aiResult.tujuan
        ? (aiResult.tujuan.toLowerCase().startsWith('yth') ? aiResult.tujuan : `Yth. ${aiResult.tujuan}`)
        : 'Yth. ...............';
      metaEl.innerHTML = buildMetaRecipientInnerHtml(
        [
          { label: 'Sifat', value: sifatVal },
          { label: 'Perihal', value: perihalVal }
        ],
        [
          'Kepada',
          tujuanVal,
          '__________________',
          'Di',
          'Tempat'
        ]
      );
      if (metaWrapper) {
        metaWrapper.classList.remove('is-empty');
        metaWrapper.classList.remove('hidden');
      }
      if (btnClear) btnClear.classList.remove('hidden');
      if (btnRestore) btnRestore.classList.add('hidden');
    }
  }

  // Render blok isi (paragraf, tabel rincian, tabel grid, & page break) sesuai urutan asli dari AI
  collapseToSingleWordPage(container);
  const dynamicContainer = container.querySelector('#sheet-dynamic-blocks');
  if (dynamicContainer && Array.isArray(aiResult.blocks)) {
    const htmlParts = [];
    for (const b of aiResult.blocks) {
      if (!b || !b.type) continue;
      if (b.type === 'pageBreak') {
        htmlParts.push(buildPageBreakBlockHtml());
      } else if (b.type === 'heading' && b.text) {
        htmlParts.push(buildParagraphBlockHtml({
          text: String(b.text).trim(),
          alignment: b.alignment || 'left',
          isBold: true
        }));
      } else if (b.type === 'list' && Array.isArray(b.items)) {
        b.items.forEach((it, idx) => {
          htmlParts.push(buildParagraphBlockHtml({
            text: `${b.ordered !== false ? `${idx + 1}. ` : '• '}${String(it)}`,
            alignment: 'left'
          }));
        });
      } else if (b.type === 'paragraph') {
        const text = (b.text || '').trim();
        if (text) {
          htmlParts.push(buildParagraphBlockHtml({
            text,
            alignment: b.alignment || 'justify',
            isBold: Boolean(b.bold)
          }));
        }
      } else if (b.type === 'identityTable' && Array.isArray(b.rows) && b.rows.length > 0) {
        htmlParts.push(buildIdentityTableBlockHtml(b.rows));
      } else if (b.type === 'table' && Array.isArray(b.rows) && b.rows.length > 0) {
        htmlParts.push(buildCustomGridTableBlockHtml(b));
      }
    }
    if (htmlParts.length > 0) {
      dynamicContainer.innerHTML = htmlParts.join('');
    }
  }

  // Update date & pastikan blok TTD terlihat serta terisi dari profil sekolah target unit AI (SMP/SMK)
  const schoolSig = targetSchool || store.getState().schoolProfile || {};
  const aiSig = aiResult?.signer || {};
  const sigDateEl = container.querySelector('#editable-sig-date');
  const sigTitleEl = container.querySelector('#editable-sig-title');
  const sigNameEl = container.querySelector('#editable-sig-name');
  const sigNipEl = container.querySelector('#editable-sig-nip');
  if (sigWrapperEl) sigWrapperEl.classList.remove('hidden');
  const dateText = aiSig.date || aiResult.tanggalSurat || new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
  const cityText = aiSig.city || schoolSig.city || 'Garut';
  if (sigDateEl && (aiSig.date || aiResult.tanggalSurat || !sigDateEl.innerText.trim())) {
    sigDateEl.innerText = `${cityText}, ${dateText}`;
  }
  if (sigTitleEl) {
    sigTitleEl.innerText = `${aiSig.title || schoolSig.principalTitle || 'Kepala Sekolah'},`;
  }
  if (sigNameEl) {
    sigNameEl.innerText = aiSig.name || schoolSig.principalName || 'Dian Nurhamdani, S.Pd.';
  }
  if (sigNipEl) {
    sigNipEl.innerText = formatSignerNipLine(aiSig.nip && aiSig.nip !== '-' ? aiSig.nip : schoolSig.principalNip);
  }

  container.querySelector('[data-canvas-insert="title"]')?.classList.add('hidden');
  container.querySelector('[data-canvas-insert="meta"]')?.classList.add('hidden');
  container.querySelector('[data-canvas-insert="sig"]')?.classList.add('hidden');

  const syncedModel = buildModelFromCanvas(container);
  syncedModel.targetUnitId = schoolSig.unitId || aiUnitId;
  syncedModel.letterData = {
    ...(syncedModel.letterData || {}),
    schoolProfile: schoolSig,
    kopImage: schoolSig.kopImage || syncedModel.letterData?.kopImage
  };
  const kopIdx = (syncedModel.blocks || []).findIndex(b => b.type === 'letterKop');
  if (kopIdx >= 0) {
    syncedModel.blocks[kopIdx] = {
      ...syncedModel.blocks[kopIdx],
      school: schoolSig,
      image: schoolSig.kopImage || syncedModel.blocks[kopIdx].image
    };
  }
  store.clearActiveUploadedDocx();
  store.setState({ document: syncedModel, docxViewMode: 'canvas' }, true);
  scheduleSync(container);
  updateWordCount(container);
  reflowWordCanvasPagination(container);
}

/**
 * Mengekstrak snapshot isi lembar kerja saat ini sesuai urutan blok dinamis di kanvas
 */
function extractCanvasSnapshot(container) {
  const titleText = container.querySelector('#editable-doc-title')?.innerText.trim() || 'SURAT DINAS';
  const nomorText = container.querySelector('#editable-doc-nomor')?.innerText.trim() || '';

  const metaEl = container.querySelector('#editable-meta-recipient');
  const metaWrapper = container.querySelector('#sheet-meta-recipient-wrapper');
  const isMetaDeleted = !metaEl || metaWrapper?.classList.contains('is-empty') || !metaEl.innerText.trim();

  let sifat = 'Penting';
  let hal = 'Undangan Rapat';
  let tujuan = 'Yth. ...............';

  if (!isMetaDeleted && metaEl) {
    metaEl.querySelectorAll('.meta-perihal-table tr').forEach(tr => {
      const lbl = tr.querySelector('.meta-label')?.innerText.trim().toLowerCase() || '';
      const val = tr.querySelector('.meta-val')?.innerText.trim() || '';
      if (lbl.includes('sifat')) sifat = val;
      if (lbl.includes('perihal') || lbl.includes('hal')) hal = val;
    });
    const addrEl = metaEl.querySelector('.recipient-address-block');
    if (addrEl) {
      const lines = addrEl.innerText.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
      const ythLine = lines.find(l => /^yth/i.test(l));
      if (ythLine) tujuan = ythLine;
    }
  }

  const blocks = collectMergedDynamicItems(container);

  const school = store.getEffectiveSchoolForDocument();
  const todayId = new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' });
  const sigDateStr = container.querySelector('#editable-sig-date')?.innerText.trim() || `${school.city || 'Garut'}, ${todayId}`;
  const sigTitle = container.querySelector('#editable-sig-title')?.innerText.trim().replace(/,$/, '') || 'Kepala Sekolah';
  const sigName = container.querySelector('#editable-sig-name')?.innerText.trim() || school.principalName || 'Dian Nurhamdani, S.Pd.';
  const sigNip = container.querySelector('#editable-sig-nip')?.innerText.trim() || (school.principalNip || '-');

  return {
    letterTitle: titleText,
    nomorSurat: nomorText.replace(/^Nomor:\s*/i, ''),
    hideMetaRecipient: isMetaDeleted,
    sifat,
    hal,
    tujuan,
    blocks,
    signer: {
      city: sigDateStr.split(',')[0]?.trim() || 'Garut',
      date: sigDateStr.split(',')[1]?.trim() || sigDateStr,
      title: sigTitle,
      name: sigName,
      nip: sigNip
    }
  };
}

/**
 * Menerapkan hasil pengeditan AI langsung ke lembar kerja dengan mempertahankan urutan blok dinamis
 */
function applyEditedResultToCanvas(container, edited, prevSnapshot) {
  const state = store.getState();
  const targetUnit = edited?._targetUnitId
    || edited?.targetUnit
    || detectTargetUnitFromText(`${edited?.letterTitle || ''} ${edited?.nomorSurat || ''} ${edited?.signer?.name || ''}`, null);
  const school = targetUnit
    ? resolveSchoolProfileForUnit(targetUnit, state.schoolProfile, state.kopGallery || [])
    : store.getEffectiveSchoolForDocument();
  const baseOpts = store.getLetterOptions();
  const extractedSetup = extractPageSetupFromAiPayload(edited, baseOpts);
  if (extractedSetup) {
    store.updateLetterOptions(extractedSetup.partial);
    syncGlobalPrintPageStyle(store.getLetterOptions());
  }
  const opts = extractedSetup ? extractedSetup.full : normalizePageSetupOptions(baseOpts);

  const finalTitle = (edited.letterTitle || prevSnapshot.letterTitle || 'SURAT DINAS').trim();
  const rawNomor = (edited.nomorSurat || prevSnapshot.nomorSurat || '').trim();
  const nextSeq = store.getNextOutgoingSequence();
  const schoolCode = getSchoolCodeFromProfile(school);
  const smartNomor = edited.kodeJenisSurat
    ? formatSmartNomorSurat({
        rawNomor,
        forcedTypeCode: edited.kodeJenisSurat,
        sequenceNumber: nextSeq,
        schoolCode,
        numberingPattern: school?.numberingPattern || '',
        numberingPatternCustomized: Boolean(school?.numberingPatternCustomized)
      })
    : (normalizeLegacySuratTugasNomor(rawNomor.replace(/^Nomor:\s*/i, ''), school?.unitId) || formatSmartNomorSurat({
        rawNomor,
        contextText: finalTitle,
        sequenceNumber: nextSeq,
        schoolCode,
        numberingPattern: school?.numberingPattern || '',
        numberingPatternCustomized: Boolean(school?.numberingPatternCustomized)
      }));

  const hideMeta = edited.hideMetaRecipient !== undefined ? Boolean(edited.hideMetaRecipient) : Boolean(prevSnapshot.hideMetaRecipient);
  const sifatVal = edited.sifat || prevSnapshot.sifat || 'Penting';
  const halVal = edited.hal || edited.perihal || prevSnapshot.hal || 'Undangan Rapat';
  const tujuanRaw = edited.tujuan || prevSnapshot.tujuan || 'Yth. ...............';
  const tujuanFormatted = tujuanRaw.toLowerCase().startsWith('yth') ? tujuanRaw : `Yth. ${tujuanRaw}`;

  const metaRecipientObj = hideMeta ? { isDeleted: true, metaRows: [], recipientLines: [] } : {
    isDeleted: false,
    metaRows: [
      { label: 'Sifat', value: sifatVal },
      { label: 'Perihal', value: halVal }
    ],
    recipientLines: [
      'Kepada',
      tujuanFormatted,
      '__________________',
      'Di',
      'Tempat'
    ]
  };

  const newBlocks = [];
  if (opts.showKop !== false) {
    newBlocks.push({
      type: 'letterKop',
      school,
      image: school?.kopImage || state.schoolProfile?.kopImage || DEFAULT_KOP_DATA_URL
    });
  }

  newBlocks.push({
    type: 'letterTitle',
    title: finalTitle.toUpperCase(),
    nomor: `Nomor: ${smartNomor}`,
    metaRecipient: hideMeta ? null : metaRecipientObj
  });

  // Pertahankan urutan asli setiap blok (paragraf, tabel rincian, tabel grid/SPPD, list, & pageBreak)
  const sourceBlocks = Array.isArray(edited.blocks) && edited.blocks.length > 0 ? edited.blocks : prevSnapshot.blocks;
  newBlocks.push(...convertAiBlocksToDocumentBlocks(sourceBlocks));

  const sig = edited.signer || prevSnapshot.signer || {};
  newBlocks.push({
    type: 'letterSignature',
    city: sig.city || 'Garut',
    date: sig.date || '14 November 2026',
    title: sig.title || 'Kepala Sekolah',
    name: sig.name || school.principalName || 'Dian Nurhadian, S.Pd.',
    nip: sig.nip || '-'
  });

  const updatedDocModel = {
    meta: {
      title: finalTitle,
      author: sig.name || school.principalName || 'SMK IT Al-Hawari',
      year: new Date().getFullYear().toString()
    },
    profile: opts.paperSize === 'f4' ? 'suratDinasF4' : 'suratDinas',
    paperSize: opts.paperSize || 'a4',
    orientation: opts.orientation || 'portrait',
    customMargins: opts.margins,
    fontFamily: opts.fontFamily,
    fontSize: opts.fontSize,
    lineSpacing: opts.lineSpacing,
    paragraphSpacing: opts.paragraphSpacing,
    pageNumbering: opts.pageNumbering,
    headerFooter: opts.headerFooter,
    watermark: opts.watermark,
    pageSetup: opts,
    ...(state.document?.verification ? { verification: state.document.verification } : {}),
    ...(state.document?.qrPlacement ? { qrPlacement: state.document.qrPlacement } : {}),
    targetUnitId: school?.unitId || state.schoolProfile?.unitId || 'smk',
    letterData: {
      schoolProfile: school,
      kopImage: school?.kopImage || state.schoolProfile?.kopImage || DEFAULT_KOP_DATA_URL,
      metaRecipientDeleted: hideMeta,
      options: opts
    },
    blocks: newBlocks
  };

  store.clearActiveUploadedDocx();
  store.setState({ document: updatedDocModel, docxViewMode: 'canvas' }, true);
  renderWordCanvas(container);
}

function bindRecordOutgoingModal(container) {
  const modal = container.querySelector('#modal-record-outgoing');
  if (!modal) return;

  const triggerButtons = [
    container.querySelector('#btn-record-outgoing'),
    container.querySelector('#btn-quick-record-outgoing'),
    container.querySelector('#btn-banner-record-outgoing'),
    container.querySelector('#btn-post-print-record')
  ].filter(Boolean);

  const postPrintBar = container.querySelector('#post-print-outgoing-bar');
  const btnClosePostPrint = container.querySelector('#btn-close-post-print');
  if (btnClosePostPrint && postPrintBar) {
    btnClosePostPrint.addEventListener('click', () => postPrintBar.classList.add('hidden'));
  }

  const btnClose = container.querySelector('#btn-close-outgoing-modal');
  const btnCancel = container.querySelector('#btn-cancel-record-outgoing');
  const btnConfirm = container.querySelector('#btn-confirm-record-outgoing');
  const btnQrOnly = container.querySelector('#btn-record-qr-only');
  const btnSaveOnly = container.querySelector('#btn-record-save-only');
  const btnSaveVault = container.querySelector('#btn-record-save-vault');
  const statusBadgeEl = container.querySelector('#out-modal-status-badge');
  const headerQrIdEl = container.querySelector('#word-auth-header-qrid');
  const tipNoteEl = container.querySelector('#word-out-tip-note');
  const warnBoxEl = container.querySelector('#word-placeholder-warn');
  const warnHeadingEl = container.querySelector('#word-placeholder-heading');
  const warnListEl = container.querySelector('#word-placeholder-list');
  const btnFillPlaceholder = container.querySelector('#word-btn-fill-placeholder');
  const lockReasonEl = container.querySelector('#word-lock-reason');
  const errorBoxEl = container.querySelector('#word-auth-error-box');
  const footerMainEl = container.querySelector('#word-auth-footer-main');
  const footerConfirmEl = container.querySelector('#word-auth-footer-confirm');
  const btnConfirmBack = container.querySelector('#word-confirm-back');
  const btnConfirmLock = container.querySelector('#word-confirm-lock');
  const seqBadge = container.querySelector('#out-seq-badge');
  const inputNomor = container.querySelector('#input-out-nomor');
  const selectType = container.querySelector('#select-out-type-code');
  const inputTitle = container.querySelector('#input-out-title');
  const inputRecipient = container.querySelector('#input-out-recipient');
  const inputDate = container.querySelector('#input-out-date');
  const inputPerihal = container.querySelector('#input-out-perihal');
  let cleanupOutScan = null;
  let cleanupWordA11y = null;
  let unsubWordStore = null;
  let isWordModalBusy = false;
  let isWordConfirmingLock = false;
  let lastWordPlaceholderScan = { hasPlaceholders: false, items: [] };

  const showWordInlineError = (msg = '') => {
    if (!errorBoxEl) return;
    if (msg) {
      errorBoxEl.textContent = msg;
      errorBoxEl.classList.remove('hidden');
    } else {
      errorBoxEl.textContent = '';
      errorBoxEl.classList.add('hidden');
    }
  };

  const setWordConfirmStep = (open) => {
    isWordConfirmingLock = Boolean(open);
    if (footerMainEl) footerMainEl.classList.toggle('hidden', isWordConfirmingLock);
    if (footerConfirmEl) footerConfirmEl.classList.toggle('hidden', !isWordConfirmingLock);
    if (isWordConfirmingLock) btnConfirmLock?.focus();
  };

  const closeModal = (resetClearFlag = true) => {
    if (isWordModalBusy) return;
    setWordConfirmStep(false);
    showWordInlineError('');
    if (typeof cleanupOutScan === 'function') {
      cleanupOutScan();
      cleanupOutScan = null;
    }
    if (typeof cleanupWordA11y === 'function') {
      cleanupWordA11y();
      cleanupWordA11y = null;
    }
    if (typeof unsubWordStore === 'function') {
      unsubWordStore();
      unsubWordStore = null;
    }
    modal.classList.add('hidden');
    if (resetClearFlag) {
      container.__clearCanvasAfterOutgoing = false;
    }
  };
  if (btnClose) btnClose.addEventListener('click', () => closeModal(true));
  if (btnCancel) btnCancel.addEventListener('click', () => closeModal(true));
  if (btnSaveVault) {
    btnSaveVault.addEventListener('click', () => {
      if (isWordModalBusy) return;
      closeModal(true);
      performWordSave(container, { clearAfterSave: false });
    });
  }
  if (btnFillPlaceholder) {
    btnFillPlaceholder.addEventListener('click', () => {
      const firstRaw = lastWordPlaceholderScan.items?.[0]?.raw || '';
      closeModal(true);
      requestAnimationFrame(() => {
        const jumped = jumpToFirstBracketPlaceholder(container, firstRaw);
        if (!jumped) {
          showToast('Silakan lengkapi teks bertanda kurung siku [ ... ] di dokumen.', 'info');
        }
      });
    });
  }
  if (btnConfirmBack) {
    btnConfirmBack.addEventListener('click', () => {
      setWordConfirmStep(false);
      btnConfirm?.focus();
    });
  }

  // Klik di luar area kartu modal untuk menutup
  modal.addEventListener('click', (e) => {
    if (e.target === modal) closeModal(true);
  });

  const getActiveSnapshotOrDomModel = () => {
    const state = store.getState();
    const hasDomCanvas = Boolean(container.querySelector('#editable-doc-title') || container.querySelector('#sheet-dynamic-blocks'));
    if (hasDomCanvas) {
      return buildModelFromCanvas(container);
    }
    // Jika sedang di mode "Asli Word" (native_preview), ambil dari model state / activeUploadedDocx
    if (state.document && Array.isArray(state.document.blocks)) {
      return JSON.parse(JSON.stringify(state.document));
    }
    return buildModelFromCanvas(container);
  };

  const extractBestTitle = () => {
    const domTitle = container.querySelector('#editable-doc-title')?.innerText.trim();
    if (domTitle) return domTitle;
    const state = store.getState();
    const titleBlock = state.document?.blocks?.find(b => b.type === 'letterTitle');
    return titleBlock?.title || state.activeUploadedDocx?.parsedMeta?.title || 'SURAT DINAS';
  };

  const extractBestNomorRaw = () => {
    const domNomor = container.querySelector('#editable-doc-nomor')?.innerText.trim();
    if (domNomor) return domNomor;
    const state = store.getState();
    const titleBlock = state.document?.blocks?.find(b => b.type === 'letterTitle');
    return titleBlock?.nomor || state.activeUploadedDocx?.parsedMeta?.nomor || '';
  };

  const extractBestRecipient = () => {
    // 1. Cek baris tabel identitas di DOM yang mengandung "Nama"
    let foundName = '';
    container.querySelectorAll('.identity-table-word tr').forEach(tr => {
      if (foundName) return;
      const lbl = tr.querySelector('.id-label')?.innerText.trim().toLowerCase() || '';
      const val = tr.querySelector('.id-val')?.innerText.replace(/^:\s*/, '').trim() || '';
      if (lbl.includes('nama') && val && !/^\[.*\]$/.test(val) && !/^\.+$/.test(val)) {
        foundName = val;
      }
    });
    if (foundName) return foundName;

    // 2. Cek tujuan di Kepada Yth pada DOM
    const addrEl = container.querySelector('#editable-meta-recipient .recipient-address-block');
    if (addrEl) {
      const yth = addrEl.innerText
        .split(/\r?\n/)
        .map(s => s.trim())
        .find(l => /^yth/i.test(l) && !/\.{3,}/.test(l));
      if (yth) return yth.replace(/^yth\.?\s*/i, '').trim();
    }

    // 3. Fallback ke state model (untuk mode Asli Word)
    const state = store.getState();
    const idTable = state.document?.blocks?.find(b => b.type === 'identityTable');
    if (idTable && Array.isArray(idTable.rows)) {
      const nameRow = idTable.rows.find(r => (r.label || '').toLowerCase().includes('nama'));
      if (nameRow) {
        const cleanVal = String(nameRow.value || '').replace(/^:\s*/, '').trim();
        if (cleanVal && !/^\[.*\]$/.test(cleanVal)) return cleanVal;
      }
    }
    return '';
  };

  const extractBestPerihal = (fallbackTitle) => {
    let foundPerihal = '';
    container.querySelectorAll('#editable-meta-recipient .meta-perihal-table tr').forEach(tr => {
      const lbl = tr.querySelector('.meta-label')?.innerText.trim().toLowerCase() || '';
      const val = tr.querySelector('.meta-val')?.innerText.trim() || '';
      if ((lbl.includes('perihal') || lbl.includes('hal')) && val) {
        foundPerihal = val;
      }
    });
    if (foundPerihal) return foundPerihal;

    const state = store.getState();
    const titleBlock = state.document?.blocks?.find(b => b.type === 'letterTitle');
    const metaPerihal = titleBlock?.metaRecipient?.metaRows?.find(r => /perihal|hal/i.test(r.label || ''));
    return metaPerihal?.value || fallbackTitle || 'Surat Dinas';
  };

  let currentSeqInfo = null;

  const refreshNomorPreview = (forcedCode = '') => {
    const titleVal = inputTitle?.value || '';
    const perihalVal = inputPerihal?.value || '';
    const rawNomor = extractBestNomorRaw();
    const docSchool = store.getEffectiveSchoolForDocument();
    currentSeqInfo = store.getNextFormattedOutgoingNomor({
      title: titleVal,
      perihal: perihalVal,
      currentNomor: rawNomor,
      forcedTypeCode: forcedCode,
      schoolProfile: docSchool
    });
    if (seqBadge) seqBadge.textContent = `#${String(currentSeqInfo.sequenceNumber).padStart(3, '0')}`;
    if (inputNomor) inputNomor.value = currentSeqInfo.nomorSurat;
    if (selectType && currentSeqInfo?.typeCode && selectType.value !== currentSeqInfo.typeCode) {
      selectType.value = currentSeqInfo.typeCode;
    }
  };

  const refreshWordPlaceholderState = () => {
    lastWordPlaceholderScan = scanDocumentBracketPlaceholders({
      rootEl: container,
      docModel: getActiveSnapshotOrDomModel()
    });
    const blocked = lastWordPlaceholderScan.hasPlaceholders;
    if (warnBoxEl) warnBoxEl.classList.toggle('hidden', !blocked);
    if (warnHeadingEl) warnHeadingEl.textContent = lastWordPlaceholderScan.headingText;
    if (warnListEl) warnListEl.textContent = lastWordPlaceholderScan.summaryText;
    if (lockReasonEl) lockReasonEl.classList.toggle('hidden', !blocked);
    if (btnConfirm && !isWordModalBusy) {
      btnConfirm.disabled = blocked;
      btnConfirm.title = blocked ? `Lengkapi dulu: ${lastWordPlaceholderScan.summaryText}` : '';
    }
    if (blocked && isWordConfirmingLock) setWordConfirmStep(false);
  };

  const syncConfirmBtnLabel = () => {
    const existingVer = store.getState().document?.verification || null;
    const hasUnlockedCanvasQr = Boolean(
      existingVer?.isVerifiedSah
      && existingVer?.qrDataUrl
      && !existingVer?.outgoingId
    );
    const shouldClearAfterSave = Boolean(container.__clearCanvasAfterOutgoing);
    const { requiresAcc: reqAcc } = readSelectedSignerRoleFromRoot(modal, 'out-signer-role');
    if (btnQrOnly) {
      btnQrOnly.style.display = (shouldClearAfterSave || reqAcc) ? 'none' : 'inline-flex';
      if (!shouldClearAfterSave && !reqAcc) {
        btnQrOnly.textContent = hasUnlockedCanvasQr ? 'Perbarui QR di kanvas' : 'Terbitkan QR';
      }
    }
    if (btnSaveOnly) {
      btnSaveOnly.style.display = hasUnlockedCanvasQr ? 'none' : 'inline-flex';
      btnSaveOnly.textContent = shouldClearAfterSave ? 'Simpan tanpa QR dan kosongkan' : 'Simpan tanpa QR (TTD manual)';
    }
    if (btnSaveVault) {
      btnSaveVault.style.display = shouldClearAfterSave ? 'none' : 'inline-flex';
    }
    if (btnConfirm) {
      btnConfirm.textContent = reqAcc
        ? (shouldClearAfterSave ? 'Ajukan ACC dan kosongkan' : 'Ajukan ACC Kepala Sekolah')
        : (shouldClearAfterSave ? 'Kunci, simpan, dan kosongkan' : 'Kunci dan simpan ke Surat Keluar');
      if (!isWordModalBusy) {
        btnConfirm.disabled = lastWordPlaceholderScan.hasPlaceholders;
      }
    }
  };

  const openOutgoingModal = () => {
    const docSnapshot = getActiveSnapshotOrDomModel();
    const docSchool = store.getEffectiveSchoolForDocument(docSnapshot);
    const activeDocx = store.getState().activeUploadedDocx;
    const existingVer = store.getState().document?.verification || null;
    const hasUnlockedCanvasQr = Boolean(
      existingVer?.isVerifiedSah
      && existingVer?.qrDataUrl
      && !existingVer?.outgoingId
    );
    const hasLockedOutgoingQr = Boolean(
      existingVer?.isVerifiedSah
      && existingVer?.outgoingId
    );
    if (statusBadgeEl) {
      statusBadgeEl.className = `auth-status-indicator ${hasUnlockedCanvasQr || hasLockedOutgoingQr ? 'is-active' : 'is-draft'}`;
      statusBadgeEl.innerHTML = hasUnlockedCanvasQr
        ? '<span class="auth-status-dot" aria-hidden="true"></span>QR aktif di kanvas'
        : hasLockedOutgoingQr
        ? '<span class="auth-status-dot" aria-hidden="true"></span>Tercatat di Surat Keluar'
        : 'Draf';
    }
    if (headerQrIdEl) {
      const qrId = (hasUnlockedCanvasQr || hasLockedOutgoingQr) ? String(existingVer?.verificationId || '').trim() : '';
      headerQrIdEl.textContent = qrId;
      headerQrIdEl.classList.toggle('hidden', !qrId);
    }
    if (tipNoteEl) {
      tipNoteEl.className = 'hidden';
      tipNoteEl.innerHTML = '';
    }
    setWordConfirmStep(false);
    showWordInlineError('');
    const rawTitle = extractBestTitle();
    const rawPerihal = extractBestPerihal(rawTitle);
    const rawRecipient = extractBestRecipient();
    const sigDateText = container.querySelector('#editable-sig-date')?.innerText.trim() || '';

    const smartMeta = extractDocumentMetadata({
      docModel: docSnapshot,
      uploadedDocx: activeDocx || null,
      schoolProfile: docSchool,
      fallbackTitle: rawTitle,
      fallbackNomor: extractBestNomorRaw(),
      fallbackDate: sigDateText,
      fallbackPerihal: rawPerihal,
      fallbackRecipient: rawRecipient
    });

    if (inputTitle) inputTitle.value = smartMeta.formattedTitle || rawTitle;
    if (inputPerihal) inputPerihal.value = smartMeta.perihal || rawPerihal;
    if (inputRecipient) inputRecipient.value = smartMeta.recipientName || rawRecipient;
    if (inputDate) inputDate.value = smartMeta.tanggalSurat || sigDateText;

    const signerSlot = modal.querySelector('#word-outgoing-signer-slot');
    if (signerSlot) {
      signerSlot.innerHTML = buildSignerRoleSelectorHtml({
        radioName: 'out-signer-role',
        checkboxId: 'chk-out-authorize-sah',
        archiveRadioName: 'out-archive-format',
        downloadPdfCheckboxId: 'chk-out-dl-pdf',
        qrSizeRadioName: 'out-qr-size',
        defaultQrSizePx: store.getState().document?.qrPlacement?.sizePx || null,
        defaultRole: existingVer?.signerRole || 'kepala_sekolah',
        showInlineToggle: false,
        existingVerification: existingVer,
        school: docSchool
      });
      modal.querySelectorAll('select[name="out-signer-role"], input[name="out-signer-role"]').forEach(el => {
        el.addEventListener('change', syncConfirmBtnLabel);
      });
      wireArchiveFormatSelector(signerSlot, {
        archiveRadioName: 'out-archive-format',
        downloadPdfCheckboxId: 'chk-out-dl-pdf',
        qrSizeRadioName: 'out-qr-size'
      });
      refreshWordPlaceholderState();
      syncConfirmBtnLabel();
    }

    refreshNomorPreview(smartMeta.typeCode || '');
    if (typeof cleanupOutScan === 'function') cleanupOutScan();
    const scanSlot = modal.querySelector('#word-out-scan-bar-slot');
    if (scanSlot) {
      cleanupOutScan = wireMetaAutoScanBar({
        rootEl: scanSlot.closest('.modal-body') || modal,
        getContext: () => ({
          docModel: getActiveSnapshotOrDomModel(),
          uploadedDocx: store.getState().activeUploadedDocx || null,
          schoolProfile: store.getEffectiveSchoolForDocument(),
          fallbackTitle: extractBestTitle(),
          fallbackNomor: extractBestNomorRaw(),
          fallbackDate: container.querySelector('#editable-sig-date')?.innerText.trim() || ''
        }),
        fields: {
          titleEl: inputTitle,
          recipientEl: inputRecipient,
          perihalEl: inputPerihal,
          dateEl: inputDate,
          typeSelectEl: selectType
        },
        autoAiOnOpen: true,
        onMetaApplied: (m) => {
          if (m?.typeCode) refreshNomorPreview(m.typeCode);
        }
      });
    }
    modal.classList.remove('hidden');
    if (typeof unsubWordStore === 'function') unsubWordStore();
    unsubWordStore = typeof store?.subscribe === 'function' ? store.subscribe(() => {
      if (!modal.classList.contains('hidden')) refreshWordPlaceholderState();
    }) : null;
    if (typeof cleanupWordA11y === 'function') cleanupWordA11y();
    cleanupWordA11y = attachAuthorizeModalAccessibility(modal, {
      onClose: () => closeModal(true),
      isBusy: () => isWordModalBusy,
      onEscape: () => {
        if (isWordConfirmingLock) {
          setWordConfirmStep(false);
          btnConfirm?.focus();
          return true;
        }
        return false;
      }
    });
  };

  container.__openOutgoingModal = openOutgoingModal;

  triggerButtons.forEach(btn => {
    btn.addEventListener('click', (e) => {
      e.preventDefault();
      container.__clearCanvasAfterOutgoing = false;
      openOutgoingModal();
    });
  });

  if (selectType) {
    selectType.addEventListener('change', () => {
      refreshNomorPreview(selectType.value);
    });
  }

  const buildEntryBase = (forcedCode = '', overrideSignerRole = '') => {
    const docSnapshot = getActiveSnapshotOrDomModel();
    const school = store.getEffectiveSchoolForDocument(docSnapshot);
    const activeDocx = store.getState().activeUploadedDocx;
    const autoMeta = extractDocumentMetadata({
      docModel: docSnapshot,
      uploadedDocx: activeDocx || null,
      schoolProfile: school,
      fallbackTitle: extractBestTitle(),
      fallbackNomor: extractBestNomorRaw(),
      fallbackDate: container.querySelector('#editable-sig-date')?.innerText.trim() || '',
      fallbackPerihal: extractBestPerihal(''),
      fallbackRecipient: extractBestRecipient()
    });
    const title = (inputTitle?.value || '').trim() || autoMeta.formattedTitle || 'SURAT DINAS';
    const perihal = (inputPerihal?.value || '').trim() || autoMeta.perihal || title;
    const recipientName = (inputRecipient?.value || '').trim() || autoMeta.recipientName || 'Umum';
    const rawNomor = extractBestNomorRaw();
    const seqInfo = currentSeqInfo || store.getNextFormattedOutgoingNomor({
      title,
      perihal,
      currentNomor: rawNomor,
      forcedTypeCode: forcedCode || autoMeta.typeCode,
      schoolProfile: school
    });

    const officialNomor = (inputNomor?.value || '').trim() || seqInfo?.nomorSurat || '';
    const nomorEl = container.querySelector('#editable-doc-nomor');
    if (nomorEl && officialNomor) {
      nomorEl.innerText = `Nomor: ${officialNomor}`;
    }

    const curQrPlacement = store.getState().document?.qrPlacement;
    if (curQrPlacement && docSnapshot && !docSnapshot.qrPlacement) {
      docSnapshot.qrPlacement = JSON.parse(JSON.stringify(curQrPlacement));
    }
    const titleBlockInSnap = docSnapshot.blocks?.find(b => b.type === 'letterTitle');
    if (titleBlockInSnap && officialNomor) {
      titleBlockInSnap.nomor = `Nomor: ${officialNomor}`;
    }

    const sigDateEl = container.querySelector('#editable-sig-date');
    const sigTitleEl = container.querySelector('#editable-sig-title');
    const sigNameEl = container.querySelector('#editable-sig-name');
    const sigNipEl = container.querySelector('#editable-sig-nip');
    const sigBlock = docSnapshot.blocks?.find(b => b.type === 'letterSignature');

    if (overrideSignerRole) {
      const signerInfo = buildSignerSelectionInfo(school, overrideSignerRole);
      if (sigBlock) {
        sigBlock.title = signerInfo.signerTitle;
        sigBlock.name = signerInfo.signerName;
        sigBlock.nip = signerInfo.signerNip;
        sigBlock.rank = signerInfo.signerRank;
      }
      if (sigTitleEl) sigTitleEl.innerText = `${signerInfo.signerTitle},`;
      if (sigNameEl) sigNameEl.innerText = signerInfo.signerName;
      if (sigNipEl) sigNipEl.innerText = formatSignerNipLine(signerInfo.signerNip);
    }

    const firstPara = container.querySelector('#sheet-dynamic-blocks .paragraph-box')?.innerText.trim()
      || docSnapshot.blocks?.find(b => b.type === 'paragraph')?.text
      || '';

    return {
      seqInfo,
      entryBase: {
        sequenceNumber: seqInfo?.sequenceNumber,
        year: seqInfo?.year,
        typeCode: forcedCode || seqInfo?.typeCode || selectType?.value,
        nomorSurat: officialNomor,
        title,
        recipientName,
        perihal,
        tanggalSurat: (inputDate?.value || '').trim()
          || autoMeta.tanggalSurat
          || sigDateEl?.innerText.trim()
          || (sigBlock ? `${sigBlock.city || 'Garut'}, ${sigBlock.date || ''}` : '')
          || new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' }),
        signerName: sigNameEl?.innerText.trim() || sigBlock?.name || 'Kepala Sekolah',
        summary: firstPara.slice(0, 160),
        sourceMode: 'standard',
        document: docSnapshot,
        ...(store.getState().document?.qrPlacement ? { qrPlacement: store.getState().document.qrPlacement } : {}),
        uploadedDocx: activeDocx || null
      }
    };
  };

  container.__authorizeStandardLetter = async (signerRole = 'kepala_sekolah', clearAfterSave = false) => {
    currentSeqInfo = null;
    const { entryBase } = buildEntryBase('', signerRole);
    return authorizeAndRecordOutgoing({
      entryBase,
      school: store.getEffectiveSchoolForDocument(entryBase.document),
      signerRole,
      authorizeSah: true,
      syncActiveDocMode: 'standard',
      clearAfterSave
    });
  };

  container.__requestStandardAcc = async (signerRole = 'kepala_sekolah', clearAfterSave = false) => {
    currentSeqInfo = null;
    const { entryBase } = buildEntryBase('', signerRole);
    return requestAccForOutgoing({
      entryBase,
      school: store.getEffectiveSchoolForDocument(entryBase.document),
      requestedSignerRole: signerRole,
      syncActiveDocMode: 'standard',
      clearAfterSave
    });
  };

  if (btnConfirm) {
    syncConfirmBtnLabel();
    const wordActionButtons = [btnConfirm, btnQrOnly, btnSaveOnly, btnSaveVault, btnConfirmLock, btnConfirmBack].filter(Boolean);
    const setWordModalBusy = (isBusy, busyBtn = null, busyText = '') => {
      isWordModalBusy = Boolean(isBusy);
      wordActionButtons.forEach(btn => { btn.disabled = isWordModalBusy; });
      if (btnCancel) btnCancel.disabled = isWordModalBusy;
      if (btnClose) btnClose.disabled = isWordModalBusy;
      if (isWordModalBusy && busyBtn && busyText) {
        busyBtn.innerHTML = `<span class="auth-btn-spinner" aria-hidden="true"></span><span>${busyText}</span>`;
      } else if (!isWordModalBusy) {
        if (btnConfirmLock) btnConfirmLock.textContent = 'Ya, kunci permanen';
        if (btnConfirmBack) btnConfirmBack.textContent = 'Kembali';
        syncConfirmBtnLabel();
        refreshWordPlaceholderState();
      }
    };

    const runWordModalAction = async (actionMode = 'authorize-and-save') => {
      if (isWordModalBusy) return;
      showWordInlineError('');
      const stNow = store.getState();
      const existingVer = stNow.document?.verification || null;
      const hasUnlockedCanvasQr = Boolean(
        existingVer?.isVerifiedSah
        && existingVer?.qrDataUrl
        && !existingVer?.outgoingId
      );
      const { role: pickedRole, requiresAcc: pickedReqAcc } = readSelectedSignerRoleFromRoot(
        modal,
        'out-signer-role',
        resolveDefaultAllowedSignerRole(stNow.authUser, stNow.authPermissions, 'kepala_sekolah')
      );
      const selectedRole = pickedRole || resolveDefaultAllowedSignerRole(stNow.authUser, stNow.authPermissions, 'kepala_sekolah');
      const roleAllowed = canSignWithRole(stNow.authUser, stNow.authPermissions, selectedRole).allowed;
      const requiresAcc = (actionMode === 'authorize-and-save') && (pickedReqAcc || !roleAllowed);
      const shouldClearAfterSave = Boolean(container.__clearCanvasAfterOutgoing);
      const { archiveFormat, downloadPdfAfterSave, qrSizePx } = readArchiveChoiceFromRoot(modal, {
        archiveRadioName: 'out-archive-format',
        downloadPdfCheckboxId: 'chk-out-dl-pdf',
        qrSizeRadioName: 'out-qr-size'
      });

      if (actionMode === 'qr-only') {
        setWordModalBusy(true, btnQrOnly, hasUnlockedCanvasQr ? 'Memperbarui QR...' : 'Menerbitkan QR...');
      } else if (actionMode === 'save-only') {
        setWordModalBusy(true, btnSaveOnly, 'Menyimpan...');
      } else {
        setWordModalBusy(
          true,
          isWordConfirmingLock ? btnConfirmLock : btnConfirm,
          requiresAcc ? 'Mengirim ACC...' : 'Menyimpan...'
        );
      }

      try {
        const authorizeSah = actionMode !== 'save-only';
        const { entryBase } = buildEntryBase('', authorizeSah ? selectedRole : '');
        const effectiveEntrySchool = store.getEffectiveSchoolForDocument(entryBase.document);
        const sheetEls = [...container.querySelectorAll('.word-paper-sheet')];

        if (actionMode === 'qr-only') {
          await issueCanvasQrOnly({
            entryBase,
            school: effectiveEntrySchool,
            signerRole: selectedRole,
            pageSheetEls: sheetEls,
            preferredQrSizePx: qrSizePx,
            existingVerification: existingVer,
            syncActiveDocMode: 'standard'
          });
          setWordModalBusy(false);
          closeModal(false);
          refreshWordFloatingQrOverlay(container);
          syncWordOutgoingChipLabel();
          showToast('Barcode QR aktif di kanvas. Atur posisi bila perlu, lalu kunci ke Surat Keluar.', 'success');
          return;
        }

        if (requiresAcc) {
          const { recorded } = await requestAccForOutgoing({
            entryBase,
            school: effectiveEntrySchool,
            requestedSignerRole: selectedRole,
            archiveFormat,
            preferredQrSizePx: qrSizePx,
            syncActiveDocMode: 'standard',
            clearAfterSave: shouldClearAfterSave
          });
          setWordModalBusy(false);
          closeModal(false);
          container.__clearCanvasAfterOutgoing = false;
          if (postPrintBar) postPrintBar.classList.add('hidden');
          if (shouldClearAfterSave) {
            resetWordCanvasToBlank(container);
          } else {
            renderWordCanvas(container);
          }
          showToast(`Surat #${String(recorded.sequenceNumber).padStart(3, '0')} (${recorded.nomorSurat}) masuk antrean ACC Kepala Sekolah.`, 'info');
          return;
        }

        const { recorded, cloudResult } = await authorizeAndRecordOutgoing({
          entryBase,
          school: effectiveEntrySchool,
          signerRole: selectedRole,
          authorizeSah,
          archiveFormat,
          downloadPdfAfterSave,
          pageSheetEls: sheetEls,
          preferredQrSizePx: qrSizePx,
          existingVerification: authorizeSah ? existingVer : null,
          syncActiveDocMode: 'standard',
          clearAfterSave: shouldClearAfterSave
        });

        setWordModalBusy(false);
        closeModal(false);
        container.__clearCanvasAfterOutgoing = false;
        if (postPrintBar) postPrintBar.classList.add('hidden');
        const fmtTag = recorded.hasArchivedPdf ? ' • PDF terkunci' : '';

        if (shouldClearAfterSave) {
          resetWordCanvasToBlank(container);
          showToast(`Surat ${recorded.nomorSurat} tersimpan${fmtTag} dan kanvas dikosongkan.`, 'success');
        } else {
          showToast(
            `Tercatat: ${recorded.nomorSurat}${authorizeSah ? (cloudResult.ok ? ` (QR aktif${fmtTag})` : ` (Lokal${fmtTag})`) : fmtTag}.`,
            'success'
          );
          renderWordCanvas(container);
        }
      } catch (err) {
        const msg = err?.message || 'Gagal mencatat Surat Keluar. Periksa koneksi lalu coba lagi.';
        if (!err?.isPreFlightCancelled) {
          showWordInlineError(msg);
          setWordConfirmStep(false);
        }
        showToast(msg, err?.isPreFlightCancelled ? 'info' : 'error');
      } finally {
        if (isWordModalBusy) setWordModalBusy(false);
      }
    };

    if (btnQrOnly) btnQrOnly.addEventListener('click', () => runWordModalAction('qr-only'));
    if (btnSaveOnly) btnSaveOnly.addEventListener('click', () => runWordModalAction('save-only'));
    if (btnConfirmLock) btnConfirmLock.addEventListener('click', () => runWordModalAction('authorize-and-save'));
    btnConfirm.addEventListener('click', () => {
      refreshWordPlaceholderState();
      if (lastWordPlaceholderScan.hasPlaceholders) return;
      const { requiresAcc: reqAcc } = readSelectedSignerRoleFromRoot(modal, 'out-signer-role');
      if (reqAcc) {
        runWordModalAction('authorize-and-save');
        return;
      }
      setWordConfirmStep(true);
    });
  }
}

/**
 * Helper aktif untuk Cetak / PDF pada Lembar Kerja dengan Modal Pilihan Barcode QR vs TTD Manual Pulpen.
 */
export function triggerWordCanvasPrintWithChoice(container) {
  if (!container) return;
  const isDocxNativePreview = Boolean(container.querySelector('#docx-native-preview-card'));
  const liveBuiltModel = !isDocxNativePreview ? buildModelFromCanvas(container) : null;
  const latestDoc = liveBuiltModel || store.getState().document;
  const verification = store.getState().document?.verification || latestDoc?.verification || null;
  const isRevoked = verification?.verificationStatus === 'revoked';
  const isVerifiedSah = Boolean(verification?.isVerifiedSah && !isRevoked && verification?.qrDataUrl);

  const holder = container.querySelector('.sheet-signature-wrapper .sig-space-holder');
  const sheetEls = [...container.querySelectorAll('.word-paper-sheet')];
  const postPrintBar = container.querySelector('#post-print-outgoing-bar');
  const school = store.getEffectiveSchoolForDocument(latestDoc);
  const effectiveRole = verification?.signerRole || 'kepala_sekolah';
  const printOpts = store.getLetterOptions();
  const mode = isVerifiedSah ? 'qr' : 'manual';

  // Tombol Cetak memakai PDF Vektor Presisi (tanpa scrollbar & garis 100% vektor; fallback otomatis ke cetak browser)
  printWithTemporaryQrOverlay({
    mode,
    useVectorPdf: !isDocxNativePreview,
    pageSheetEls: sheetEls,
    qrPlacement: store.getState().document?.qrPlacement || latestDoc?.qrPlacement || null,
    docModel: latestDoc,
    standardHolderEl: holder,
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
    pageNumberPosition: printOpts.pageNumbering?.enabled ? (printOpts.pageNumbering.position || 'bottom-center') : printOpts.pageNumberPosition,
    headerFooter: printOpts.headerFooter,
    watermark: printOpts.watermark,
    onAfterPrint: () => {
      refreshWordFloatingQrOverlay(container);
      if (!isVerifiedSah && postPrintBar) {
        postPrintBar.classList.remove('hidden');
      }
    }
  });
}

/**
 * Pratinjau Cetak PDF Vektor 1:1 untuk Lembar Kerja.
 */
export function triggerWordCanvasPrintPreview(container) {
  if (!container) return;
  const isDocxNativePreview = Boolean(container.querySelector('#docx-native-preview-card'));
  const liveBuiltModel = !isDocxNativePreview ? buildModelFromCanvas(container) : null;
  const latestDoc = liveBuiltModel || store.getState().document;
  if (!latestDoc || !Array.isArray(latestDoc.blocks) || latestDoc.blocks.length === 0) {
    showToast('Dokumen masih kosong untuk dipratinjau.', 'info');
    return;
  }
  const verification = store.getState().document?.verification || latestDoc?.verification || null;
  const isRevoked = verification?.verificationStatus === 'revoked';
  const isVerifiedSah = Boolean(verification?.isVerifiedSah && !isRevoked && verification?.qrDataUrl);
  const sheetEls = [...container.querySelectorAll('.word-paper-sheet')];
  const school = store.getEffectiveSchoolForDocument(latestDoc);
  const printOpts = store.getLetterOptions();
  const dlMeta = extractDocumentMetadata({ docModel: latestDoc, schoolProfile: school });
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
    docModel: latestDoc,
    mode: isVerifiedSah ? 'qr' : 'manual',
    qrDataUrl: isVerifiedSah ? verification.qrDataUrl : '',
    qrPlacement: store.getState().document?.qrPlacement || latestDoc?.qrPlacement || null,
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
 * Helper aktif untuk Unduh .docx pada Lembar Kerja dengan Modal Pilihan Barcode QR vs TTD Manual Pulpen.
 */
export function triggerWordCanvasDownloadWithChoice(container) {
  if (!container) return;
  const activeDocx = store.getState().activeUploadedDocx;
  if (activeDocx && activeDocx.rawBytes) {
    (async () => {
      showToast('Menerapkan editan ke berkas Word asli (preservasi format 100% utuh)...', 'info');
      try {
        const patchedBlob = await applyCanvasEditsToDocx(activeDocx.rawBytes, activeDocx.paragraphs || [], { outputType: 'blob' });
        const safeName = (activeDocx.fileName || 'dokumen_teredit.docx').replace(/\.docx$/i, '') + '_edited.docx';
        downloadFile(patchedBlob, safeName);
        showToast('Berkas .docx hasil edit (format asli 100% terjaga) berhasil diunduh.', 'success');
      } catch (err) {
        showToast(`Gagal mem-patch berkas: ${err.message}`, 'error');
      }
    })();
    return;
  }

  const doc = store.getState().document;
  const verification = doc?.verification || null;
  const isRevoked = verification?.verificationStatus === 'revoked';
  const isPendingAcc = verification?.verificationStatus === 'pending_acc' || verification?.accStatus === 'pending';
  const isRejectedAcc = verification?.verificationStatus === 'rejected';
  const isVerifiedSah = Boolean(verification?.isVerifiedSah && !isRevoked && verification?.qrDataUrl);
  const titleText = container.querySelector('#editable-doc-title')?.innerText.trim() || doc?.meta?.title || 'SURAT DINAS';
  const nomorText = (container.querySelector('#editable-doc-nomor')?.innerText.trim() || verification?.nomorSurat || '-').replace(/^Nomor:\s*/i, '');

  const runDownload = async (mode, overrideVerif = null) => {
    const v = overrideVerif || verification;
    const rawModel = buildModelFromCanvas(container);
    const school = store.getEffectiveSchoolForDocument(rawModel);
    const signerInfo = v ? buildSignerSelectionInfo(school, v.signerRole) : null;
    const finalModel = applySignatureModeToDocModel(rawModel, {
      mode,
      qrDataUrl: mode === 'qr' ? (v?.qrDataUrl || '') : '',
      verificationUrl: mode === 'qr' ? (v?.verificationUrl || '') : '',
      signerRole: v?.signerRole || 'kepala_sekolah',
      signerInfo,
      school,
      syncSignerFields: false
    });
    showToast(`Menyusun berkas Word .docx (${mode === 'qr' ? 'dengan Barcode QR' : 'kosongan TTD manual'})...`, 'info');
    try {
      const exportModel = await prepareDocModelForDocxExport(finalModel);
      const blob = await renderDocx(exportModel, 'blob');
      const dlMeta = extractDocumentMetadata({ docModel: finalModel, schoolProfile: school });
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
    school: store.getEffectiveSchoolForDocument(doc),
    onChooseQr: () => runDownload('qr'),
    onChooseManual: () => runDownload('manual'),
    onAuthorizeAndQr: async (selectedRole) => {
      if (typeof container.__authorizeStandardLetter !== 'function') return;
      const result = await container.__authorizeStandardLetter(selectedRole, false);
      const roleInfo = buildSignerSelectionInfo(store.getEffectiveSchoolForDocument(doc), selectedRole);
      await runDownload('qr', {
        qrDataUrl: result.qrDataUrl,
        verificationUrl: result.payload?.verificationUrl,
        signerRole: selectedRole,
        roleLabel: roleInfo.roleLabel
      });
    },
    onRequestAcc: async (selectedRole) => {
      if (typeof container.__requestStandardAcc !== 'function') return;
      const res = await container.__requestStandardAcc(selectedRole, false);
      showToast(`⏳ Surat #${String(res.recorded.sequenceNumber).padStart(3, '0')} masuk Antrean ACC Kepala Sekolah!`, 'info');
      renderWordCanvas(container);
    }
  });
}

function updateWordVaultBadge(container) {
  renderCanvasVaultBadge(
    container?.querySelector('#word-status-vault-badge'),
    store.getActiveVaultEntry('standard')
  );
}

async function buildWordCanvasVaultPayload(container) {
  const activeDocx = store.getState().activeUploadedDocx;
  if (activeDocx) {
    let nextUploaded = activeDocx;
    if (activeDocx.rawBytes) {
      try {
        const patchedBytes = await applyCanvasEditsToDocx(
          activeDocx.rawBytes,
          activeDocx.paragraphs || [],
          { outputType: 'uint8array' }
        );
        nextUploaded = {
          ...activeDocx,
          rawBytes: patchedBytes instanceof Uint8Array ? patchedBytes : new Uint8Array(patchedBytes)
        };
        store.setActiveUploadedDocx(nextUploaded);
      } catch {}
    }
    const metaDoc = extractDocumentMetadata({
      uploadedDocx: nextUploaded,
      schoolProfile: store.getEffectiveSchoolForDocument(),
      fallbackTitle: nextUploaded.fileName?.replace(/\.docx$/i, '') || 'Dokumen Word Impor'
    });
    return {
      isImported: true,
      title: metaDoc.formattedTitle || nextUploaded.parsedMeta?.title || 'Dokumen Word Impor',
      nomorSurat: metaDoc.nomorSurat || nextUploaded.parsedMeta?.nomor || '-',
      tanggalSurat: metaDoc.tanggalSurat,
      category: metaDoc.category || 'Dokumen Impor',
      targetPerson: metaDoc.recipientName || '-',
      perihal: metaDoc.perihal || metaDoc.keperluan,
      summary: metaDoc.summary || `Dokumen .docx resmi diunggah: "${nextUploaded.fileName}".`,
      isAiReference: true,
      source: 'upload',
      uploadedDocx: nextUploaded
    };
  }

  const docModel = buildModelFromCanvas(container);
  const docSchool = store.getEffectiveSchoolForDocument(docModel);
  const titleEl = container.querySelector('#editable-doc-title');
  const nomorEl = container.querySelector('#editable-doc-nomor');
  const sigDateEl = container.querySelector('#editable-sig-date');
  const metaDoc = extractDocumentMetadata({
    docModel,
    schoolProfile: docSchool,
    fallbackTitle: titleEl?.innerText.trim() || '',
    fallbackNomor: nomorEl?.innerText.trim().replace(/^Nomor\s*:\s*/i, '') || '',
    fallbackDate: sigDateEl?.innerText.trim() || ''
  });

  return {
    isImported: false,
    title: metaDoc.formattedTitle,
    nomorSurat: metaDoc.nomorSurat || '-',
    tanggalSurat: metaDoc.tanggalSurat,
    category: metaDoc.category,
    targetPerson: metaDoc.recipientName,
    perihal: metaDoc.perihal,
    summary: metaDoc.summary,
    isAiReference: true,
    source: 'created',
    document: docModel
  };
}

/**
 * Menyimpan perubahan (Ctrl+S): jika sedang mengedit file dari Gudang Surat, langsung perbarui file aslinya;
 * jika masih Draf Baru, tampilkan dialog pemberian nama untuk disimpan pertama kali ke Gudang Surat.
 */
async function performWordSave(container, { clearAfterSave = false } = {}) {
  const activeEntry = store.getActiveVaultEntry('standard');
  if (!activeEntry) {
    await openWordSaveVaultModal(container, { mode: 'save', clearAfterSave });
    return;
  }

  const writeUpdateToEntry = async ({ unlock = false } = {}) => {
    const payload = await buildWordCanvasVaultPayload(container);
    const resolvedUnit = payload.document?.targetUnitId || activeEntry.unitId || store.getActiveUnitId();
    const updates = payload.isImported
      ? {
          unitId: resolvedUnit,
          nomorSurat: payload.nomorSurat || activeEntry.nomorSurat,
          tanggalSurat: payload.tanggalSurat || activeEntry.tanggalSurat,
          targetPerson: payload.targetPerson || activeEntry.targetPerson,
          perihal: payload.perihal || activeEntry.perihal,
          summary: payload.summary || activeEntry.summary,
          preferSmartCanvas: false,
          smartPagesSnapshot: null,
          uploadedDocx: payload.uploadedDocx,
          ...(unlock ? { isLockedTemplate: false, isMasterTemplate: false } : {})
        }
      : {
          unitId: resolvedUnit,
          nomorSurat: payload.nomorSurat || activeEntry.nomorSurat,
          tanggalSurat: payload.tanggalSurat || activeEntry.tanggalSurat,
          targetPerson: payload.targetPerson || activeEntry.targetPerson,
          perihal: payload.perihal || activeEntry.perihal,
          summary: payload.summary || activeEntry.summary,
          preferSmartCanvas: false,
          smartPagesSnapshot: null,
          document: payload.document,
          ...(unlock ? { isLockedTemplate: false, isMasterTemplate: false } : {})
        };

    store.updateLetterVaultEntry(activeEntry.id, updates, {
      versionNote: unlock ? 'Buka kunci & simpan perubahan' : 'Simpan perubahan Lembar Kerja (Ctrl+S)'
    });
    updateWordVaultBadge(container);
    if (clearAfterSave) {
      resetWordCanvasToBlank(container);
      showToast(`✓ Perubahan disimpan ke "${activeEntry.title}" & kanvas telah dikosongkan!`, 'success');
    } else if (unlock) {
      showToast(`🔓 Kunci dibuka & perubahan disimpan ke "${activeEntry.title}". Anda dapat mengunci Master ⭐ kembali di Gudang Surat.`, 'success');
    } else {
      showToast(`✓ Tersimpan ke "${activeEntry.title}" (Ctrl+S) — file Gudang diperbarui tanpa duplikat.`, 'success');
    }
  };

  if (activeEntry.isLockedTemplate || activeEntry.isMasterTemplate) {
    openLockedMasterSaveChoiceModal(container.querySelector('#word-save-modal-root'), activeEntry, {
      clearAfterSave,
      onSaveAsCopy: () => openWordSaveVaultModal(container, { mode: 'save-as', clearAfterSave }),
      onUnlockAndSave: () => writeUpdateToEntry({ unlock: true })
    });
    return;
  }

  await writeUpdateToEntry();
}

/**
 * Dialog Save (draf baru) atau Save As (duplikat ke file Gudang Surat baru - Ctrl+Shift+S / F12)
 */
async function openWordSaveVaultModal(container, { mode = 'save', clearAfterSave = false } = {}) {
  const modalRoot = container.querySelector('#word-save-modal-root');
  if (!modalRoot) return;
  const isSaveAs = mode === 'save-as';
  const activeEntry = store.getActiveVaultEntry('standard');
  const payload = await buildWordCanvasVaultPayload(container);
  const defaultTitle = isSaveAs
    ? `Salinan - ${activeEntry?.title || payload.title}`
    : payload.title;

  const currentCategory = String(activeEntry?.category || payload.category || 'Surat Dinas Umum').trim();
  const SAVE_FLOPPY_SVG = '<svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><polyline points="17 21 17 13 7 13 7 21"/><polyline points="7 3 7 8 15 8"/></svg>';
  const CLOSE_SVG = '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/></svg>';
  const SPARK_INPUT_SVG = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 3l1.6 4.9L18.5 9.5l-4.9 1.6L12 16l-1.6-4.9-4.9-1.6 4.9-1.6L12 3z"/><path d="M19 15l.8 2.2L22 18l-2.2.8L19 21l-.8-2.2L16 18l2.2-.8L19 15z"/></svg>';
  const CAL_SVG = '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg>';

  modalRoot.innerHTML = `
    <div class="modal-overlay vault-save-overlay">
      <div class="modal-box vault-save-dialog" role="dialog" aria-modal="true" aria-labelledby="w-vault-modal-title">
        <div class="vault-save-head">
          <h3 id="w-vault-modal-title">${isSaveAs ? ICON_COPY_DOC : SAVE_FLOPPY_SVG}<span>${clearAfterSave ? 'Simpan ke Gudang Sebelum Mengosongkan' : (isSaveAs ? 'Simpan Salinan Baru ke Gudang Surat' : 'Simpan Dokumen Baru ke Gudang Surat')}</span></h3>
          <button type="button" class="vault-save-close" id="w-save-modal-close" aria-label="Tutup">${CLOSE_SVG}</button>
        </div>
        <div class="vault-save-body">
          ${isSaveAs && activeEntry ? `<div class="vault-save-notice">Membuat salinan baru dari <strong>${escapeHtml(activeEntry.title)}</strong> agar file acuan asli tetap terjaga.</div>` : ''}
          <div id="w-vault-scan-slot">${buildVaultSaveScanBarHtml()}</div>
          <div class="vault-save-field">
            <label class="vault-save-label" for="w-v-title">Judul Arsip (Terformat Otomatis)</label>
            <div class="vault-save-input-wrap is-ai-tinted">
              <input id="w-v-title" class="vault-save-input has-icon-right" value="${escapeHtml(defaultTitle)}" autocomplete="off" />
              <span class="vault-save-input-icon is-ai" aria-hidden="true">${SPARK_INPUT_SVG}</span>
            </div>
            <div id="w-v-dup-warn" class="vault-save-warn hidden" role="alert"></div>
          </div>
          <div class="vault-save-grid-2">
            <div class="vault-save-field">
              <label class="vault-save-label" for="w-v-cat">Kategori</label>
              <select id="w-v-cat" class="vault-save-select">
                ${buildVaultCategoryOptionsHtml(currentCategory)}
              </select>
            </div>
            <div class="vault-save-field">
              <label class="vault-save-label" for="w-v-date">Tanggal Surat</label>
              <div class="vault-save-input-wrap">
                <input id="w-v-date" class="vault-save-input has-icon-right" value="${escapeHtml(payload.tanggalSurat || '')}" autocomplete="off" />
                <span class="vault-save-input-icon" aria-hidden="true">${CAL_SVG}</span>
              </div>
            </div>
          </div>
          <div class="vault-save-field">
            <label class="vault-save-label" for="w-v-person">Atas Nama / Pihak Terkait</label>
            <input id="w-v-person" class="vault-save-input" value="${escapeHtml(payload.targetPerson || '')}" autocomplete="off" />
          </div>
          <div class="vault-save-field">
            <label class="vault-save-label" for="w-v-nomor">Nomor Surat</label>
            <input id="w-v-nomor" class="vault-save-input is-mono" value="${escapeHtml(payload.nomorSurat)}" autocomplete="off" />
          </div>
          <div class="vault-save-field">
            <label class="vault-save-label" for="w-v-hal">Keperluan / Perihal</label>
            <input id="w-v-hal" class="vault-save-input" value="${escapeHtml(payload.perihal)}" autocomplete="off" />
          </div>
        </div>
        <div class="vault-save-footer">
          <button type="button" class="vault-save-btn-secondary" id="w-save-modal-cancel">Batal</button>
          <button type="button" class="vault-save-btn-secondary hidden" id="w-save-overwrite-btn">Timpa File Sama</button>
          <button type="button" class="vault-save-btn-primary" id="w-save-modal-ok">${clearAfterSave ? 'Simpan &amp; Kosongkan' : (isSaveAs ? 'Simpan Salinan' : 'Simpan ke Gudang')}</button>
        </div>
      </div>
    </div>`;

  const overlayEl = modalRoot.querySelector('.vault-save-overlay');
  const titleInput = modalRoot.querySelector('#w-v-title');
  const catSelect = modalRoot.querySelector('#w-v-cat');
  const dupWarnEl = modalRoot.querySelector('#w-v-dup-warn');
  const overwriteBtn = modalRoot.querySelector('#w-save-overwrite-btn');
  const saveOkBtn = modalRoot.querySelector('#w-save-modal-ok');
  let matchedDup = null;

  const cleanupVaultScan = wireMetaAutoScanBar({
    rootEl: modalRoot.querySelector('.vault-save-body'),
    getContext: () => ({
      docModel: payload.document || buildModelFromCanvas(container),
      uploadedDocx: payload.uploadedDocx || null,
      schoolProfile: store.getEffectiveSchoolForDocument(payload.document || {})
    }),
    fields: {
      titleEl: titleInput,
      categoryEl: catSelect,
      dateEl: modalRoot.querySelector('#w-v-date'),
      recipientEl: modalRoot.querySelector('#w-v-person'),
      perihalEl: modalRoot.querySelector('#w-v-hal')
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
  let cleanupWordSaveA11y = () => {};
  const closeModal = () => {
    cleanupWordSaveA11y();
    cleanupVaultScan();
    modalRoot.innerHTML = '';
  };
  cleanupWordSaveA11y = attachAuthorizeModalAccessibility(overlayEl, { onClose: closeModal });
  overlayEl?.addEventListener('click', (e) => {
    if (e.target === overlayEl) closeModal();
  });
  modalRoot.querySelector('.vault-save-body')?.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && e.target instanceof HTMLInputElement) {
      e.preventDefault();
      saveOkBtn?.click();
    }
  });

  const checkDup = () => {
    const val = titleInput?.value.trim() || '';
    matchedDup = store.findLetterVaultByTitle(val);
    if (matchedDup) {
      if (matchedDup.isLockedTemplate || matchedDup.isMasterTemplate) {
        dupWarnEl.textContent = `"${matchedDup.title}" berstatus Master Terkunci agar tidak tertimpa. Ubah judul untuk menyimpan salinan baru.`;
        dupWarnEl.classList.remove('hidden');
        overwriteBtn?.classList.add('hidden');
      } else {
        dupWarnEl.textContent = `Judul "${matchedDup.title}" sudah ada di Gudang Surat. Ubah judul untuk file terpisah, atau klik "Timpa File Sama".`;
        dupWarnEl.classList.remove('hidden');
        overwriteBtn?.classList.remove('hidden');
      }
    } else {
      dupWarnEl.classList.add('hidden');
      overwriteBtn?.classList.add('hidden');
    }
  };
  titleInput?.addEventListener('input', checkDup);
  checkDup();

  modalRoot.querySelector('#w-save-modal-close').onclick = closeModal;
  modalRoot.querySelector('#w-save-modal-cancel').onclick = closeModal;

  const finalPayload = (titleVal) => ({
    ...payload,
    unitId: payload.document?.targetUnitId || store.getActiveUnitId(),
    preferSmartCanvas: false,
    smartPagesSnapshot: null,
    title: titleVal,
    category: modalRoot.querySelector('#w-v-cat').value.trim() || payload.category,
    tanggalSurat: modalRoot.querySelector('#w-v-date')?.value.trim() || payload.tanggalSurat,
    targetPerson: modalRoot.querySelector('#w-v-person')?.value.trim() || payload.targetPerson,
    nomorSurat: modalRoot.querySelector('#w-v-nomor').value.trim() || '-',
    perihal: modalRoot.querySelector('#w-v-hal').value.trim() || titleVal
  });

  if (overwriteBtn) {
    overwriteBtn.onclick = () => {
      if (!matchedDup) return;
      const titleVal = titleInput.value.trim() || matchedDup.title;
      store.updateLetterVaultEntry(matchedDup.id, finalPayload(titleVal));
      store.setActiveVaultId(matchedDup.id, 'standard');
      closeModal();
      if (clearAfterSave) {
        resetWordCanvasToBlank(container);
        showToast(`✓ "${titleVal}" diperbarui di Gudang Surat & kanvas dikosongkan!`, 'success');
      } else {
        updateWordVaultBadge(container);
        showToast(`✓ File "${titleVal}" di Gudang Surat berhasil diperbarui!`, 'success');
      }
    };
  }

  modalRoot.querySelector('#w-save-modal-ok').onclick = () => {
    const titleVal = titleInput.value.trim() || defaultTitle;
    const created = store.addLetterVaultEntry(finalPayload(titleVal));
    store.setActiveVaultId(created.id, 'standard');
    closeModal();
    if (clearAfterSave) {
      resetWordCanvasToBlank(container);
      showToast(`✓ "${titleVal}" tersimpan di Gudang Surat & kanvas dikosongkan!`, 'success');
    } else {
      updateWordVaultBadge(container);
      showToast(
        isSaveAs
          ? `✓ Save As berhasil! Salinan "${titleVal}" dibuat & kini aktif diedit (Ctrl+S).`
          : `✓ "${titleVal}" disimpan ke Gudang Surat! Edit berikutnya cukup tekan Ctrl+S.`,
        'success'
      );
    }
  };
}

/**
 * Mengecek apakah kanvas Lembar Kerja memiliki isi (judul, sifat/tujuan, paragraf, tabel, TTD, atau berkas .docx aktif)
 */
function hasWordCanvasContent(container) {
  if (store.getState().activeUploadedDocx) return true;

  const titleEl = container.querySelector('#editable-doc-title');
  const nomorEl = container.querySelector('#editable-doc-nomor');
  const titleSection = container.querySelector('.sheet-section-title');
  if (titleSection && !titleSection.classList.contains('hidden')) {
    if ((titleEl?.innerText || '').trim() || (nomorEl?.innerText || '').trim()) return true;
  }

  const metaEl = container.querySelector('#editable-meta-recipient');
  const metaWrap = container.querySelector('#sheet-meta-recipient-wrapper');
  if (metaWrap && !metaWrap.classList.contains('hidden') && !metaWrap.classList.contains('is-empty')) {
    if ((metaEl?.innerText || '').replace(/\u00a0/g, ' ').trim()) return true;
  }

  if (container.querySelector('.sheet-dynamic-blocks .identity-table-word, .sheet-dynamic-blocks .word-custom-grid-table, .sheet-dynamic-blocks .sheet-pagebreak-wrapper, .sheet-dynamic-blocks .doc-img-block, .sheet-dynamic-blocks .doc-divider-line, .sheet-dynamic-blocks .doc-callout-box')) return true;

  const hasParaText = Array.from(container.querySelectorAll('.sheet-dynamic-blocks .paragraph-box'))
    .some(el => el.innerText.replace(/[\s\u00a0\u200b]/g, '').length > 0);
  if (hasParaText) return true;

  const sigWrap = container.querySelector('.sheet-signature-wrapper');
  if (sigWrap && !sigWrap.classList.contains('hidden')) {
    const sigText = (sigWrap.innerText || '').replace(/\s+/g, '').trim();
    if (sigText.length > 0) return true;
  }

  return false;
}

/**
 * Mengosongkan Lembar Kerja kembali menjadi kertas kosong baru
 */
function resetWordCanvasToBlank(container) {
  clearTimeout(syncTimer);
  container.__clearCanvasAfterOutgoing = false;
  store.clearActiveUploadedDocx();
  store.setActiveVaultId(null, 'standard');
  const emptyDoc = createEmptyDocumentModel(store.getSchoolProfile(), store.getLetterOptions());
  store.setState({ document: emptyDoc, docxViewMode: 'canvas' }, true);
  renderWordCanvas(container);
}

/**
 * Handler tombol Refresh & modal konfirmasi simpan sebelum mengosongkan kanvas
 */
function bindRefreshCanvasModal(container) {
  const btnRefresh = container.querySelector('#btn-refresh-canvas');
  const modal = container.querySelector('#modal-refresh-canvas');
  const msgEl = container.querySelector('#word-win-save-msg');
  const btnClose = container.querySelector('#btn-close-refresh-modal');
  const btnCancel = container.querySelector('#btn-cancel-refresh-modal');
  const btnSaveVault = container.querySelector('#btn-refresh-save-vault');
  const btnSaveOutgoing = container.querySelector('#btn-refresh-save-outgoing');
  const btnDiscard = container.querySelector('#btn-refresh-discard');
  const footerBtns = [btnSaveVault, btnSaveOutgoing, btnDiscard, btnCancel].filter(Boolean);

  if (!btnRefresh) return;

  let cleanupRefreshA11y = null;
  const onRefreshKeyDown = (e) => {
    if (!modal || modal.classList.contains('hidden')) return;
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

  const closeRefreshModal = () => {
    if (typeof cleanupRefreshA11y === 'function') {
      cleanupRefreshA11y();
      cleanupRefreshA11y = null;
    }
    document.removeEventListener('keydown', onRefreshKeyDown, true);
    modal?.classList.add('hidden');
  };
  if (btnClose) btnClose.addEventListener('click', closeRefreshModal);
  if (btnCancel) btnCancel.addEventListener('click', closeRefreshModal);
  if (modal) {
    modal.addEventListener('click', (e) => {
      if (e.target === modal) closeRefreshModal();
    });
  }

  btnRefresh.addEventListener('click', (e) => {
    e.preventDefault();
    if (!hasWordCanvasContent(container)) {
      resetWordCanvasToBlank(container);
      showToast('Lembar kerja sudah dalam keadaan bersih/kosong.', 'info');
      return;
    }
    if (modal) {
      const activeEntry = store.getActiveVaultEntry('standard');
      const rawDocName = String(activeEntry?.title || activeEntry?.name || 'Dokumen Baru.docx').trim();
      const displayDocName = /\.docx$/i.test(rawDocName) ? rawDocName : `${rawDocName}.docx`;
      if (msgEl) {
        msgEl.textContent = `Apakah Anda ingin menyimpan perubahan pada ${displayDocName} sebelum membuat lembar baru?`;
      }
      modal.classList.remove('hidden');
      if (typeof cleanupRefreshA11y === 'function') cleanupRefreshA11y();
      cleanupRefreshA11y = attachAuthorizeModalAccessibility(modal, { onClose: closeRefreshModal });
      document.addEventListener('keydown', onRefreshKeyDown, true);
      requestAnimationFrame(() => btnSaveVault?.focus());
    } else {
      resetWordCanvasToBlank(container);
    }
  });

  if (btnSaveVault) {
    btnSaveVault.addEventListener('click', () => {
      closeRefreshModal();
      performWordSave(container, { clearAfterSave: true });
    });
  }

  if (btnSaveOutgoing) {
    btnSaveOutgoing.addEventListener('click', () => {
      closeRefreshModal();
      container.__clearCanvasAfterOutgoing = true;
      if (typeof container.__openOutgoingModal === 'function') {
        container.__openOutgoingModal();
      } else {
        (container.querySelector('#btn-record-outgoing') || container.querySelector('#btn-quick-record-outgoing'))?.click();
      }
    });
  }

  if (btnDiscard) {
    btnDiscard.addEventListener('click', () => {
      closeRefreshModal();
      resetWordCanvasToBlank(container);
      showToast('Kanvas telah dikosongkan ke lembaran baru.', 'info');
    });
  }
}

function escapeHtml(str) {
  const div = document.createElement('div');
  div.textContent = str || '';
  return div.innerHTML;
}
