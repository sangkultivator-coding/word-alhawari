/**
 * mailMergeView.js — Enterprise Three-Panel Mail Merge Workspace (Surat Massal AI DocBuilder)
 * Arsitektur:
 * 1. Mail Merge Workflow Bar (4 langkah non-blocking + Simpan/Buka Template + Split Button Jalankan Mail Merge)
 * 2. Left Data Workspace Sidebar (320px resizable & collapsible: Data Sumber, Pemetaan Field, Daftar Penerima + Modal Full Grid)
 * 3. Center Main Document Editor (Desain Template + Ribbon + Smart Merge Field Bar + CM Rulers + Pratinjau Hasil + Bottom Status Bar)
 * 4. Right Contextual Utility Icon Rail (60px) + On-Demand Resizable Inspector Drawer (Template, Field, Halaman, Tata Letak, Penomoran, TTD & QR, AI, Pengaturan)
 *
 * Seluruh business logic existing, engine mailMerge.js, SIMDIK Live Pull, AI Analyzer/Mapper,
 * QR Batch Authorization, ekspor DOCX/ZIP/PDF/Cetak, Surat Keluar, dan integrasi Word Pro dipertahankan 100%.
 */

import { store } from '../state.js';
import { uiIcon } from './icons.js';
import { showToast } from './notification.js';
import { renderDocx } from '../docx/render.js';
import { smartSearchAndRank, matchesSmartQuery } from '../utils/smartSearch.js';
import { prepareDocModelForDocxExport } from '../letters/imageMedia.js';
import { exportPaperSheetsToPdf, exportBatchDocModelsToVectorPdf } from '../utils/pdfExport.js';
import { attachInteractiveImages, attachInteractiveSignatureElements } from './imageCanvasHelper.js';
import {
  attachPanelResizer,
  renderHorizontalCmRuler,
  renderVerticalCmRuler,
  syncZoomedPaperBox,
  attachFloatingSelectionToolbar,
  dispatchHeaderDocMeta,
  toggleAppFullscreen
} from './workspaceShellHelper.js';
import {
  MM_STORAGE_KEYS,
  MM_SYSTEM_TOKENS,
  getMailMergeUiPrefs,
  saveMailMergeUiPrefs,
  resetMailMergeUiPrefs,
  syncFieldMappings,
  autoMapAllFields,
  validateFieldMappings,
  buildAliasedRecordsForRender,
  categorizeMergeFields,
  pickSidebarPreviewColumns,
  analyzeMailMergeQuality,
  decoratePlaceholdersForEditorHtml,
  stripEditorPlaceholderSpans,
  formatDynamicOutputFilename
} from './mailMergeHelper.js';
import {
  fetchSimdikRombelsCloud,
  fetchSimdikStudentsCloud,
  getStoredAuthToken,
  recordOutgoingCloud
} from '../sync/workspaceClient.js';
import { downloadFile } from '../utils/download.js';
import { createZipPackage } from '../utils/zip.js';
import { sanitizeDocumentHtml, sanitizePastedHtml } from '../utils/htmlSanitizer.js';
import {
  runRenderDocxInWorker,
  runBatchDocxZipInWorker,
  runBatchPdfZipInWorker,
  runParseSpreadsheetInWorker
} from '../workers/workerClient.js';
import {
  createAutoRecoverController,
  openAutoRecoverModal
} from './unifiedEditorBridge.js';
import { renderReadOnlyDocumentHtml } from './outgoingLettersView.js';
import { runSafeWindowPrint, createSahkanProgressController } from './printChoiceModal.js';
import {
  docModelToSmartPages,
  buildDocModelFromSmartPagesData,
  renderTableBlockToHtml,
  renderSignatureTableHtml
} from './smartWordCanvas.js';
import { DEFAULT_KOP_DATA_URL } from '../letters/defaultKop.js';
import { sanitizeFilenamePart } from '../letters/smartNaming.js';
import { LETTER_TYPE_CODES, buildOrderedNomorSurat } from '../letters/numbering.js';
import { resolveSchoolProfileForUnit } from '../letters/schoolProfile.js';
import {
  registerVerificationInCloud,
  registerBatchVerificationsInCloud,
  buildVerificationId,
  buildVerificationPayload,
  generateQrPngDataUrl
} from '../letters/verification.js';
import { setLastKnownSyncRev } from '../sync/liveSync.js';
import { canSignWithRole } from '../auth/permissions.js';
import {
  analyzeSpreadsheetForMailMergeWithAi,
  mapPlaceholdersToCanvasTemplateWithAi
} from '../ai/client.js';
import {
  SAMPLE_TAGIHAN_ROWS,
  MAIL_MERGE_PRESETS,
  cloneMailMergeTemplate,
  parseSpreadsheetInput,
  heuristicAnalyzeColumns,
  buildRecipientUnits,
  buildRecipientDocModel,
  buildCombinedMailMergeDocModel,
  buildSampleXlsxBytes,
  resolveRowValue,
  convertTemplateSourceToMailMerge,
  renderHtmlTemplateForRecipient,
  normalizeTemplatePageSetup,
  normalizeSignatureConfig,
  buildRecipientVerificationEntry,
  syncSignatureInCanvasPages,
  adaptMailMergeSessionToUnit,
  compactCombinedMailMergeMedia,
  cleanMailMergePerihal,
  buildMailMergeVerificationSummaryList,
  inspectCanvasTablesForAi,
  stripUnauthorizedQrFromHtml,
  resolveUnitForRecipient
} from '../letters/mailMerge.js';

let cachedPreviewSampleQr = '';
function getSampleCanvasQrDataUrl() {
  if (!cachedPreviewSampleQr) {
    cachedPreviewSampleQr = generateQrPngDataUrl('https://copilot-dokumen-alhawari.netlify.app/?v=PREVIEW');
  }
  return cachedPreviewSampleQr;
}

function esc(value) {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function getDefaultDateIndonesian() {
  return new Date().toLocaleDateString('id-ID', {
    day: 'numeric',
    month: 'long',
    year: 'numeric'
  });
}

function getBatchAuthKey(session, units = []) {
  const sigCfg = normalizeSignatureConfig(session?.template?.signatureConfig);
  const rootProf = store.getState?.()?.schoolProfile || {};
  const smkPat = resolveSchoolProfileForUnit('smk', rootProf, []).numberingPattern || '';
  const smpPat = resolveSchoolProfileForUnit('smp', rootProf, []).numberingPattern || '';
  return `${session?.activeSheetName || 's'}|${session?.startSequence || 1}|${session?.letterDateText || ''}|${session?.template?.signerRole || 'kepala_sekolah'}|${sigCfg.rightQrMode}|${smkPat}|${smpPat}|${units.map(u => u?.key || '').join(',')}`;
}

function isCurrentBatchAuthorized(session, units = []) {
  if (!session || !Array.isArray(units) || units.length === 0) return false;
  const expectedKey = getBatchAuthKey(session, units);
  if (!session.authorizedBatchKey || session.authorizedBatchKey !== expectedKey) return false;
  const sigCfg = normalizeSignatureConfig(session?.template?.signatureConfig);
  if (sigCfg.showRightKepsekSig && sigCfg.rightQrMode === 'qr') {
    if (!(session.qrCache instanceof Map)) return false;
    const seqStart = Math.max(1, Number(session.startSequence) || 1);
    return units.every((u, idx) => {
      const cacheKey = `${session.activeSheetName || 's'}__${u?.key || idx}__${seqStart + idx}`;
      return Boolean(session.qrCache.get(cacheKey)?.qrDataUrl);
    });
  }
  return true;
}

function getActiveSheet(session) {
  return session.sheets.find(s => s.name === session.activeSheetName) || session.sheets[0] || {
    name: 'Sheet1',
    headers: [],
    records: []
  };
}

function getAliasedRecords(session, sheet) {
  return buildAliasedRecordsForRender(sheet?.records || [], session?.fieldMappings || []);
}

function syncMasterCanvasSignature(session, { preserveLayout = true, allowAppend = true } = {}) {
  const tpl = session?.template;
  if (!tpl || tpl.masterMode !== 'canvas_html' || !Array.isArray(tpl.masterPages) || tpl.masterPages.length === 0) return;
  const st = store.getState();
  const targetUnit = tpl.unitMode === 'smp' ? 'smp' : (tpl.unitMode === 'smk' ? 'smk' : (tpl.sourceUnitId || store.getActiveUnitId?.() || 'smk'));
  const resolvedSchool = resolveSchoolProfileForUnit(targetUnit, st.schoolProfile || {}, st.kopGallery || []);
  const sigCfg = normalizeSignatureConfig(tpl.signatureConfig);
  const sheet = getActiveSheet(session);
  const activeUnits = buildRecipientUnits(getAliasedRecords(session, sheet), tpl);
  const isAuthorized = isCurrentBatchAuthorized(session, activeUnits);
  const firstAuthEntry = (isAuthorized && activeUnits.length > 0)
    ? getCachedVerificationForRecipient(session, activeUnits[0], 0, { startSequence: session.startSequence })?.entry
    : null;
  tpl.masterPages = syncSignatureInCanvasPages(tpl.masterPages, tpl, resolvedSchool, {
    renderSignatureTableHtmlFn: renderSignatureTableHtml,
    formattedDate: session.letterDateText || '{{Tanggal_Surat}}',
    // QR Code TIDAK pernah tampil di kanvas maupun pratinjau sebelum batch disahkan secara resmi!
    previewQrDataUrl: (sigCfg.showRightKepsekSig && sigCfg.rightQrMode === 'qr' && isAuthorized)
      ? (firstAuthEntry?.qrDataUrl || getSampleCanvasQrDataUrl())
      : '',
    preserveLayout,
    allowAppend
  });
}

function initSessionState() {
  const uiPrefs = getMailMergeUiPrefs();
  const initialRecords = SAMPLE_TAGIHAN_ROWS.map((row, idx) => ({
    _rowId: `sample_${idx + 1}`,
    _rowNum: idx + 1,
    _included: true,
    ...row
  }));
  const headers = Object.keys(SAMPLE_TAGIHAN_ROWS[0]);
  const preset = cloneMailMergeTemplate(MAIL_MERGE_PRESETS.tagihan_keuangan);
  preset.masterMode = 'structured';
  preset.hideZeroTableRows = true;
  preset.pageSetup = normalizeTemplatePageSetup(store.getLetterOptions?.() || {}, { paperSize: 'f4' });
  preset.paperSize = preset.pageSetup.paperSize;

  return {
    rightViewMode: 'canvas', // Default 'canvas' (Desain Template) sesuai referensi enterprise
    leftSubTab: 'all', // 'all' | 'source' | 'mapping' | 'recipients'
    collapsedSections: { source: false, mapping: false, recipients: false },
    activeInspector: uiPrefs.activeInspector || '', // '' = tertutup by default
    focusMode: false,
    ribbonCollapsed: uiPrefs.ribbonCollapsed,
    showRulers: uiPrefs.showRulers,
    filenamePattern: uiPrefs.filenamePattern,
    fileName: 'Data_Tagihan_Siswa.xlsx',
    sourceType: 'sample',
    sheets: [
      {
        name: 'Tagihan_Keuangan',
        headers,
        records: initialRecords
      }
    ],
    activeSheetName: 'Tagihan_Keuangan',
    rowSearchQuery: '',
    filterClass: '',
    filterUnit: '',
    sortByCol: '',
    sortDir: 'asc',
    fieldMappings: [],
    fieldSearchQuery: '',
    aiPrompt: '',
    aiBusy: false,
    aiAnalysisNote: 'Data contoh tagihan aktif. Unggah file Excel/CSV atau tarik data SIMDIK, lalu sesuaikan pemetaan variabel dan desain surat di kanvas.',
    pendingAiPreview: null,
    template: preset,
    startSequence: Math.max(1, Number(store.getNextOutgoingSequence?.()) || 1),
    letterDateText: getDefaultDateIndonesian(),
    previewIndex: 0,
    canvasZoom: 0.85,
    zoomMode: 'fit-width', // 'fit-width' | 'fit-page' | 'manual'
    lastSavedRange: null,
    qrCache: new Map(),
    authorizedBatchKey: '',
    simdikFilter: 'LEVEL:SMK',
    simdikBusy: false,
    simdikRombels: null
  };
}

let cachedSession = null;

function getSession() {
  if (!cachedSession) {
    cachedSession = initSessionState();
  }
  return cachedSession;
}

function buildMergeOptions(session, { isAuthorized = false } = {}) {
  const st = store.getState();
  return {
    schoolProfile: st.schoolProfile || {},
    kopGallery: st.kopGallery || [],
    fallbackUnitId: store.getActiveUnitId?.() || 'smk',
    startSequence: Math.max(1, Number(session.startSequence) || 1),
    letterDateText: session.letterDateText || getDefaultDateIndonesian(),
    requireExplicitVerification: !isAuthorized,
    buildDocModelFromPages: buildDocModelFromSmartPagesData,
    renderTableBlockHtmlFn: renderTableBlockToHtml,
    renderSignatureTableHtmlFn: renderSignatureTableHtml
  };
}

function getCachedVerificationForRecipient(session, unitObj, rowIndex, opts) {
  const sigCfg = normalizeSignatureConfig(session.template?.signatureConfig);
  if (!sigCfg.showRightKepsekSig || sigCfg.rightQrMode !== 'qr') return null;
  if (!session.qrCache) session.qrCache = new Map();
  const seqStart = Math.max(1, Number(session.startSequence) || 1);
  const cacheKey = `${session.activeSheetName || 's'}__${unitObj?.key || rowIndex}__${seqStart + rowIndex}`;
  const existing = session.qrCache.get(cacheKey) || null;
  const entry = buildRecipientVerificationEntry(session.template, unitObj, rowIndex, {
    ...opts,
    existingCacheEntry: existing
  });
  session.qrCache.set(cacheKey, entry);
  return { cacheKey, entry };
}

function getAuthorizedEntriesForUnits(session, units = []) {
  if (!isCurrentBatchAuthorized(session, units)) return [];
  const sigCfg = normalizeSignatureConfig(session.template?.signatureConfig);
  if (!sigCfg.showRightKepsekSig || sigCfg.rightQrMode !== 'qr') return [];
  const seqStart = Math.max(1, Number(session.startSequence) || 1);
  return units.map((u, idx) => {
    const cacheKey = `${session.activeSheetName || 's'}__${u?.key || idx}__${seqStart + idx}`;
    return session.qrCache?.get(cacheKey) || null;
  });
}

async function authorizeBatchWithProgress(session, units, opts) {
  const sigCfg = normalizeSignatureConfig(session.template?.signatureConfig);
  const modeLabel = sigCfg.rightQrMode === 'qr'
    ? 'Barcode QR Unik / Halaman'
    : (sigCfg.rightQrMode === 'digital' ? 'TTD Digital Kepala Sekolah' : 'TTD Manual (Pulpen)');

  const steps = sigCfg.rightQrMode === 'qr'
    ? [
        'Validasi otorisasi & daftar penerima',
        `Membuat ${units.length} Barcode QR unik`,
        'Mendaftarkan verifikasi SAH ke server cloud',
        'Finalisasi stempel SAH & pratinjau'
      ]
    : [
        'Validasi data penerima & pejabat',
        'Memeriksa kelengkapan TTD digital',
        'Menyinkronkan tata letak seluruh surat',
        'Mengaktifkan status SAH'
      ];

  const progress = createSahkanProgressController({
    title: 'Proses Pengesahan Surat Massal',
    subtitle: `${units.length} surat aktif • Mode: ${modeLabel}`,
    steps
  });

  const yieldTick = () => new Promise(resolve => setTimeout(resolve, 0));

  progress.update(5, 'Memvalidasi data penerima & hak pengesahan...', 0);
  await yieldTick();

  const st = store.getState();
  if (sigCfg.rightQrMode === 'qr') {
    const signCheck = canSignWithRole(st.authUser, st.authPermissions, session.template?.signerRole || 'kepala_sekolah');
    if (!signCheck.allowed) {
      await progress.fail(`Pengesahan ditolak: ${signCheck.reason}`, 0);
      showToast(`Pengesahan Ditolak: ${signCheck.reason}`, 'error');
      return { ok: false };
    }

    const entries = [];
    const toRegister = [];
    const chunkBuildSize = Math.max(5, Math.min(20, Math.ceil(units.length / 12)));

    for (let i = 0; i < units.length; i++) {
      const res = getCachedVerificationForRecipient(session, units[i], i, opts);
      if (res?.entry) {
        entries.push(res.entry);
        if (!res.entry.registered) {
          toRegister.push({ cacheKey: res.cacheKey, entry: res.entry });
        }
      } else {
        entries.push(null);
      }
      if ((i + 1) % chunkBuildSize === 0 || i === units.length - 1) {
        const pct = 10 + Math.round(((i + 1) / units.length) * 50);
        progress.update(pct, `Membuat Barcode QR unik (${i + 1} / ${units.length} surat)...`, 1);
        await yieldTick();
      }
    }

    if (toRegister.length > 0) {
      progress.update(62, `Mengirim ${toRegister.length} Barcode QR ke server verifikasi...`, 2);
      const regResult = await registerBatchVerificationsInCloud(
        toRegister.map(item => item.entry.payload),
        {
          chunkSize: 35,
          onProgress: ({ processed, total }) => {
            const ratio = total > 0 ? processed / total : 1;
            const pct = 62 + Math.round(ratio * 33);
            progress.update(pct, `Mendaftarkan verifikasi QR ke cloud (${processed} / ${total})...`, 2);
          }
        }
      );

      if (!regResult.ok || regResult.registeredCount < toRegister.length) {
        const regIdSet = new Set(Array.isArray(regResult.registeredIds) ? regResult.registeredIds : []);
        toRegister.forEach(item => {
          if (regIdSet.has(item.entry?.payload?.verificationId)) {
            item.entry.registered = true;
            session.qrCache.set(item.cacheKey, item.entry);
          }
        });
        await progress.fail(
          `Sebagian/seluruh pengesahan QR gagal didaftarkan (${regResult.registeredCount || 0}/${toRegister.length}: ${regResult.error || 'offline'}). Barcode belum diaktifkan agar data tetap valid.`,
          2
        );
        showToast(`Pengesahan QR gagal (${regResult.registeredCount || 0}/${toRegister.length}): ${regResult.error || 'server tidak terjangkau'}`, 'error');
        return { ok: false, error: regResult.error || 'cloud_error' };
      }

      toRegister.forEach(item => {
        item.entry.registered = true;
        session.qrCache.set(item.cacheKey, item.entry);
      });
    }

    progress.update(98, 'Menyinkronkan pratinjau surat & status SAH...', 3);
    await yieldTick();
    session.authorizedBatchKey = getBatchAuthKey(session, units);
    await progress.complete(`Pengesahan berhasil. ${units.length} Barcode QR siap dicetak.`);
    return { ok: true, entries };
  }

  if (sigCfg.rightQrMode === 'digital') {
    progress.update(25, 'Memeriksa gambar TTD Digital Kepala Sekolah...', 1);
    await yieldTick();
    const unitCheck = session.template?.unitMode === 'smp'
      ? 'smp'
      : (session.template?.unitMode === 'smk' ? 'smk' : (session.template?.sourceUnitId || store.getActiveUnitId?.() || 'smk'));
    const resolved = resolveSchoolProfileForUnit(unitCheck, st.schoolProfile || {}, st.kopGallery || []);
    if (!resolved.principalSignatureImage) {
      await progress.fail('Gambar TTD Kepala Sekolah belum di-upload di Profil & Kop.', 1);
      showToast('Gambar TTD Kepala Sekolah belum di-upload di Profil & Kop.', 'warning');
      document.querySelector('.nav-tab[data-tab="school"]')?.click();
      return { ok: false };
    }
    progress.update(72, `Menerapkan TTD Digital ke ${units.length} surat...`, 2);
    await yieldTick();
    progress.update(95, 'Menyelesaikan pengesahan...', 3);
    await yieldTick();
    session.authorizedBatchKey = getBatchAuthKey(session, units);
    await progress.complete(`Disahkan dengan TTD Digital Kepala Sekolah (${units.length} surat).`);
    return { ok: true, entries: [] };
  }

  progress.update(45, 'Menyiapkan ruang tanda tangan pulpen manual...', 1);
  await yieldTick();
  progress.update(85, 'Menyinkronkan tata letak surat...', 2);
  await yieldTick();
  session.authorizedBatchKey = getBatchAuthKey(session, units);
  await progress.complete(`Mode TTD pulpen manual diterapkan (${units.length} surat).`);
  return { ok: true, entries: [] };
}

/**
 * Publik Export — Mengimpor template surat rapi dari Word Pro, Halaman Kerja, atau Gudang Surat ke sesi Mail Merge aktif.
 */
export function importDocumentToMailMergeSession({
  sourceType = 'wordpro',
  smartDocument = null,
  canvasDocument = null,
  vaultLetter = null
} = {}) {
  const session = getSession();
  const st = store.getState();
  const nextTpl = convertTemplateSourceToMailMerge({
    sourceType,
    smartDocument: smartDocument || st.smartDocument,
    canvasDocument: canvasDocument || st.document,
    vaultLetter,
    docModelToSmartPagesFn: docModelToSmartPages,
    letterOptions: store.getLetterOptions?.() || {},
    schoolProfile: st.schoolProfile || {},
    currentTemplate: session.template
  });
  session.template = nextTpl;
  session.rightViewMode = 'canvas';
  session.previewIndex = 0;
  session.authorizedBatchKey = '';
  const sheet = getActiveSheet(session);
  session.fieldMappings = syncFieldMappings(session.fieldMappings, nextTpl, sheet.headers || []);
  syncMasterCanvasSignature(session, { preserveLayout: true });
  session.aiAnalysisNote = `Template "${nextTpl.sourceLabel}" (${nextTpl.pageSetup?.paperSize?.toUpperCase() || 'A4'}) berhasil dimuat. Hubungkan variabel di panel Pemetaan Field atau gunakan AI Pemetaan Placeholder.`;
  return nextTpl;
}

function materializeStructuredPresetToCanvas(session) {
  const tpl = session.template;
  if (tpl.masterMode === 'canvas_html' && Array.isArray(tpl.masterPages) && tpl.masterPages.length > 0) {
    syncMasterCanvasSignature(session, { preserveLayout: true });
    return;
  }
  const sheet = getActiveSheet(session);
  const virtualRow = {};
  (sheet.headers || []).forEach(h => {
    virtualRow[h] = `{{${h}}}`;
  });
  const st = store.getState();
  const cloned = cloneMailMergeTemplate(tpl);
  const origTableMode = cloned.tableConfig?.mode || 'breakdown_rows';
  const hadDynamicTable = origTableMode !== 'none';
  if (hadDynamicTable) {
    cloned.tableConfig = { ...cloned.tableConfig, mode: 'none' };
  }
  const placeholderModel = buildRecipientDocModel(
    cloned,
    { key: 'master', primaryRow: virtualRow, rows: [virtualRow] },
    0,
    {
      schoolProfile: st.schoolProfile || {},
      kopGallery: st.kopGallery || [],
      fallbackUnitId: store.getActiveUnitId?.() || 'smk',
      startSequence: session.startSequence,
      letterDateText: '{{Tanggal_Surat}}',
      // Wajib kunci QR sebelum disahkan: jangan pernah mencetak QR sementara ke kanvas awal!
      requireExplicitVerification: true,
      verificationEntry: null
    }
  );
  const tb = (placeholderModel.blocks || []).find(b => b?.type === 'letterTitle');
  if (tb) tb.nomor = 'Nomor: {{Nomor_Surat}}';

  if (hadDynamicTable) {
    const idxSig = (placeholderModel.blocks || []).findIndex(b => b?.type === 'letterSignature');
    const openCount = String(tpl.openingText || '').split(/\r?\n/).map(s => s.trim()).filter(Boolean).length;
    const desiredIdx = 2 + Math.max(1, openCount);
    const insertIdx = idxSig >= 0 ? Math.min(idxSig, desiredIdx) : Math.min(placeholderModel.blocks.length, desiredIdx);
    placeholderModel.blocks.splice(insertIdx, 0, {
      type: 'paragraph',
      runs: [{ text: '[[TABEL_MAIL_MERGE]]' }]
    });
  }

  const converted = docModelToSmartPages(placeholderModel, st.schoolProfile || {});
  const setup = normalizeTemplatePageSetup(tpl.pageSetup, store.getLetterOptions?.() || {});
  tpl.masterMode = 'canvas_html';
  tpl.masterPages = converted.pages.map((p, i) => ({
    id: p?.id || `mm-canvas-p-${i + 1}`,
    html: stripUnauthorizedQrFromHtml(stripEditorPlaceholderSpans(p?.html || '<p><br></p>'))
  }));
  tpl.pageSetup = setup;
  tpl.paperSize = setup.paperSize;
  tpl.sourceLabel = tpl.name || 'Template Mail Merge';
}

function buildPreviewEnvelopeFromPages({
  pages = [],
  schoolProfile = {},
  pageSetup = {},
  nomorSurat = '-',
  title = 'Surat Mail Merge',
  recipientName = '-',
  signerRole = 'kepala_sekolah'
} = {}) {
  const cleanedPages = (Array.isArray(pages) ? pages : []).map((p) => ({
    ...p,
    html: stripEditorPlaceholderSpans(String(p?.html || '<p><br></p>'))
      .replace(/\b(sig-el-selected|sig-el-dragging|is-selected)\b/g, '')
  }));
  return {
    id: `mm_prev_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
    title,
    nomorSurat,
    tanggalSurat: '',
    recipientName,
    signerRole,
    verificationStatus: 'manual',
    isVerifiedSah: false,
    documentSnapshot: {
      profile: pageSetup.paperSize === 'f4' ? 'suratDinasF4' : 'suratDinas',
      paperSize: pageSetup.paperSize,
      orientation: pageSetup.orientation,
      customMargins: pageSetup.margins,
      fontFamily: pageSetup.fontFamily,
      fontSize: pageSetup.fontSize,
      lineSpacing: pageSetup.lineSpacing,
      pageSetup,
      targetUnitId: schoolProfile?.unitId || 'smk',
      letterData: {
        schoolProfile,
        kopImage: schoolProfile?.kopImage,
        options: pageSetup,
        formData: { nomorSurat }
      },
      blocks: []
    },
    smartPagesSnapshot: {
      pages: cleanedPages,
      letterOptions: {
        ...pageSetup,
        showKop: pageSetup.showKop !== false
      }
    }
  };
}

function buildRecipientPreviewEnvelope(session, unitObj, rowIndex, opts) {
  const tpl = session.template;
  const pageSetup = normalizeTemplatePageSetup(tpl.pageSetup, store.getLetterOptions?.() || {});
  const isAuthorized = Boolean(opts?.isAuthorized);
  const authorizedEntry = isAuthorized
    ? (opts?.verificationEntry || getCachedVerificationForRecipient(session, unitObj, rowIndex, opts)?.entry || null)
    : null;
  const effOpts = {
    ...opts,
    requireExplicitVerification: !isAuthorized,
    verificationEntry: authorizedEntry
  };

  if (tpl.masterMode === 'canvas_html' && Array.isArray(tpl.masterPages) && tpl.masterPages.length > 0) {
    const cleanTpl = {
      ...tpl,
      masterPages: tpl.masterPages.map(p => ({ ...p, html: stripEditorPlaceholderSpans(p.html || '') }))
    };
    const merged = renderHtmlTemplateForRecipient(cleanTpl, unitObj, rowIndex, effOpts);
    return {
      envelope: buildPreviewEnvelopeFromPages({
        pages: merged.pages,
        schoolProfile: merged.resolvedSchool,
        pageSetup: merged.pageSetup,
        nomorSurat: merged.nomorSurat,
        title: merged.titleText,
        recipientName: merged.recipientName,
        signerRole: tpl.signerRole || 'kepala_sekolah'
      }),
      mergedPages: merged.pages,
      resolvedSchool: merged.resolvedSchool,
      targetUnitId: merged.targetUnitId,
      nomorSurat: merged.nomorSurat,
      pageSetup: merged.pageSetup
    };
  }

  const docModel = buildRecipientDocModel(tpl, unitObj, rowIndex, effOpts);
  const school = docModel.letterData?.schoolProfile || effOpts.schoolProfile || {};
  const pages = docModelToSmartPages(docModel, school).pages || [];
  return {
    envelope: buildPreviewEnvelopeFromPages({
      pages,
      schoolProfile: school,
      pageSetup,
      nomorSurat: docModel.letterData?.formData?.nomorSurat || '-',
      title: docModel.meta?.title || tpl.letterTitle,
      recipientName: docModel.letterData?.formData?.recipientName || '-',
      signerRole: tpl.signerRole || 'kepala_sekolah'
    }),
    targetUnitId: docModel.targetUnitId,
    nomorSurat: docModel.letterData?.formData?.nomorSurat || '-',
    pageSetup,
    docModel
  };
}

function countWordsInTemplate(tpl) {
  let raw = '';
  if (tpl?.masterMode === 'canvas_html' && Array.isArray(tpl.masterPages)) {
    raw = tpl.masterPages.map(p => String(p?.html || '')).join(' ').replace(/<[^>]+>/g, ' ');
  } else {
    raw = `${tpl?.letterTitle || ''} ${tpl?.halTemplate || ''} ${tpl?.openingText || ''} ${tpl?.closingText || ''}`;
  }
  const words = raw.replace(/\s+/g, ' ').trim();
  return words ? words.split(' ').length : 0;
}

export function renderMailMergeView(container, { onNavigateTab = null } = {}) {
  if (!container) return;
  if (typeof container.__mmCleanup === 'function') {
    try { container.__mmCleanup(); } catch {}
    container.__mmCleanup = null;
  }
  const session = getSession();
  let cleanupFloatingToolbar = null;
  let globalOutsideClickHandler = null;

  const cleanupGlobalHooks = () => {
    if (typeof cleanupFloatingToolbar === 'function') {
      try { cleanupFloatingToolbar(); } catch {}
      cleanupFloatingToolbar = null;
    }
    if (globalOutsideClickHandler) {
      document.removeEventListener('click', globalOutsideClickHandler);
      globalOutsideClickHandler = null;
    }
  };
  container.__mmCleanup = cleanupGlobalHooks;

  // Pastikan template sudah menjadi editable canvas & fieldMappings tersinkron pada muat awal
  materializeStructuredPresetToCanvas(session);
  const initialSheet = getActiveSheet(session);
  session.fieldMappings = syncFieldMappings(session.fieldMappings, session.template, initialSheet.headers || []);

  const syncHeaderTitle = (saveStatus = 'Tersimpan otomatis', saveState = 'saved') => {
    const activeTitle = session.template?.letterTitle || session.template?.sourceLabel || session.template?.name || 'Mail Merge';
    dispatchHeaderDocMeta({
      title: activeTitle,
      saveStatus,
      saveState,
      editorKind: 'mail-merge'
    });
  };

  const applyNewSpreadsheet = (parsed, { autoAnalyze = true } = {}) => {
    session.fileName = parsed.fileName || 'Spreadsheet.xlsx';
    session.sourceType = parsed.sourceType || 'xlsx';
    session.sheets = Array.isArray(parsed.sheets) ? parsed.sheets : [];
    session.activeSheetName = parsed.activeSheetName || session.sheets[0]?.name || 'Sheet1';
    session.rowSearchQuery = '';
    session.filterClass = '';
    session.filterUnit = '';
    session.previewIndex = 0;
    session.authorizedBatchKey = '';

    const sheet = getActiveSheet(session);
    if (autoAnalyze && sheet.headers?.length > 0) {
      const analyzed = heuristicAnalyzeColumns(sheet.headers, sheet.records);
      if (session.template.masterMode === 'canvas_html') {
        session.template.recipientField = analyzed.recipientField;
        session.template.groupByField = analyzed.groupByField;
        session.template.tableConfig = analyzed.tableConfig;
        session.aiAnalysisNote = `Data "${sheet.name}" (${sheet.records.length} baris, ${sheet.headers.length} kolom) siap dipakai. Periksa pemetaan field atau jalankan AI Petakan Placeholder.`;
      } else {
        analyzed.pageSetup = normalizeTemplatePageSetup(session.template.pageSetup, store.getLetterOptions?.() || {});
        analyzed.paperSize = analyzed.pageSetup.paperSize;
        if (session.template?.signatureConfig) {
          analyzed.signatureConfig = normalizeSignatureConfig(session.template.signatureConfig);
        }
        session.template = analyzed;
        materializeStructuredPresetToCanvas(session);
        session.aiAnalysisNote = `Struktur "${sheet.name}" (${sheet.records.length} baris) dipetakan otomatis secara lokal.`;
      }
    }
    session.fieldMappings = syncFieldMappings(session.fieldMappings, session.template, sheet.headers || []);
  };

  const switchActiveSpreadsheetSheet = (nextSheetName, { switchToPreview = false, skipCanvasSync = false } = {}) => {
    const nextSheet = (session.sheets || []).find(s => s.name === nextSheetName);
    if (!nextSheet) return false;
    if (!skipCanvasSync && session.rightViewMode === 'canvas') {
      syncMasterPagesFromDom();
    }
    session.activeSheetName = nextSheet.name;
    session.rowSearchQuery = '';
    session.filterClass = '';
    session.filterUnit = '';
    session.previewIndex = 0;
    session.authorizedBatchKey = '';

    const headers = nextSheet.headers || [];
    const headerSet = new Set(headers);
    const analyzed = heuristicAnalyzeColumns(headers, nextSheet.records || []);
    if (!session.template.recipientField || !headerSet.has(session.template.recipientField)) {
      session.template.recipientField = analyzed.recipientField;
    }
    if (session.template.groupByField && !headerSet.has(session.template.groupByField)) {
      session.template.groupByField = analyzed.groupByField;
    }
    const curTblCfg = session.template.tableConfig || {};
    const hasMatchingTableCols = Array.isArray(curTblCfg.breakdownItems) && curTblCfg.breakdownItems.some(it => headerSet.has(it?.field))
      || Array.isArray(curTblCfg.columns) && curTblCfg.columns.some(c => headerSet.has(c?.field))
      || Array.isArray(curTblCfg.identityRows) && curTblCfg.identityRows.some(r => headerSet.has(r?.field));
    if (session.template.masterMode !== 'canvas_html' || !hasMatchingTableCols) {
      session.template.tableConfig = analyzed.tableConfig;
    }
    session.fieldMappings = syncFieldMappings(session.fieldMappings, session.template, headers);
    syncMasterCanvasSignature(session, { preserveLayout: true });
    if (switchToPreview) {
      session.rightViewMode = 'preview';
    }
    return true;
  };

  const getFilteredRecords = (sheet) => {
    const q = String(session.rowSearchQuery || '').trim().toLowerCase();
    const clsCol = (sheet.headers || []).find(h => /kelas|rombel/i.test(h));
    const unitCol = (sheet.headers || []).find(h => /unit|jenjang/i.test(h));
    let list = Array.isArray(sheet.records) ? [...sheet.records] : [];

    if (session.filterClass && clsCol) {
      list = list.filter(r => String(r?.[clsCol] || '').trim() === session.filterClass);
    }
    if (session.filterUnit && unitCol) {
      list = list.filter(r => String(r?.[unitCol] || '').trim().toUpperCase() === session.filterUnit.toUpperCase());
    }
    if (q) {
      list = smartSearchAndRank(list, q, row =>
        Object.entries(row)
          .filter(([k]) => !k.startsWith('_'))
          .map(([, v], idx) => ({ value: String(v ?? ''), weight: idx < 3 ? 3.0 : 1.5, isPrimary: idx < 2 }))
      , { enableSevereFallback: false }).map(x => x.item);
    }
    if (session.sortByCol && (sheet.headers || []).includes(session.sortByCol)) {
      const col = session.sortByCol;
      const mul = session.sortDir === 'desc' ? -1 : 1;
      list.sort((a, b) => String(a?.[col] ?? '').localeCompare(String(b?.[col] ?? ''), 'id', { numeric: true }) * mul);
    }
    return list;
  };

  const syncMasterPagesFromDom = () => {
    const editorEls = container.querySelectorAll('.mm-canvas-editable[data-page-idx]');
    if (!editorEls || editorEls.length === 0) return;
    session.template.masterPages = Array.from(editorEls).map((el, i) => ({
      id: session.template.masterPages?.[i]?.id || `mm-page-${i + 1}`,
      html: stripEditorPlaceholderSpans(el.innerHTML)
    }));

    for (const el of editorEls) {
      const tbl = el.querySelector('table.smart-sig-table, table[data-smart-role="signature"]');
      if (!tbl) continue;
      const cfg = normalizeSignatureConfig(session.template.signatureConfig);
      const readNumAttr = (attr, fallback) => {
        const raw = tbl.getAttribute(attr);
        if (raw === null || raw === '') return fallback;
        const n = Number(raw);
        return Number.isFinite(n) ? n : fallback;
      };
      const aWrapEl = tbl.querySelector('.smart-sig-admin-wrap, [data-sig-role="admin"]');
      const kWrapEl = tbl.querySelector('.smart-sig-kepsek-wrap, [data-sig-role="kepsek"]');
      const qWrapEl = tbl.querySelector('.smart-sig-qr-wrap, [data-sig-role="qr"]');
      cfg.leftColPct = readNumAttr('data-left-col-pct', cfg.leftColPct);
      cfg.sigGapPct = readNumAttr('data-gap-pct', cfg.sigGapPct);
      cfg.adminSigWidthCm = readNumAttr('data-admin-cm', cfg.adminSigWidthCm);
      cfg.kepsekSigWidthCm = readNumAttr('data-kepsek-cm', cfg.kepsekSigWidthCm);
      cfg.qrSizeCm = readNumAttr('data-qr-cm', cfg.qrSizeCm);

      const syncWrap = (wrapEl, attrPrefix, keyPrefix) => {
        const w = wrapEl?.getAttribute('data-wrap-mode') || tbl.getAttribute(`data-${attrPrefix}-wrap`);
        if (w) cfg[`${keyPrefix}WrapMode`] = w;
        const ox = wrapEl?.getAttribute('data-ox-cm') ?? tbl.getAttribute(`data-${attrPrefix}-ox`);
        if (ox !== null && ox !== '' && Number.isFinite(Number(ox))) cfg[`${keyPrefix}OffsetXCm`] = Number(ox);
        const oy = wrapEl?.getAttribute('data-oy-cm') ?? tbl.getAttribute(`data-${attrPrefix}-oy`);
        if (oy !== null && oy !== '' && Number.isFinite(Number(oy))) cfg[`${keyPrefix}OffsetYCm`] = Number(oy);
      };
      syncWrap(aWrapEl, 'admin', 'admin');
      syncWrap(kWrapEl, 'kepsek', 'kepsek');
      syncWrap(qWrapEl, 'qr', 'qr');

      const leftNameDom = tbl.querySelector('.smart-sig-left u')?.textContent?.trim() || '';
      if (leftNameDom && leftNameDom !== cfg.leftName) {
        cfg.leftName = leftNameDom;
        cfg.leftNameCustom = true;
      }
      session.template.signatureConfig = normalizeSignatureConfig(cfg);
      break;
    }

    // Update word count in status bar live without full re-render
    const wordEl = container.querySelector('#mm-sb-words');
    if (wordEl) wordEl.textContent = String(countWordsInTemplate(session.template));
  };

  const saveSelectionRange = (el) => {
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) return;
    const range = sel.getRangeAt(0);
    if (el && el.contains(range.commonAncestorContainer)) {
      session.lastSavedRange = range.cloneRange();
    }
  };

  const restoreSelectionAndFocus = () => {
    const targetEditable = container.querySelector('.mm-canvas-editable');
    if (session.lastSavedRange) {
      const sel = window.getSelection();
      if (sel) {
        try {
          sel.removeAllRanges();
          sel.addRange(session.lastSavedRange);
        } catch {}
      }
    } else if (targetEditable) {
      targetEditable.focus();
    }
  };

  const insertTokenAtCursor = (rawToken) => {
    if (session.rightViewMode !== 'canvas') {
      session.rightViewMode = 'canvas';
      renderFull();
    }
    const tokenText = rawToken.startsWith('{{') || rawToken.startsWith('[[') ? rawToken : `{{${rawToken}}}`;
    const isTableMarker = /^\[\[TABEL_MAIL_MERGE\]\]$/i.test(tokenText);
    const htmlToken = `<span class="mm-ph-token${isTableMarker ? ' is-table-marker' : ''}" data-mm-token="1">${esc(tokenText)}</span>&nbsp;`;
    restoreSelectionAndFocus();
    try {
      document.execCommand('insertHTML', false, htmlToken);
    } catch {
      const firstEl = container.querySelector('.mm-canvas-editable');
      if (firstEl) firstEl.insertAdjacentHTML('beforeend', htmlToken);
    }
    syncMasterPagesFromDom();
    const sheet = getActiveSheet(session);
    session.fieldMappings = syncFieldMappings(session.fieldMappings, session.template, sheet.headers || []);
    showToast(`Variabel ${tokenText} disisipkan ke dokumen.`, 'info');
  };

  const insertHtmlAtCursor = (htmlStr) => {
    if (session.rightViewMode !== 'canvas') {
      session.rightViewMode = 'canvas';
      renderFull();
    }
    restoreSelectionAndFocus();
    try {
      document.execCommand('insertHTML', false, htmlStr);
    } catch {
      const firstEl = container.querySelector('.mm-canvas-editable');
      if (firstEl) firstEl.insertAdjacentHTML('beforeend', htmlStr);
    }
    syncMasterPagesFromDom();
  };

  /* ========================================================================
     BATCH EXPORT & CLOUD HANDLERS (100% REAL LOGIC, DIPAKAI MENU & DIALOG)
     ======================================================================== */
  const runExportCombinedDocx = async ({ customFileName = '' } = {}) => {
    if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
    const sheet = getActiveSheet(session);
    const units = buildRecipientUnits(getAliasedRecords(session, sheet), session.template);
    if (units.length === 0) {
      showToast('Pilih minimal 1 penerima terlebih dahulu.', 'warning');
      return;
    }
    try {
      const isAuthorized = isCurrentBatchAuthorized(session, units);
      const opts = buildMergeOptions(session, { isAuthorized });
      const verificationEntries = getAuthorizedEntriesForUnits(session, units);
      showToast(
        isAuthorized
          ? `Menyusun 1 file Word (.docx) berisi ${units.length} surat SAH...`
          : `Menyusun 1 file Word (.docx) berisi ${units.length} surat...`,
        'info'
      );
      const cleanTpl = {
        ...session.template,
        masterPages: (session.template.masterPages || []).map(p => ({ ...p, html: stripEditorPlaceholderSpans(p.html || '') }))
      };
      const combinedDoc = buildCombinedMailMergeDocModel(cleanTpl, units, {
        ...opts,
        ...(isAuthorized && verificationEntries.length > 0 ? { verificationEntries } : {})
      });
      const { blob } = await runRenderDocxInWorker({ docModel: combinedDoc });
      const safeTitle = sanitizeFilenamePart(customFileName || session.template.letterTitle || 'Mail_Merge', 'Mail_Merge');
      const outName = safeTitle.toLowerCase().endsWith('.docx') ? safeTitle : `${safeTitle}_${units.length}_Surat.docx`;
      downloadFile(blob, outName);
      showToast(`Berhasil mengunduh ${units.length} surat dalam 1 file Word (${outName}).`, 'success');
    } catch (err) {
      showToast(`Gagal mengekspor .docx gabungan: ${err.message}`, 'error');
    }
  };

  const runExportZipDocx = async ({ filenamePattern = session.filenamePattern } = {}) => {
    if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
    const sheet = getActiveSheet(session);
    const units = buildRecipientUnits(getAliasedRecords(session, sheet), session.template);
    if (units.length === 0) {
      showToast('Pilih minimal 1 penerima terlebih dahulu.', 'warning');
      return;
    }
    const progress = createSahkanProgressController({
      title: 'Membuat Paket ZIP (.docx Terpisah)',
      completeTitle: 'Paket ZIP Selesai (100%)',
      failTitle: 'Ekspor ZIP Gagal',
      subtitle: `${units.length} berkas Word terpisah • Pola: ${filenamePattern || 'Default'}`,
      steps: ['Menyiapkan dokumen per penerima', 'Merender berkas .docx (Worker)', 'Mengompresi & mengunduh .zip']
    });
    try {
      const isAuthorized = isCurrentBatchAuthorized(session, units);
      const opts = buildMergeOptions(session, { isAuthorized });
      const verificationEntries = getAuthorizedEntriesForUnits(session, units);
      const usedNames = new Map();
      const safeTitle = sanitizeFilenamePart(session.template.letterTitle || 'Surat', 'Surat');
      const cleanTpl = {
        ...session.template,
        masterPages: (session.template.masterPages || []).map(p => ({ ...p, html: stripEditorPlaceholderSpans(p.html || '') }))
      };

      progress.update(5, `Menyiapkan ${units.length} dokumen penerima...`, 0);
      const workerItems = [];
      for (let idx = 0; idx < units.length; idx++) {
        const docModel = buildRecipientDocModel(cleanTpl, units[idx], idx, {
          ...opts,
          verificationEntry: isAuthorized ? (verificationEntries[idx] || null) : null
        });
        const recipient = docModel.letterData?.formData?.recipientName || `Penerima_${idx + 1}`;
        let fileNameNoExt = formatDynamicOutputFilename(filenamePattern, {
          row: units[idx]?.primaryRow || {},
          fallbackRecipient: recipient,
          index: idx,
          ext: ''
        });
        const dupCount = usedNames.get(fileNameNoExt) || 0;
        usedNames.set(fileNameNoExt, dupCount + 1);
        if (dupCount > 0) fileNameNoExt = `${fileNameNoExt}_${dupCount + 1}`;
        workerItems.push({ fileName: `${fileNameNoExt}.docx`, docModel });
        if (idx % 30 === 29) {
          progress.update(5 + Math.round(((idx + 1) / units.length) * 15), `Menyiapkan data ${idx + 1}/${units.length}...`, 0);
          await new Promise(r => setTimeout(r, 0));
        }
      }

      progress.update(20, `Merender ${units.length} berkas Word di background...`, 1);
      const zipRes = await runBatchDocxZipInWorker({
        items: workerItems,
        onProgress: ({ done, total, stage, detail }) => {
          if (stage === 'compress') {
            progress.update(92, detail || 'Mengompresi arsip ZIP...', 2);
          } else {
            const pct = 20 + Math.round((done / Math.max(1, total)) * 70);
            progress.update(pct, detail || `Menyusun berkas Word ${done} dari ${total}...`, 1);
          }
        }
      });
      downloadFile(zipRes.blob, `${safeTitle}_${units.length}_Dokumen.zip`);
      await progress.complete(`Paket ZIP berisi ${units.length} file Word selesai diunduh.`);
      showToast(`Paket ZIP berisi ${units.length} file Word berhasil diunduh.`, 'success');
    } catch (err) {
      await progress.fail(`Gagal membuat paket ZIP: ${err.message}`);
      showToast(`Gagal membuat paket ZIP: ${err.message}`, 'error');
    }
  };

  const runExportPdf = async ({ customFileName = '' } = {}) => {
    if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
    const sheet = getActiveSheet(session);
    const units = buildRecipientUnits(getAliasedRecords(session, sheet), session.template);
    if (units.length === 0) {
      showToast('Pilih minimal 1 penerima terlebih dahulu.', 'warning');
      return;
    }
    const pageSetup = normalizeTemplatePageSetup(session.template.pageSetup, store.getLetterOptions?.() || {});
    const isAuthorized = isCurrentBatchAuthorized(session, units);
    const opts = buildMergeOptions(session, { isAuthorized });
    const verificationEntries = getAuthorizedEntriesForUnits(session, units);
    const safeTitle = sanitizeFilenamePart(customFileName || session.template.letterTitle || 'Mail_Merge', 'Mail_Merge');
    const outPdfName = safeTitle.toLowerCase().endsWith('.pdf') ? safeTitle : `${safeTitle}_${units.length}_Surat.pdf`;
    const progress = createSahkanProgressController({
      title: 'Menyusun Berkas PDF Massal',
      completeTitle: 'Berkas PDF Siap (100%)',
      failTitle: 'Ekspor PDF Gagal',
      subtitle: `${units.length} surat aktif • Kertas ${(pageSetup.paperSize || 'a4').toUpperCase()}`,
      steps: [
        'Menyiapkan tata letak seluruh halaman',
        'Mengonversi halaman menjadi lembaran PDF',
        'Menggabungkan & mengunduh berkas PDF'
      ]
    });
    try {
      progress.update(5, `Menyusun ${units.length} dokumen PDF Vektor...`, 0);
      const vectorEntries = [];
      for (let idx = 0; idx < units.length; idx++) {
        const built = buildRecipientPreviewEnvelope(session, units[idx], idx, {
          ...opts,
          isAuthorized,
          verificationEntry: isAuthorized ? (verificationEntries[idx] || null) : null
        });
        const effSetup = built.pageSetup || pageSetup;
        const baseRecSchool = built.resolvedSchool || built.docModel?.letterData?.schoolProfile || opts.schoolProfile || {};
        const resolvedKopImg = baseRecSchool.kopImage
          || built.envelope?.documentSnapshot?.letterData?.kopImage
          || session.template?.sourceKopImage
          || DEFAULT_KOP_DATA_URL;
        const effSchool = { ...baseRecSchool, kopImage: resolvedKopImg };
        let model = built.docModel || null;
        if (!model && Array.isArray(built.mergedPages) && built.mergedPages.length > 0) {
          model = buildDocModelFromSmartPagesData({
            pages: built.mergedPages,
            schoolProfile: effSchool,
            letterOptions: effSetup
          });
        }
        if (model && Array.isArray(model.blocks) && model.blocks.length > 0) {
          const kopBlk = model.blocks.find(b => b?.type === 'letterKop');
          if (kopBlk) {
            if (!kopBlk.image && resolvedKopImg) kopBlk.image = resolvedKopImg;
            kopBlk.school = kopBlk.school ? { ...effSchool, ...kopBlk.school, kopImage: kopBlk.image || resolvedKopImg } : effSchool;
          } else if (effSetup.showKop !== false && resolvedKopImg) {
            model.blocks.unshift({ type: 'letterKop', school: effSchool, image: resolvedKopImg });
          }
          const qrEntry = isAuthorized ? (verificationEntries[idx] || null) : null;
          const sigCfgPdf = normalizeSignatureConfig(session.template?.signatureConfig);
          const effectiveSigMode = (isAuthorized && qrEntry?.qrDataUrl)
            ? 'qr'
            : (sigCfgPdf.rightQrMode === 'digital' ? 'digital' : 'manual');
          vectorEntries.push({
            docModel: model,
            options: {
              paperSize: effSetup.paperSize || pageSetup.paperSize,
              orientation: effSetup.orientation || pageSetup.orientation,
              margins: effSetup.margins || pageSetup.margins,
              fontFamily: effSetup.fontFamily || pageSetup.fontFamily,
              fontSize: effSetup.fontSize || pageSetup.fontSize,
              lineHeight: effSetup.lineHeight || pageSetup.lineHeight,
              qrDataUrl: (isAuthorized && qrEntry?.qrDataUrl) ? qrEntry.qrDataUrl : '',
              signatureMode: effectiveSigMode,
              schoolProfile: effSchool
            }
          });
        }
        if (idx % 20 === 19) {
          progress.update(5 + Math.round(((idx + 1) / units.length) * 35), `Mempersiapkan data ${idx + 1}/${units.length}...`, 0);
          await new Promise(r => setTimeout(r, 0));
        }
      }
      if (vectorEntries.length === 0) {
        throw new Error('Tidak ada dokumen valid untuk diekspor ke PDF.');
      }
      const res = await exportBatchDocModelsToVectorPdf({
        entries: vectorEntries,
        fileName: outPdfName,
        onProgress: ({ done, total }) => {
          const pct = 40 + Math.round((done / Math.max(1, total)) * 55);
          progress.update(pct, `Menyusun PDF Vektor ${done} dari ${total} surat...`, done >= total ? 2 : 1);
        }
      });
      const kb = Math.max(1, Math.round(res.sizeBytes / 1024));
      await progress.complete(`PDF Vektor ${res.pageCount} halaman (${kb} KB) selesai diunduh.`);
      showToast(`Berhasil mengunduh PDF Vektor ${outPdfName} (${res.pageCount} halaman, ${kb} KB).`, 'success');
    } catch (err) {
      await progress.fail(`Gagal membuat PDF: ${err.message || 'kesalahan tidak diketahui'}`);
      showToast(`Gagal mengekspor PDF: ${err.message}`, 'error');
    }
  };

  const runExportZipPdf = async ({ filenamePattern = session.filenamePattern } = {}) => {
    if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
    const sheet = getActiveSheet(session);
    const units = buildRecipientUnits(getAliasedRecords(session, sheet), session.template);
    if (units.length === 0) {
      showToast('Pilih minimal 1 penerima terlebih dahulu.', 'warning');
      return;
    }
    const pageSetup = normalizeTemplatePageSetup(session.template.pageSetup, store.getLetterOptions?.() || {});
    const isAuthorized = isCurrentBatchAuthorized(session, units);
    const opts = buildMergeOptions(session, { isAuthorized });
    const verificationEntries = getAuthorizedEntriesForUnits(session, units);
    const safeTitle = sanitizeFilenamePart(session.template.letterTitle || 'Surat', 'Surat');
    const sigCfgPdf = normalizeSignatureConfig(session.template?.signatureConfig);

    const progress = createSahkanProgressController({
      title: 'Membuat Paket ZIP (.pdf Terpisah)',
      completeTitle: 'Paket ZIP PDF Selesai (100%)',
      failTitle: 'Ekspor ZIP PDF Gagal',
      subtitle: `${units.length} berkas PDF Vektor terpisah • Pola: ${filenamePattern || 'Default'}`,
      steps: ['Menyiapkan dokumen per penerima', 'Merender berkas PDF Vektor (Worker)', 'Mengompresi & mengunduh .zip']
    });
    try {
      progress.update(5, `Menyiapkan ${units.length} dokumen penerima...`, 0);
      const usedNames = new Map();
      const workerItems = [];
      for (let idx = 0; idx < units.length; idx++) {
        const built = buildRecipientPreviewEnvelope(session, units[idx], idx, {
          ...opts,
          isAuthorized,
          verificationEntry: isAuthorized ? (verificationEntries[idx] || null) : null
        });
        const effSetup = built.pageSetup || pageSetup;
        const baseRecSchool = built.resolvedSchool || built.docModel?.letterData?.schoolProfile || opts.schoolProfile || {};
        const resolvedKopImg = baseRecSchool.kopImage
          || built.envelope?.documentSnapshot?.letterData?.kopImage
          || session.template?.sourceKopImage
          || DEFAULT_KOP_DATA_URL;
        const effSchool = { ...baseRecSchool, kopImage: resolvedKopImg };
        let model = built.docModel || null;
        if (!model && Array.isArray(built.mergedPages) && built.mergedPages.length > 0) {
          model = buildDocModelFromSmartPagesData({
            pages: built.mergedPages,
            schoolProfile: effSchool,
            letterOptions: effSetup
          });
        }
        if (model && Array.isArray(model.blocks) && model.blocks.length > 0) {
          const kopBlk = model.blocks.find(b => b?.type === 'letterKop');
          if (kopBlk) {
            if (!kopBlk.image && resolvedKopImg) kopBlk.image = resolvedKopImg;
            kopBlk.school = kopBlk.school ? { ...effSchool, ...kopBlk.school, kopImage: kopBlk.image || resolvedKopImg } : effSchool;
          } else if (effSetup.showKop !== false && resolvedKopImg) {
            model.blocks.unshift({ type: 'letterKop', school: effSchool, image: resolvedKopImg });
          }
          const qrEntry = isAuthorized ? (verificationEntries[idx] || null) : null;
          const effectiveSigMode = (isAuthorized && qrEntry?.qrDataUrl)
            ? 'qr'
            : (sigCfgPdf.rightQrMode === 'digital' ? 'digital' : 'manual');
          const recipient = model.letterData?.formData?.recipientName || units[idx]?.key || `Penerima_${idx + 1}`;
          let fileNameNoExt = formatDynamicOutputFilename(filenamePattern, {
            row: units[idx]?.primaryRow || {},
            fallbackRecipient: recipient,
            index: idx,
            ext: ''
          });
          const dupCount = usedNames.get(fileNameNoExt) || 0;
          usedNames.set(fileNameNoExt, dupCount + 1);
          if (dupCount > 0) fileNameNoExt = `${fileNameNoExt}_${dupCount + 1}`;

          workerItems.push({
            fileName: `${fileNameNoExt}.pdf`,
            docModel: model,
            options: {
              paperSize: effSetup.paperSize || pageSetup.paperSize,
              orientation: effSetup.orientation || pageSetup.orientation,
              margins: effSetup.margins || pageSetup.margins,
              fontFamily: effSetup.fontFamily || pageSetup.fontFamily,
              fontSize: effSetup.fontSize || pageSetup.fontSize,
              lineHeight: effSetup.lineHeight || pageSetup.lineHeight,
              qrDataUrl: (isAuthorized && qrEntry?.qrDataUrl) ? qrEntry.qrDataUrl : '',
              signatureMode: effectiveSigMode,
              schoolProfile: effSchool
            }
          });
        }
        if (idx % 25 === 24) {
          progress.update(5 + Math.round(((idx + 1) / units.length) * 15), `Menyiapkan data ${idx + 1}/${units.length}...`, 0);
          await new Promise(r => setTimeout(r, 0));
        }
      }
      if (workerItems.length === 0) {
        throw new Error('Tidak ada dokumen valid untuk diekspor ke ZIP PDF.');
      }

      progress.update(20, `Merender ${workerItems.length} berkas PDF Vektor di background...`, 1);
      const zipRes = await runBatchPdfZipInWorker({
        items: workerItems,
        onProgress: ({ done, total, stage, detail }) => {
          if (stage === 'compress') {
            progress.update(92, detail || 'Mengompresi arsip ZIP PDF...', 2);
          } else {
            const pct = 20 + Math.round((done / Math.max(1, total)) * 70);
            progress.update(pct, detail || `Menyusun PDF Vektor ${done} dari ${total}...`, 1);
          }
        }
      });
      const kb = Math.max(1, Math.round(zipRes.sizeBytes / 1024));
      downloadFile(zipRes.blob, `${safeTitle}_${workerItems.length}_PDF.zip`);
      await progress.complete(`Paket ZIP berisi ${workerItems.length} file PDF Vektor (${kb} KB) selesai diunduh.`);
      showToast(`Paket ZIP berisi ${workerItems.length} file PDF Vektor berhasil diunduh.`, 'success');
    } catch (err) {
      await progress.fail(`Gagal membuat paket ZIP PDF: ${err.message || 'kesalahan tidak diketahui'}`);
      showToast(`Gagal membuat paket ZIP PDF: ${err.message}`, 'error');
    }
  };

  const runPrintAll = () => {
    if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
    const sheet = getActiveSheet(session);
    const units = buildRecipientUnits(getAliasedRecords(session, sheet), session.template);
    if (units.length === 0) {
      showToast('Pilih minimal 1 penerima terlebih dahulu.', 'warning');
      return;
    }
    const isAuthorized = isCurrentBatchAuthorized(session, units);
    const opts = buildMergeOptions(session, { isAuthorized });
    const verificationEntries = getAuthorizedEntriesForUnits(session, units);
    const htmlUnits = units.map((u, idx) => {
      const built = buildRecipientPreviewEnvelope(session, u, idx, {
        ...opts,
        isAuthorized,
        verificationEntry: isAuthorized ? (verificationEntries[idx] || null) : null
      });
      return `<div class="mm-print-doc-unit">${renderReadOnlyDocumentHtml(built.envelope, { signatureMode: 'manual', isForPrint: true })}</div>`;
    }).join('');

    document.getElementById('outgoing-print-sandbox')?.remove();
    const sandbox = document.createElement('div');
    sandbox.id = 'outgoing-print-sandbox';
    sandbox.className = 'print-only-sheet';
    sandbox.innerHTML = htmlUnits;
    document.body.appendChild(sandbox);
    document.body.classList.add('printing-outgoing-item');

    const pageSetup = normalizeTemplatePageSetup(session.template.pageSetup, store.getLetterOptions?.() || {});
    runSafeWindowPrint({
      paperSize: pageSetup.paperSize,
      orientation: pageSetup.orientation,
      margins: pageSetup.margins,
      onAfterPrint: () => {
        document.body.classList.remove('printing-outgoing-item');
        sandbox.remove();
      }
    });
  };

  const runAuthorizeBatch = async () => {
    if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
    const sheet = getActiveSheet(session);
    const units = buildRecipientUnits(getAliasedRecords(session, sheet), session.template);
    if (units.length === 0) {
      showToast('Pilih minimal 1 penerima terlebih dahulu.', 'warning');
      return false;
    }
    const opts = buildMergeOptions(session, { isAuthorized: true });
    const res = await authorizeBatchWithProgress(session, units, opts);
    if (res?.ok) {
      syncMasterCanvasSignature(session, { preserveLayout: true });
      renderFull();
      return true;
    }
    return false;
  };

  const runSaveToOutgoing = async () => {
    if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
    const sheet = getActiveSheet(session);
    const units = buildRecipientUnits(getAliasedRecords(session, sheet), session.template);
    if (units.length === 0) {
      showToast('Pilih minimal 1 penerima terlebih dahulu.', 'warning');
      return;
    }
    const isAuthorized = isCurrentBatchAuthorized(session, units);
    const opts = buildMergeOptions(session, { isAuthorized });
    const verificationEntries = getAuthorizedEntriesForUnits(session, units);
    const pageSetup = normalizeTemplatePageSetup(session.template.pageSetup, store.getLetterOptions?.() || {});
    const sigCfg = normalizeSignatureConfig(session.template.signatureConfig);
    const progress = createSahkanProgressController({
      title: 'Menyimpan Gabungan ke Surat Keluar',
      completeTitle: 'Tersimpan & Tersinkron (100%)',
      failTitle: 'Gagal Menyimpan Surat',
      subtitle: `Menggabungkan ${units.length} surat penerima ke dalam 1 arsip Surat Keluar`,
      steps: [
        'Menggabungkan seluruh halaman siswa',
        'Menyinkronkan verifikasi QR & aset bersama',
        'Mencatat ke Buku Surat Keluar'
      ]
    });

    try {
      progress.update(10, `Menyusun ${units.length} surat penerima menjadi 1 arsip gabungan...`, 0);
      const combinedPages = [];
      let firstBuilt = null;
      let lastBuilt = null;
      const unitSet = new Set();
      const resolvedVerEntries = [];

      for (let idx = 0; idx < units.length; idx++) {
        let verEntry = isAuthorized ? (verificationEntries[idx] || null) : null;
        if (isAuthorized && sigCfg.rightQrMode === 'qr' && !verEntry) {
          verEntry = getCachedVerificationForRecipient(session, units[idx], idx, opts)?.entry || null;
        }
        resolvedVerEntries.push(verEntry);

        const built = buildRecipientPreviewEnvelope(session, units[idx], idx, {
          ...opts,
          isAuthorized,
          verificationEntry: verEntry
        });
        if (idx === 0) firstBuilt = built;
        lastBuilt = built;
        if (built.targetUnitId) unitSet.add(built.targetUnitId);
        const recSchool = built.envelope?.documentSnapshot?.letterData?.schoolProfile || opts.schoolProfile || {};
        const recKop = built.envelope?.documentSnapshot?.letterData?.kopImage || recSchool.kopImage || '';
        const recPages = Array.isArray(built.envelope?.smartPagesSnapshot?.pages) ? built.envelope.smartPagesSnapshot.pages : [];
        const recRecipientName = built.envelope?.recipientName
          || (session.template.recipientField ? resolveRowValue(units[idx]?.primaryRow, session.template.recipientField) : units[idx]?.key)
          || `Penerima ${idx + 1}`;
        recPages.forEach((p, pIdx) => {
          combinedPages.push({
            id: `mm-out-${idx + 1}-${pIdx + 1}`,
            html: String(p?.html || '<p><br></p>'),
            showKop: pIdx === 0 && pageSetup.showKop !== false,
            kopImage: pIdx === 0 ? recKop : '',
            targetUnitId: built.targetUnitId || recSchool.unitId || 'smk',
            recipientIndex: idx,
            recipientName: String(recRecipientName || `Penerima ${idx + 1}`).trim(),
            nomorSurat: built.nomorSurat || ''
          });
        });
        if (idx % 25 === 24) {
          progress.update(10 + Math.round(((idx + 1) / units.length) * 40), `Menggabungkan surat ${idx + 1}/${units.length}...`, 0);
          await new Promise(r => setTimeout(r, 0));
        }
      }

      progress.update(55, 'Meringkas aset & memeriksa sinkronisasi publik...', 1);
      const compacted = compactCombinedMailMergeMedia(combinedPages);
      const startSeq = Math.max(1, Number(session.startSequence) || 1);
      const endSeq = startSeq + units.length - 1;
      const firstNomor = firstBuilt?.nomorSurat || '-';
      const nomorLabel = units.length > 1
        ? `${firstNomor} s.d. #${String(endSeq).padStart(3, '0')} (${units.length} Surat)`
        : firstNomor;
      const sampleNames = units
        .slice(0, 3)
        .map((u, i) => (session.template.recipientField ? resolveRowValue(u.primaryRow, session.template.recipientField) : u.key) || `Penerima ${i + 1}`)
        .filter(Boolean)
        .join(', ');
      const recipientLabel = units.length === 1
        ? (firstBuilt?.envelope?.recipientName || sampleNames || '-')
        : `Gabungan ${units.length} Penerima (${sampleNames}${units.length > 3 ? ', dst.' : ''})`;

      const firstSchool = firstBuilt?.envelope?.documentSnapshot?.letterData?.schoolProfile || store.getSchoolProfile() || {};
      const primaryUnitId = session.template.unitMode === 'smp'
        ? 'smp'
        : (session.template.unitMode === 'smk' ? 'smk' : (firstBuilt?.targetUnitId || store.getActiveUnitId?.() || 'smk'));
      const baseTitle = (firstBuilt?.envelope?.title || session.template.letterTitle || 'SURAT MAIL MERGE').trim();
      const firstBuiltPerihal = firstBuilt?.envelope?.documentSnapshot?.letterData?.formData?.perihal || firstBuilt?.envelope?.perihal || '';
      const cleanPerihal = cleanMailMergePerihal(session.template.halTemplate, baseTitle, units.length, firstBuiltPerihal);
      const isSahCombined = Boolean(isAuthorized && (sigCfg.rightQrMode === 'qr' || sigCfg.rightQrMode === 'digital'));

      let allChildrenPublicSynced = true;
      if (isAuthorized && sigCfg.rightQrMode === 'qr') {
        const unsyncedEntries = resolvedVerEntries.filter(v => v && !v.registered && v.payload);
        if (unsyncedEntries.length > 0) {
          progress.update(62, `Menyinkronkan ${unsyncedEntries.length} barcode QR siswa ke server publik...`, 1);
          const batchRes = await registerBatchVerificationsInCloud(unsyncedEntries.map(v => v.payload), {
            chunkSize: 35,
            onProgress: ({ processed, total }) => {
              const p = 62 + Math.round((processed / Math.max(1, total)) * 16);
              progress.update(p, `Sinkron QR publik ${processed}/${total} siswa...`, 1);
            }
          });
          if (batchRes.ok && batchRes.registeredCount > 0) {
            unsyncedEntries.slice(0, batchRes.registeredCount).forEach((v) => { v.registered = true; });
          }
          allChildrenPublicSynced = Boolean(batchRes.ok && batchRes.registeredCount === unsyncedEntries.length);
        }
      }

      const mailMergeVerifications = isAuthorized && sigCfg.rightQrMode === 'qr'
        ? buildMailMergeVerificationSummaryList(resolvedVerEntries, primaryUnitId)
        : [];

      const typeCode = (session.template.kodeJenisSurat || 'PBR').toUpperCase();
      const yearNow = new Date().getFullYear();
      let batchVerificationPayload = null;
      let batchSyncOk = false;
      if (isSahCombined) {
        const batchVerId = buildVerificationId(typeCode, yearNow);
        batchVerificationPayload = buildVerificationPayload({
          entry: {
            typeCode,
            sequenceNumber: startSeq,
            year: yearNow,
            nomorSurat: nomorLabel,
            title: units.length > 1 ? `${baseTitle} (Gabungan ${units.length} Surat)` : baseTitle,
            perihal: cleanPerihal,
            recipientName: recipientLabel,
            tanggalSurat: opts.letterDateText,
            summary: `Arsip gabungan Mail Merge ${units.length} penerima (${Array.from(unitSet).map(u => u.toUpperCase()).join('/') || primaryUnitId.toUpperCase()}), nomor ${firstNomor} s.d. ${lastBuilt?.nomorSurat || firstNomor}.`,
            verificationId: batchVerId
          },
          school: firstSchool,
          signerRole: session.template.signerRole || 'kepala_sekolah',
          verificationId: batchVerId
        });
      }

      const authUser = store.getState().authUser;
      const canAccessPrimaryUnit = authUser?.unitId === 'all'
        || authUser?.role === 'admin'
        || authUser?.unitId === primaryUnitId;
      const cloudRequestUnitId = canAccessPrimaryUnit ? primaryUnitId : (store.getActiveUnitId?.() || 'smk');
      const hasAuthToken = Boolean(getStoredAuthToken());

      if (isSahCombined && batchVerificationPayload && !hasAuthToken) {
        const pubRes = await registerVerificationInCloud(batchVerificationPayload);
        batchSyncOk = Boolean(pubRes.ok);
      }

      const entryPayload = {
        sequenceNumber: startSeq,
        typeCode,
        nomorSurat: nomorLabel,
        title: units.length > 1 ? `${baseTitle} (Gabungan ${units.length} Surat)` : baseTitle,
        recipientName: recipientLabel,
        perihal: cleanPerihal,
        tanggalSurat: opts.letterDateText,
        summary: `Gabungan Mail Merge ${units.length} surat (${Array.from(unitSet).map(u => u.toUpperCase()).join('/') || primaryUnitId.toUpperCase()}): ${firstNomor} s.d. ${lastBuilt?.nomorSurat || firstNomor}.`,
        signerRole: session.template.signerRole || 'kepala_sekolah',
        signerTitle: session.template.signerRole === 'tata_usaha' ? (firstSchool.tuTitle || 'Kepala Tata Usaha') : (firstSchool.principalTitle || 'Kepala Sekolah'),
        signerName: session.template.signerRole === 'tata_usaha' ? (firstSchool.tuName || '-') : (firstSchool.principalName || 'Kepala Sekolah'),
        signerNip: session.template.signerRole === 'tata_usaha' ? (firstSchool.tuNip || '-') : (firstSchool.principalNip || '-'),
        signerRank: session.template.signerRole === 'tata_usaha' ? (firstSchool.tuRank || '') : (firstSchool.principalRank || ''),
        isVerifiedSah: isSahCombined,
        verificationStatus: isSahCombined ? 'sah' : 'unverified',
        verificationMode: isSahCombined ? sigCfg.rightQrMode : '',
        ...(batchVerificationPayload ? {
          verificationId: batchVerificationPayload.verificationId,
          verificationUrl: batchVerificationPayload.verificationUrl,
          manageToken: batchVerificationPayload.manageToken,
          verificationStatement: batchVerificationPayload.verificationStatement,
          verificationDetails: batchVerificationPayload.details
        } : {}),
        mailMergeVerifications,
        cloudSynced: false,
        pendingCloudSync: false,
        cloudSyncError: '',
        authorizedAt: isSahCombined ? new Date().toISOString() : null,
        sourceMode: 'mail_merge_combined',
        isCombinedMailMerge: true,
        showKopEachPage: true,
        mergeCount: units.length,
        unitId: primaryUnitId,
        document: {
          profile: pageSetup.paperSize === 'f4' ? 'suratDinasF4' : 'suratDinas',
          paperSize: pageSetup.paperSize,
          orientation: pageSetup.orientation,
          customMargins: pageSetup.margins,
          fontFamily: pageSetup.fontFamily,
          fontSize: pageSetup.fontSize,
          lineSpacing: pageSetup.lineSpacing,
          pageSetup,
          targetUnitId: primaryUnitId,
          letterData: {
            schoolProfile: firstSchool,
            kopImage: firstSchool?.kopImage || '',
            options: pageSetup,
            formData: {
              nomorSurat: nomorLabel,
              tanggalSurat: opts.letterDateText,
              perihal: cleanPerihal,
              recipientName: recipientLabel
            }
          },
          blocks: []
        },
        smartPagesSnapshot: {
          pages: compacted.pages,
          sharedMedia: compacted.sharedMedia,
          letterOptions: {
            ...pageSetup,
            showKop: pageSetup.showKop !== false
          }
        },
        skipAutoAdvanceNumber: true
      };

      progress.update(82, 'Menyimpan arsip gabungan ke Surat Keluar...', 2);
      const memorySnapshot = entryPayload.smartPagesSnapshot;
      let savedCloud = false;
      let cloudErrMsg = '';
      if (hasAuthToken) {
        const cloudRes = await recordOutgoingCloud({
          authorizeSah: false,
          signerRole: entryPayload.signerRole,
          verificationPayload: batchVerificationPayload,
          entry: {
            ...entryPayload,
            documentSnapshot: entryPayload.document
          }
        }, cloudRequestUnitId);
        if (cloudRes.ok && cloudRes.item) {
          const finalCloudItem = {
            ...cloudRes.item,
            ...(cloudRes.item.hasExternalSnapshot && !cloudRes.item.smartPagesSnapshot?.pages?.length && memorySnapshot
              ? { smartPagesSnapshot: memorySnapshot }
              : {}),
            cloudSynced: isSahCombined
              ? Boolean(allChildrenPublicSynced && (cloudRes.item.cloudSynced || cloudRes.verification))
              : true,
            pendingCloudSync: false,
            cloudSyncError: ''
          };
          store.upsertOutgoingLetterFromCloud(finalCloudItem);
          if (cloudRes.syncRev) setLastKnownSyncRev(cloudRes.syncRev);
          savedCloud = true;
        } else {
          cloudErrMsg = cloudRes.error || 'Gagal tersambung ke server workspace.';
        }
      }
      if (!savedCloud) {
        store.addOutgoingLetter({
          ...entryPayload,
          cloudSynced: hasAuthToken ? false : Boolean(isSahCombined && batchSyncOk && allChildrenPublicSynced),
          pendingCloudSync: hasAuthToken,
          cloudSyncError: cloudErrMsg
        });
      }

      if (hasAuthToken && !savedCloud) {
        await progress.fail(`Gagal menyimpan ke server cloud (${cloudErrMsg}). Arsip disimpan sementara secara LOKAL.`);
        showToast(`Arsip disimpan lokal — gagal sinkron cloud: ${cloudErrMsg}`, 'error');
      } else {
        await progress.complete(hasAuthToken ? `${units.length} surat tersimpan di Server Cloud.` : `${units.length} surat tersimpan secara lokal.`);
        showToast(`${units.length} surat Mail Merge berhasil disimpan ke Surat Keluar.`, 'success');
      }
    } catch (err) {
      await progress.fail(`Gagal menyimpan ke Surat Keluar: ${err.message || 'kesalahan tidak diketahui'}`);
      showToast(`Gagal menyimpan ke Surat Keluar: ${err.message}`, 'error');
    }
  };

  const runOpenInWordPro = () => {
    if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
    const sheet = getActiveSheet(session);
    const units = buildRecipientUnits(getAliasedRecords(session, sheet), session.template);
    if (units.length === 0) {
      showToast('Tidak ada surat yang bisa dibuka.', 'warning');
      return;
    }
    const idx = Math.min(session.previewIndex, units.length - 1);
    const isAuthorized = isCurrentBatchAuthorized(session, units);
    const opts = buildMergeOptions(session, { isAuthorized });
    const verificationEntries = getAuthorizedEntriesForUnits(session, units);
    const built = buildRecipientPreviewEnvelope(session, units[idx], idx, {
      ...opts,
      isAuthorized,
      verificationEntry: isAuthorized ? (verificationEntries[idx] || null) : null
    });
    const cleanExportTpl = {
      ...session.template,
      ...(Array.isArray(session.template?.masterPages)
        ? {
            masterPages: session.template.masterPages.map(p => ({
              ...p,
              html: stripEditorPlaceholderSpans(p?.html || '<p><br></p>')
            }))
          }
        : {})
    };
    const docModel = built.docModel || buildRecipientDocModel(cleanExportTpl, units[idx], idx, {
      ...opts,
      verificationEntry: isAuthorized ? (verificationEntries[idx] || null) : null
    });
    const pages = built.envelope?.smartPagesSnapshot?.pages || [];
    const school = built.envelope?.documentSnapshot?.letterData?.schoolProfile || store.getSchoolProfile();

    store.updateLetterOptions?.(built.pageSetup);
    store.setState({
      activeUploadedDocx: null,
      activeSmartVaultId: null,
      document: docModel,
      smartDocument: {
        pages,
        targetUnitId: built.targetUnitId || school.unitId || 'smk',
        schoolProfile: school,
        meta: {
          title: docModel.meta?.title || 'Surat Mail Merge',
          nomorSurat: built.nomorSurat
        }
      }
    }, true);
    showToast(`Surat "${built.envelope?.recipientName || ''}" dibuka di Word Pro.`, 'success');
    if (typeof onNavigateTab === 'function') {
      onNavigateTab('smart-canvas');
    } else {
      document.querySelector('.nav-tab[data-tab="smart-canvas"]')?.click();
    }
  };

  /* ========================================================================
     ENTERPRISE MODALS: Save Template, Open Template, Full Data Grid, Paste, SIMDIK, Batch Output Config
     ======================================================================== */
  const openSaveTemplateModal = () => {
    if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
    materializeStructuredPresetToCanvas(session);
    document.getElementById('mm-save-tpl-modal')?.remove();

    const defaultTitle = session.template.letterTitle || session.template.sourceLabel || 'Template Mail Merge';
    const overlay = document.createElement('div');
    overlay.id = 'mm-save-tpl-modal';
    overlay.className = 'mm-modal-overlay';
    overlay.innerHTML = `
      <div class="mm-modal-card" style="max-width:480px;">
        <div class="mm-modal-head">
          <h3 class="mm-modal-title">${uiIcon('save', 16)} <span>Simpan Template ke Gudang Surat</span></h3>
          <button type="button" class="mm-btn mm-btn-icon" id="mm-st-close" aria-label="Tutup">${uiIcon('x', 14)}</button>
        </div>
        <div class="mm-modal-body">
          <div>
            <label class="mm-field-label">Nama Template</label>
            <input type="text" id="mm-st-title" class="mm-input" value="${esc(defaultTitle)}" placeholder="Contoh: Template Tagihan SPP SMK" />
          </div>
          <div class="mm-grid-2">
            <div>
              <label class="mm-field-label">Kategori Gudang</label>
              <input type="text" id="mm-st-cat" class="mm-input" value="Template Mail Merge" />
            </div>
            <div>
              <label class="mm-field-label">Unit Sekolah</label>
              <select id="mm-st-unit" class="mm-select">
                <option value="smk" ${(session.template.unitMode === 'smk' || store.getActiveUnitId?.() === 'smk') ? 'selected' : ''}>SMK IT Al-Hawari</option>
                <option value="smp" ${session.template.unitMode === 'smp' ? 'selected' : ''}>SMP IT Al-Hawari</option>
              </select>
            </div>
          </div>
          <label style="display:flex;align-items:center;gap:7px;font-size:12px;color:#334155;cursor:pointer;">
            <input type="checkbox" id="mm-st-master" checked />
            <span>Tandai sebagai Master Template untuk digunakan ulang</span>
          </label>
        </div>
        <div class="mm-modal-foot">
          <button type="button" class="mm-btn" id="mm-st-cancel">Batal</button>
          <button type="button" class="mm-btn mm-btn-primary" id="mm-st-submit">${uiIcon('save', 14)} <span>Simpan Template</span></button>
        </div>
      </div>
    `;
    document.body.appendChild(overlay);
    const close = () => overlay.remove();
    overlay.addEventListener('click', e => { if (e.target === overlay) close(); });
    overlay.querySelector('#mm-st-close').onclick = close;
    overlay.querySelector('#mm-st-cancel').onclick = close;
    overlay.querySelector('#mm-st-submit').onclick = () => {
      const title = overlay.querySelector('#mm-st-title').value.trim() || defaultTitle;
      const category = overlay.querySelector('#mm-st-cat').value.trim() || 'Template Mail Merge';
      const unitId = overlay.querySelector('#mm-st-unit').value || store.getActiveUnitId?.() || 'smk';
      const isMaster = overlay.querySelector('#mm-st-master').checked;
      const pageSetup = normalizeTemplatePageSetup(session.template.pageSetup, store.getLetterOptions?.() || {});
      const cleanPages = (session.template.masterPages || []).map((p, i) => ({
        id: p.id || `mm-tpl-p-${i + 1}`,
        html: stripEditorPlaceholderSpans(p.html || '<p><br></p>')
      }));
      const st = store.getState();
      const school = resolveSchoolProfileForUnit(unitId, st.schoolProfile || {}, st.kopGallery || []);
      const docModel = buildDocModelFromSmartPagesData({
        pages: cleanPages,
        schoolProfile: school,
        letterOptions: pageSetup,
        meta: { title }
      });

      store.addLetterVaultEntry({
        title,
        category,
        perihal: session.template.halTemplate || title,
        summary: `Template Mail Merge (${cleanPages.length} halaman, ${(pageSetup.paperSize || 'a4').toUpperCase()})`,
        source: 'mail-merge',
        unitId,
        isMasterTemplate: isMaster,
        isLockedTemplate: isMaster,
        preferSmartCanvas: true,
        smartPagesSnapshot: {
          pages: cleanPages,
          letterOptions: { ...pageSetup, showKop: pageSetup.showKop !== false }
        },
        document: docModel
      });

      session.template.letterTitle = title;
      session.template.sourceLabel = title;
      syncHeaderTitle('Template tersimpan di Gudang', 'saved');
      showToast(`Template "${title}" berhasil disimpan ke Gudang Surat.`, 'success');
      close();
      renderFull();
    };
  };

  const openTemplatePickerModal = () => {
    if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
    document.getElementById('mm-vault-picker-modal')?.remove();
    const vault = store.getLetterVault?.() || [];
    const overlay = document.createElement('div');
    overlay.id = 'mm-vault-picker-modal';
    overlay.className = 'mm-modal-overlay';

    let searchQ = '';
    const drawList = () => {
      const q = searchQ.trim();
      const filtered = !q
        ? vault
        : smartSearchAndRank(vault, q, item => [
            { value: item.title || '', weight: 4.5, isPrimary: true },
            { value: item.perihal || '', weight: 2.8, isPrimary: true },
            { value: item.category || '', weight: 2.0 },
            { value: item.targetPerson || '', weight: 1.8 }
          ]).map(x => x.item);
      const listEl = overlay.querySelector('#mm-vp-list');
      if (!listEl) return;
      if (filtered.length === 0) {
        listEl.innerHTML = '<div style="text-align:center;padding:24px;color:#64748B;font-size:12.5px;">Tidak ada template di Gudang Surat yang cocok.</div>';
        return;
      }
      listEl.innerHTML = filtered.map(item => {
        const isSmart = Boolean(item.smartPagesSnapshot?.pages?.length);
        const paperLabel = String(
          item.smartPagesSnapshot?.letterOptions?.paperSize
          || item.document?.paperSize
          || item.document?.pageSetup?.paperSize
          || 'A4'
        ).toUpperCase();
        return `
          <div style="display:flex;align-items:center;justify-content:space-between;gap:10px;padding:9px 11px;border:1px solid #DDE2E8;border-radius:5px;background:#FFFFFF;">
            <div style="min-width:0;flex:1;">
              <div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;margin-bottom:3px;">
                <span class="mm-status-pill is-success">${esc(item.category || 'Surat')}</span>
                <span class="mm-status-pill is-blue">${isSmart ? 'Word Pro' : 'Lembar Kerja'} • ${esc(paperLabel)}</span>
              </div>
              <strong style="font-size:12.5px;color:#111827;display:block;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;">${esc(item.title || 'Tanpa Judul')}</strong>
              <small style="color:#64748B;font-size:11px;">${esc(item.perihal || item.summary || '-')}</small>
            </div>
            <button type="button" class="mm-btn mm-btn-sm mm-btn-primary mm-vp-pick" data-id="${esc(item.id)}">Pakai Template</button>
          </div>
        `;
      }).join('');

      listEl.querySelectorAll('.mm-vp-pick').forEach(btn => {
        btn.addEventListener('click', async () => {
          const picked = vault.find(v => v.id === btn.dataset.id);
          if (!picked) return;
          const hydrated = picked.hasExternalDetail
            ? ((await store.hydrateVaultItemDetail(picked.id)) || picked)
            : picked;
          try {
            importDocumentToMailMergeSession({ sourceType: 'vault', vaultLetter: hydrated });
            overlay.remove();
            showToast(`Template "${hydrated.title}" dimuat dari Gudang Surat.`, 'success');
            renderFull();
          } catch (err) {
            showToast(err.message || 'Gagal memuat template Gudang.', 'error');
          }
        });
      });
    };

    overlay.innerHTML = `
      <div class="mm-modal-card" style="max-width:720px;">
        <div class="mm-modal-head">
          <h3 class="mm-modal-title">${uiIcon('folderOpen', 16)} <span>Buka atau Impor Template Surat</span></h3>
          <button type="button" class="mm-btn mm-btn-icon" id="mm-vp-close" aria-label="Tutup">${uiIcon('x', 14)}</button>
        </div>
        <div class="mm-modal-body">
          <div style="display:flex;gap:8px;flex-wrap:wrap;">
            <button type="button" class="mm-btn mm-btn-sm mm-btn-soft-primary" id="mm-vp-imp-wordpro">${uiIcon('doc', 13)} <span>Ambil Dokumen Word Pro Aktif</span></button>
            <button type="button" class="mm-btn mm-btn-sm" id="mm-vp-imp-canvas">${uiIcon('fileEdit', 13)} <span>Ambil Lembar Kerja Aktif</span></button>
          </div>
          <div class="mm-search-wrap">
            ${uiIcon('search', 14)}
            <input type="search" id="mm-vp-search" class="mm-input mm-search-input" placeholder="Cari template di Gudang Surat berdasarkan judul, kategori, atau perihal..." />
          </div>
          <div id="mm-vp-list" style="display:flex;flex-direction:column;gap:7px;max-height:380px;overflow-y:auto;"></div>
        </div>
      </div>
    `;
    document.body.appendChild(overlay);
    overlay.addEventListener('click', e => { if (e.target === overlay) overlay.remove(); });
    overlay.querySelector('#mm-vp-close').onclick = () => overlay.remove();
    overlay.querySelector('#mm-vp-imp-wordpro').onclick = () => {
      try {
        importDocumentToMailMergeSession({ sourceType: 'wordpro' });
        overlay.remove();
        showToast('Dokumen Word Pro aktif berhasil dimuat sebagai template Mail Merge.', 'success');
        renderFull();
      } catch (err) {
        showToast(err.message || 'Buka dokumen di Word Pro terlebih dahulu.', 'warning');
      }
    };
    overlay.querySelector('#mm-vp-imp-canvas').onclick = () => {
      try {
        importDocumentToMailMergeSession({ sourceType: 'canvas' });
        overlay.remove();
        showToast('Dokumen Lembar Kerja aktif berhasil dimuat sebagai template Mail Merge.', 'success');
        renderFull();
      } catch (err) {
        showToast(err.message || 'Isi Lembar Kerja terlebih dahulu.', 'warning');
      }
    };
    overlay.querySelector('#mm-vp-search').addEventListener('input', e => {
      searchQ = e.target.value;
      drawList();
    });
    drawList();
  };

  const openFullDataGridModal = () => {
    document.getElementById('mm-full-grid-modal')?.remove();
    const initialSheet = getActiveSheet(session);
    const allSheets = Array.isArray(session.sheets) && session.sheets.length > 0 ? session.sheets : [initialSheet];
    let previewSheetName = initialSheet.name;
    const overlay = document.createElement('div');
    overlay.id = 'mm-full-grid-modal';
    overlay.className = 'mm-modal-overlay';

    let modalSearch = session.rowSearchQuery || '';
    const getPreviewSheet = () => allSheets.find(s => s.name === previewSheetName) || initialSheet;

    const renderModalBodyAndFooter = () => {
      const sheet = getPreviewSheet();
      const headers = sheet.headers || [];
      const records = Array.isArray(sheet.records) ? sheet.records : [];
      const isDifferentSheet = sheet.name !== session.activeSheetName;

      const titleTextEl = overlay.querySelector('#mm-fg-title-text');
      if (titleTextEl) {
        titleTextEl.textContent = `Pratinjau Data ${allSheets.length > 1 ? `(${allSheets.length} Sheet) ` : ''}— ${session.fileName} › ${sheet.name}`;
      }

      overlay.querySelectorAll('[data-fg-sheet]').forEach(btn => {
        btn.classList.toggle('is-active', btn.dataset.fgSheet === sheet.name);
      });

      const noticeEl = overlay.querySelector('#mm-fg-sheet-notice');
      if (noticeEl) {
        if (isDifferentSheet) {
          noticeEl.classList.remove('hidden');
          noticeEl.innerHTML = `${uiIcon('eye', 13)} <span>Anda sedang mempratinjau sheet <strong>${esc(sheet.name)}</strong> (${records.length} baris, ${headers.length} kolom). Klik <strong>Gunakan Sheet Ini</strong> atau <strong>Pratinjau Surat</strong> untuk menerapkannya ke Mail Merge.</span>`;
        } else {
          noticeEl.classList.add('hidden');
          noticeEl.innerHTML = '';
        }
      }

      const theadTr = overlay.querySelector('#mm-fg-thead-row');
      if (theadTr) {
        theadTr.innerHTML = `
          <th style="width:34px;text-align:center;">✓</th>
          <th style="width:44px;">No</th>
          ${headers.map(h => `<th>${esc(h)}</th>`).join('')}
        `;
      }

      const q = modalSearch.trim();
      const rows = !q
        ? records
        : smartSearchAndRank(records, q, r =>
            headers.map((h, idx) => ({ value: String(r?.[h] ?? ''), weight: idx < 3 ? 3.0 : 1.5, isPrimary: idx < 2 }))
          , { enableSevereFallback: false }).map(x => x.item);
      const selectedCount = records.filter(r => r._included !== false).length;
      const countEl = overlay.querySelector('#mm-fg-count');
      if (countEl) countEl.textContent = `Sheet "${sheet.name}": ${selectedCount} dipilih dari ${records.length} baris (${headers.length} kolom)`;

      const tbody = overlay.querySelector('#mm-fg-tbody');
      if (tbody) {
        if (headers.length === 0 || records.length === 0) {
          tbody.innerHTML = `<tr><td colspan="${Math.max(3, headers.length + 2)}" style="text-align:center;color:#64748B;padding:24px;">Sheet "${esc(sheet.name)}" kosong atau belum memiliki tabel data.</td></tr>`;
        } else {
          const maxRender = 400;
          const slice = rows.slice(0, maxRender);
          tbody.innerHTML = (slice.length === 0
            ? `<tr><td colspan="${headers.length + 2}" style="text-align:center;color:#64748B;padding:20px;">Tidak ada baris yang cocok dengan pencarian "${esc(modalSearch)}".</td></tr>`
            : slice.map((r, idx) => `
                <tr class="${r._included === false ? 'is-unchecked' : ''}">
                  <td style="width:34px;text-align:center;">
                    <input type="checkbox" class="mm-fg-chk" data-rowid="${esc(r._rowId)}" ${r._included !== false ? 'checked' : ''} />
                  </td>
                  <td style="width:44px;color:#64748B;">${r._rowNum || (idx + 1)}</td>
                  ${headers.map(h => `<td title="${esc(r[h] ?? '')}">${esc(r[h] ?? '')}</td>`).join('')}
                </tr>
              `).join('')
          ) + (rows.length > maxRender
            ? `<tr><td colspan="${headers.length + 2}" style="text-align:center;color:#64748B;padding:10px;">Menampilkan ${maxRender} baris pertama dari ${rows.length} hasil. Gunakan kotak pencarian untuk mempersempit tampilan.</td></tr>`
            : '');

          tbody.querySelectorAll('.mm-fg-chk').forEach(chk => {
            chk.addEventListener('change', () => {
              const rec = records.find(x => x._rowId === chk.dataset.rowid);
              if (rec) rec._included = chk.checked;
              chk.closest('tr')?.classList.toggle('is-unchecked', !chk.checked);
              const sc = records.filter(x => x._included !== false).length;
              if (countEl) countEl.textContent = `Sheet "${sheet.name}": ${sc} dipilih dari ${records.length} baris (${headers.length} kolom)`;
            });
          });
        }
      }

      const useBtn = overlay.querySelector('#mm-fg-use-sheet');
      const prevLetterBtn = overlay.querySelector('#mm-fg-use-preview-letter');
      const doneBtn = overlay.querySelector('#mm-fg-done');
      if (useBtn) {
        useBtn.classList.toggle('hidden', !isDifferentSheet);
        useBtn.textContent = `Gunakan Sheet "${sheet.name}"`;
      }
      if (prevLetterBtn) {
        prevLetterBtn.classList.toggle('hidden', allSheets.length <= 1 && session.rightViewMode === 'preview');
        prevLetterBtn.innerHTML = `${uiIcon('eye', 14)} <span>${isDifferentSheet ? 'Pratinjau Surat Sheet Ini' : 'Pratinjau Surat'}</span>`;
      }
      if (doneBtn) {
        doneBtn.classList.toggle('mm-btn-primary', !isDifferentSheet);
      }
    };

    const sheetTabsHtml = allSheets.length > 1
      ? `<div class="mm-sheet-tabs-bar" role="tablist" aria-label="Daftar Sheet Excel">
          ${allSheets.map(s => `
            <button type="button" role="tab" class="mm-sheet-tab-btn ${s.name === previewSheetName ? 'is-active' : ''}" data-fg-sheet="${esc(s.name)}" title="Pratinjau isi sheet ${esc(s.name)}">
              ${uiIcon('spreadsheet', 12)}
              <span>${esc(s.name)}</span>
              <span class="mm-sheet-tab-count">${s.records?.length || 0}</span>
            </button>
          `).join('')}
        </div>`
      : '';

    overlay.innerHTML = `
      <div class="mm-modal-card is-wide">
        <div class="mm-modal-head">
          <h3 class="mm-modal-title">${uiIcon('spreadsheet', 16)} <span id="mm-fg-title-text">Data Lengkap — ${esc(session.fileName)} (${esc(initialSheet.name)})</span></h3>
          <button type="button" class="mm-btn mm-btn-icon" id="mm-fg-close" aria-label="Tutup">${uiIcon('x', 14)}</button>
        </div>
        <div class="mm-modal-body">
          ${sheetTabsHtml}
          <div id="mm-fg-sheet-notice" class="mm-sheet-info-banner hidden"></div>
          <div style="display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap;">
            <div class="mm-search-wrap" style="flex:1;min-width:240px;">
              ${uiIcon('search', 14)}
              <input type="search" id="mm-fg-search" class="mm-input mm-search-input" value="${esc(modalSearch)}" placeholder="Cari di seluruh kolom sheet aktif..." />
            </div>
            <div style="display:flex;align-items:center;gap:6px;">
              <button type="button" class="mm-btn mm-btn-sm" id="mm-fg-all">Pilih Semua</button>
              <button type="button" class="mm-btn mm-btn-sm" id="mm-fg-none">Batalkan Semua</button>
            </div>
          </div>
          <div class="mm-full-grid-wrap">
            <table class="mm-full-grid">
              <thead>
                <tr id="mm-fg-thead-row"></tr>
              </thead>
              <tbody id="mm-fg-tbody"></tbody>
            </table>
          </div>
        </div>
        <div class="mm-modal-foot" style="justify-content:space-between;flex-wrap:wrap;gap:8px;">
          <span id="mm-fg-count" style="font-size:12px;font-weight:600;color:#2563EB;"></span>
          <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
            <button type="button" class="mm-btn hidden" id="mm-fg-use-preview-letter">${uiIcon('eye', 14)} <span>Pratinjau Surat Sheet Ini</span></button>
            <button type="button" class="mm-btn mm-btn-primary hidden" id="mm-fg-use-sheet">Gunakan Sheet Ini</button>
            <button type="button" class="mm-btn mm-btn-primary" id="mm-fg-done">Selesai &amp; Terapkan</button>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(overlay);
    const closeAndRefresh = () => {
      overlay.remove();
      renderFull();
    };
    overlay.addEventListener('click', e => { if (e.target === overlay) closeAndRefresh(); });
    overlay.querySelector('#mm-fg-close').onclick = closeAndRefresh;
    overlay.querySelector('#mm-fg-done').onclick = closeAndRefresh;
    overlay.querySelector('#mm-fg-use-sheet').onclick = () => {
      const targetName = getPreviewSheet().name;
      switchActiveSpreadsheetSheet(targetName);
      overlay.remove();
      showToast(`Sheet aktif diubah ke "${targetName}" (${getActiveSheet(session).records.length} baris).`, 'success');
      renderFull();
    };
    overlay.querySelector('#mm-fg-use-preview-letter').onclick = () => {
      const targetName = getPreviewSheet().name;
      if (targetName !== session.activeSheetName) {
        switchActiveSpreadsheetSheet(targetName, { switchToPreview: true });
      } else {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        session.rightViewMode = 'preview';
      }
      overlay.remove();
      showToast(`Menampilkan pratinjau surat untuk sheet "${targetName}".`, 'success');
      renderFull();
    };
    overlay.querySelectorAll('[data-fg-sheet]').forEach(tabBtn => {
      tabBtn.onclick = () => {
        previewSheetName = tabBtn.dataset.fgSheet || previewSheetName;
        modalSearch = '';
        const sInp = overlay.querySelector('#mm-fg-search');
        if (sInp) sInp.value = '';
        renderModalBodyAndFooter();
      };
    });
    overlay.querySelector('#mm-fg-search').addEventListener('input', e => {
      modalSearch = e.target.value;
      renderModalBodyAndFooter();
    });
    overlay.querySelector('#mm-fg-all').onclick = () => {
      getPreviewSheet().records.forEach(r => { r._included = true; });
      renderModalBodyAndFooter();
    };
    overlay.querySelector('#mm-fg-none').onclick = () => {
      getPreviewSheet().records.forEach(r => { r._included = false; });
      renderModalBodyAndFooter();
    };
    renderModalBodyAndFooter();
  };

  const openPasteDataModal = () => {
    document.getElementById('mm-paste-modal')?.remove();
    const overlay = document.createElement('div');
    overlay.id = 'mm-paste-modal';
    overlay.className = 'mm-modal-overlay';
    overlay.innerHTML = `
      <div class="mm-modal-card" style="max-width:600px;">
        <div class="mm-modal-head">
          <h3 class="mm-modal-title">${uiIcon('clipboardPaste', 16)} <span>Tempel Data Tabel dari Excel / Google Sheets</span></h3>
          <button type="button" class="mm-btn mm-btn-icon" id="mm-pm-close" aria-label="Tutup">${uiIcon('x', 14)}</button>
        </div>
        <div class="mm-modal-body">
          <p class="mm-sec-hint">Salin baris beserta header kolom dari Microsoft Excel atau Google Sheets, lalu tempel di area bawah ini (pemisah tab atau koma/titik koma otomatis terbaca).</p>
          <textarea id="mm-pm-text" class="mm-textarea" rows="10" placeholder="Nama_Siswa&#9;NIS&#9;Kelas&#9;SPP&#9;Total&#10;Ahmad Fauzi&#9;2025001&#9;X ATPH&#9;250000&#9;250000"></textarea>
        </div>
        <div class="mm-modal-foot">
          <button type="button" class="mm-btn" id="mm-pm-cancel">Batal</button>
          <button type="button" class="mm-btn mm-btn-primary" id="mm-pm-apply">${uiIcon('check', 14)} <span>Muat Data</span></button>
        </div>
      </div>
    `;
    document.body.appendChild(overlay);
    const close = () => overlay.remove();
    overlay.addEventListener('click', e => { if (e.target === overlay) close(); });
    overlay.querySelector('#mm-pm-close').onclick = close;
    overlay.querySelector('#mm-pm-cancel').onclick = close;
    overlay.querySelector('#mm-pm-apply').onclick = async () => {
      const text = overlay.querySelector('#mm-pm-text').value || '';
      if (!text.trim()) {
        showToast('Tempel data tabel terlebih dahulu.', 'warning');
        return;
      }
      try {
        const { parsed } = await runParseSpreadsheetInWorker({ text, fileName: 'Tempelan_Excel.tsv' });
        applyNewSpreadsheet(parsed, { autoAnalyze: true });
        showToast(`${getActiveSheet(session).records.length} baris berhasil dimuat.`, 'success');
        close();
        renderFull();
      } catch (err) {
        showToast(err.message || 'Format data tempel tidak valid.', 'error');
      }
    };
  };

  const openSimdikSyncModal = () => {
    document.getElementById('mm-simdik-modal')?.remove();
    const activeRombels = Array.isArray(session.simdikRombels)
      ? session.simdikRombels.filter(r => r.isActiveSemester)
      : [];
    const overlay = document.createElement('div');
    overlay.id = 'mm-simdik-modal';
    overlay.className = 'mm-modal-overlay';
    overlay.innerHTML = `
      <div class="mm-modal-card" style="max-width:520px;">
        <div class="mm-modal-head">
          <h3 class="mm-modal-title">${uiIcon('school', 16)} <span>Integrasi Data Siswa SIMDIK Sekolah</span></h3>
          <button type="button" class="mm-btn mm-btn-icon" id="mm-sd-close" aria-label="Tutup">${uiIcon('x', 14)}</button>
        </div>
        <div class="mm-modal-body">
          <p class="mm-sec-hint">Tarik daftar siswa aktif langsung dari database SIMDIK (SMK, SMP, atau per Rombel), atau lengkapi tabel Excel Anda dengan NIS, Wali Kelas, Orang Tua, dan Alamat dari SIMDIK.</p>
          <div>
            <label class="mm-field-label">Target Data Siswa SIMDIK</label>
            <select id="mm-simdik-filter" class="mm-select">
              <option value="LEVEL:SMK" ${session.simdikFilter === 'LEVEL:SMK' ? 'selected' : ''}>Semua Siswa Aktif SMK</option>
              <option value="LEVEL:SMP" ${session.simdikFilter === 'LEVEL:SMP' ? 'selected' : ''}>Semua Siswa Aktif SMP</option>
              <option value="LEVEL:ALL" ${session.simdikFilter === 'LEVEL:ALL' ? 'selected' : ''}>Semua Siswa Aktif (SMP &amp; SMK)</option>
              ${activeRombels.length > 0 ? `
                <optgroup label="Per Rombel / Kelas Aktif">
                  ${activeRombels.map(r => {
                    const val = `ROMBEL:${r.id}`;
                    return `<option value="${esc(val)}" ${session.simdikFilter === val ? 'selected' : ''}>[${esc(r.schoolLevel)}] ${esc(r.className)} (${r.studentCount} siswa)</option>`;
                  }).join('')}
                </optgroup>
              ` : ''}
            </select>
          </div>
        </div>
        <div class="mm-modal-foot" style="justify-content:space-between;">
          <button type="button" class="mm-btn" id="mm-sd-enrich">${uiIcon('plug', 14)} <span>Lengkapi Excel Aktif</span></button>
          <div style="display:flex;gap:8px;">
            <button type="button" class="mm-btn" id="mm-sd-cancel">Batal</button>
            <button type="button" class="mm-btn mm-btn-primary" id="mm-sd-pull">${uiIcon('download', 14)} <span>Tarik Siswa SIMDIK</span></button>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(overlay);
    const close = () => overlay.remove();
    overlay.addEventListener('click', e => { if (e.target === overlay) close(); });
    overlay.querySelector('#mm-sd-close').onclick = close;
    overlay.querySelector('#mm-sd-cancel').onclick = close;

    const mapStudentToRowObj = (stu, idx) => ({
      _rowId: `simdik_${stu.id || idx + 1}`,
      _rowNum: idx + 1,
      _included: true,
      NO: String(idx + 1),
      NIS: stu.nis || '',
      NISN: stu.nisn || '',
      NAMA_SISWA: stu.name || '',
      KELAS_JURUSAN: stu.kelasJurusan || stu.className || '',
      KELAS: stu.className || '',
      JURUSAN: stu.majorName || stu.majorCode || '',
      JENJANG: stu.schoolLevel || '',
      JENIS_KELAMIN: stu.gender || '',
      TTL: stu.ttl || '',
      ALAMAT: stu.address || '',
      NAMA_ORTU: stu.parentName || '',
      NO_HP_ORTU: stu.parentPhone || '',
      WALI_KELAS: stu.homeroomTeacher || '',
      TAHUN_AJARAN: stu.academicYear || ''
    });

    overlay.querySelector('#mm-sd-pull').onclick = async () => {
      if (!getStoredAuthToken()) {
        showToast('Silakan login ke ruang kerja untuk menarik data live dari SIMDIK.', 'warning');
        return;
      }
      const filterVal = overlay.querySelector('#mm-simdik-filter').value || 'LEVEL:SMK';
      session.simdikFilter = filterVal;
      const btn = overlay.querySelector('#mm-sd-pull');
      btn.disabled = true;
      btn.innerHTML = `${uiIcon('loader', 14, 'spin-icon')} <span>Menarik data...</span>`;
      try {
        const query = { activeOnly: 'true', allPages: 'true' };
        let selectedRombel = null;
        if (filterVal.startsWith('ROMBEL:')) {
          const rId = filterVal.slice('ROMBEL:'.length);
          query.rombelId = rId;
          query.allPages = 'false';
          query.limit = 200;
          selectedRombel = (session.simdikRombels || []).find(r => r.id === rId) || null;
        } else if (filterVal === 'LEVEL:SMP') {
          query.schoolLevel = 'SMP';
        } else if (filterVal === 'LEVEL:SMK') {
          query.schoolLevel = 'SMK';
        }
        const res = await fetchSimdikStudentsCloud(query);
        if (!res.ok || !Array.isArray(res.students) || res.students.length === 0) {
          showToast(res.error || 'Tidak ada data siswa aktif pada filter yang dipilih.', 'warning');
          btn.disabled = false;
          btn.innerHTML = `${uiIcon('download', 14)} <span>Tarik Siswa SIMDIK</span>`;
          return;
        }
        const headers = [
          'NO', 'NIS', 'NISN', 'NAMA_SISWA', 'KELAS_JURUSAN', 'KELAS', 'JURUSAN',
          'JENJANG', 'JENIS_KELAMIN', 'TTL', 'ALAMAT', 'NAMA_ORTU', 'NO_HP_ORTU',
          'WALI_KELAS', 'TAHUN_AJARAN'
        ];
        const sheetsToLoad = [];
        if (filterVal === 'LEVEL:ALL') {
          const allRecs = res.students.map((s, i) => mapStudentToRowObj(s, i));
          const smkRecs = res.students.filter(s => s.schoolLevel === 'SMK').map((s, i) => mapStudentToRowObj(s, i));
          const smpRecs = res.students.filter(s => s.schoolLevel === 'SMP').map((s, i) => mapStudentToRowObj(s, i));
          sheetsToLoad.push({ name: 'SEMUA_SISWA_AKTIF', headers, records: allRecs });
          if (smkRecs.length > 0) sheetsToLoad.push({ name: 'SISWA_SMK', headers, records: smkRecs });
          if (smpRecs.length > 0) sheetsToLoad.push({ name: 'SISWA_SMP', headers, records: smpRecs });
          session.template.unitMode = 'auto';
        } else {
          const sheetName = selectedRombel
            ? `ROMBEL_${selectedRombel.className.replace(/[^A-Za-z0-9]+/g, '_')}`
            : (filterVal === 'LEVEL:SMP' ? 'SISWA_SMP_AKTIF' : 'SISWA_SMK_AKTIF');
          sheetsToLoad.push({ name: sheetName, headers, records: res.students.map((s, i) => mapStudentToRowObj(s, i)) });
          session.template.unitMode = (filterVal === 'LEVEL:SMP' || selectedRombel?.schoolLevel === 'SMP') ? 'smp' : 'smk';
        }
        const labelSource = selectedRombel ? `SIMDIK_${selectedRombel.className}.xlsx` : `SIMDIK_${filterVal.replace(':', '_')}.xlsx`;
        applyNewSpreadsheet({
          sourceType: 'simdik',
          fileName: labelSource,
          activeSheetName: sheetsToLoad[0].name,
          sheets: sheetsToLoad
        }, { autoAnalyze: false });
        session.aiAnalysisNote = `${res.students.length} siswa aktif ditarik live dari SIMDIK Core.`;
        showToast(`${res.students.length} siswa aktif berhasil ditarik dari SIMDIK.`, 'success');
        close();
        renderFull();
      } catch (err) {
        showToast(err.message || 'Gagal menghubungi server SIMDIK.', 'error');
        btn.disabled = false;
        btn.innerHTML = `${uiIcon('download', 14)} <span>Tarik Siswa SIMDIK</span>`;
      }
    };

    overlay.querySelector('#mm-sd-enrich').onclick = async () => {
      if (!getStoredAuthToken()) {
        showToast('Silakan login ke ruang kerja terlebih dahulu.', 'warning');
        return;
      }
      const activeSheet = getActiveSheet(session);
      if (!activeSheet.records.length) {
        showToast('Tabel masih kosong. Unggah Excel terlebih dahulu.', 'warning');
        return;
      }
      const btn = overlay.querySelector('#mm-sd-enrich');
      btn.disabled = true;
      btn.innerHTML = `${uiIcon('loader', 14, 'spin-icon')} <span>Mencocokkan...</span>`;
      try {
        const res = await fetchSimdikStudentsCloud({ activeOnly: 'false', allPages: 'true' });
        if (!res.ok || !Array.isArray(res.students)) {
          showToast(res.error || 'Gagal memuat referensi siswa SIMDIK.', 'error');
          btn.disabled = false;
          btn.innerHTML = `${uiIcon('plug', 14)} <span>Lengkapi Excel Aktif</span>`;
          return;
        }
        const byNis = new Map();
        const byName = new Map();
        const normName = (v) => String(v || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
        for (const s of res.students) {
          if (s.nis) byNis.set(String(s.nis).trim(), s);
          const nKey = normName(s.name);
          if (nKey && (!byName.has(nKey) || s.isActive)) byName.set(nKey, s);
        }
        const extraCols = ['NIS', 'NISN', 'JENJANG', 'WALI_KELAS', 'NAMA_ORTU', 'NO_HP_ORTU', 'ALAMAT'];
        const existingUpper = new Set(activeSheet.headers.map(h => h.toUpperCase()));
        for (const col of extraCols) {
          if (!existingUpper.has(col)) activeSheet.headers.push(col);
        }
        let matchedCount = 0;
        activeSheet.records = activeSheet.records.map((rec) => {
          const nisCandidate = String(rec.NIS || rec.nis || rec.USERNAME || '').trim();
          const nameKey = Object.keys(rec).find(k => /nama/i.test(k) && !/ortu|ayah|ibu|wali/i.test(k));
          const nameCandidate = nameKey ? normName(rec[nameKey]) : '';
          const match = (nisCandidate && byNis.get(nisCandidate)) || (nameCandidate && byName.get(nameCandidate)) || null;
          if (!match) return rec;
          matchedCount += 1;
          return {
            ...rec,
            NIS: rec.NIS || match.nis || '',
            NISN: rec.NISN || match.nisn || '',
            JENJANG: rec.JENJANG || match.schoolLevel || '',
            WALI_KELAS: rec.WALI_KELAS || match.homeroomTeacher || '',
            NAMA_ORTU: rec.NAMA_ORTU || match.parentName || '',
            NO_HP_ORTU: rec.NO_HP_ORTU || match.parentPhone || '',
            ALAMAT: rec.ALAMAT || match.address || ''
          };
        });
        session.authorizedBatchKey = '';
        session.fieldMappings = syncFieldMappings(session.fieldMappings, session.template, activeSheet.headers);
        showToast(`${matchedCount} siswa berhasil dilengkapi biodatanya dari SIMDIK.`, 'success');
        close();
        renderFull();
      } catch (err) {
        showToast(err.message || 'Gagal melengkapi data dari SIMDIK.', 'error');
        btn.disabled = false;
        btn.innerHTML = `${uiIcon('plug', 14)} <span>Lengkapi Excel Aktif</span>`;
      }
    };
  };

  const openOutputConfigModal = () => {
    if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
    document.getElementById('mm-output-config-modal')?.remove();
    const sheet = getActiveSheet(session);
    const units = buildRecipientUnits(getAliasedRecords(session, sheet), session.template);
    const isAuthorized = isCurrentBatchAuthorized(session, units);
    const sigCfg = normalizeSignatureConfig(session.template.signatureConfig);
    const firstRow = units[0]?.primaryRow || {};
    const sampleUnitId = session.template.unitMode === 'smp'
      ? 'smp'
      : (session.template.unitMode === 'smk'
        ? 'smk'
        : (units[0] ? resolveUnitForRecipient(units[0], session.template, store.getActiveUnitId?.() || 'smk') : (store.getActiveUnitId?.() || 'smk')));
    const sampleSchool = resolveSchoolProfileForUnit(sampleUnitId, store.getState().schoolProfile || {}, store.getState().kopGallery || {});
    const sampleNomor = buildOrderedNomorSurat({
      typeCode: session.template.kodeJenisSurat || 'PBR',
      sequenceNumber: session.startSequence || 1,
      schoolCode: sampleSchool.schoolCode || (sampleUnitId === 'smp' ? 'SMPITA' : 'SMKITA'),
      numberingPattern: sampleSchool.numberingPattern || '',
      numberingPatternCustomized: Boolean(sampleSchool.numberingPatternCustomized)
    });

    let selectedFormat = 'combined-docx';
    const overlay = document.createElement('div');
    overlay.id = 'mm-output-config-modal';
    overlay.className = 'mm-modal-overlay';

    const updateFilenameSample = () => {
      const pat = overlay.querySelector('#mm-oc-pattern')?.value || session.filenamePattern;
      const sampleEl = overlay.querySelector('#mm-oc-sample-name');
      if (sampleEl) {
        const ext = (selectedFormat === 'pdf' || selectedFormat === 'zip-pdf') ? 'pdf' : 'docx';
        sampleEl.textContent = formatDynamicOutputFilename(pat, {
          row: firstRow,
          fallbackRecipient: units[0]?.key || 'Ahmad_Fauzi',
          index: 0,
          ext
        });
      }
    };

    const sigModeText = sigCfg.showRightKepsekSig
      ? (sigCfg.rightQrMode === 'qr'
        ? (isAuthorized ? `SAH (${units.length} QR)` : 'QR Unik (Belum Disahkan)')
        : (sigCfg.rightQrMode === 'digital' ? 'TTD Digital Kepsek' : 'TTD Manual (Pulpen)'))
      : 'Tanpa TTD Kanan';

    overlay.innerHTML = `
      <div class="mm-modal-card" style="max-width:600px;">
        <div class="mm-modal-head">
          <h3 class="mm-modal-title">${uiIcon('play', 16)} <span>Jalankan Mail Merge &amp; Ekspor Massal</span></h3>
          <button type="button" class="mm-btn mm-btn-icon" id="mm-oc-close" aria-label="Tutup">${uiIcon('x', 14)}</button>
        </div>
        <div class="mm-modal-body">
          <div class="mm-out-summary-grid">
            <div class="mm-out-stat">
              <div class="mm-out-stat-k">Penerima Aktif</div>
              <div class="mm-out-stat-v">${units.length} Surat</div>
            </div>
            <div class="mm-out-stat">
              <div class="mm-out-stat-k">Nomor Surat Awal</div>
              <div class="mm-out-stat-v" style="font-family:Consolas,monospace;font-size:11.5px;">${esc(sampleNomor)}</div>
            </div>
            <div class="mm-out-stat">
              <div class="mm-out-stat-k">Status Pengesahan</div>
              <div class="mm-out-stat-v" style="font-size:12px;color:${isAuthorized ? '#15803D' : '#B45309'};">${esc(sigModeText)}</div>
            </div>
          </div>

          ${sigCfg.showRightKepsekSig && sigCfg.rightQrMode === 'qr' && !isAuthorized ? `
            <div class="mm-diag-item is-warn" style="align-items:center;justify-content:space-between;">
              <span>Mode Barcode QR aktif namun batch ini belum disahkan. Sahkan terlebih dahulu agar QR muncul pada dokumen.</span>
              <button type="button" class="mm-btn mm-btn-sm mm-btn-primary" id="mm-oc-sahkan-now">${uiIcon('qrCode', 13)} <span>Sahkan Sekarang</span></button>
            </div>
          ` : ''}

          <div>
            <label class="mm-field-label">Pilih Format Output</label>
            <div class="mm-format-radio-grid">
              <label class="mm-format-opt is-selected" data-fmt="combined-docx">
                <input type="radio" name="mm-oc-fmt" value="combined-docx" checked />
                <div><strong>1 File Word (.docx) Gabungan</strong><small>Seluruh ${units.length} surat dalam 1 berkas Word siap cetak.</small></div>
              </label>
              <label class="mm-format-opt" data-fmt="zip-docx">
                <input type="radio" name="mm-oc-fmt" value="zip-docx" />
                <div><strong>Arsip ZIP (.docx Terpisah)</strong><small>${units.length} berkas Word individual sesuai pola nama file.</small></div>
              </label>
              <label class="mm-format-opt" data-fmt="pdf">
                <input type="radio" name="mm-oc-fmt" value="pdf" />
                <div><strong>1 File PDF Gabungan</strong><small>Seluruh ${units.length} surat dalam 1 berkas PDF Vektor siap cetak.</small></div>
              </label>
              <label class="mm-format-opt" data-fmt="zip-pdf">
                <input type="radio" name="mm-oc-fmt" value="zip-pdf" />
                <div><strong>Arsip ZIP (.pdf Terpisah)</strong><small>${units.length} berkas PDF Vektor individual siap kirim per siswa.</small></div>
              </label>
              <label class="mm-format-opt" data-fmt="print">
                <input type="radio" name="mm-oc-fmt" value="print" />
                <div><strong>Cetak Langsung (1 Hal/Siswa)</strong><small>Buka dialog cetak browser per penerima.</small></div>
              </label>
            </div>
          </div>

          <div>
            <label class="mm-field-label">Pola Nama File Dinamis (untuk ZIP &amp; berkas output)</label>
            <input type="text" id="mm-oc-pattern" class="mm-input" value="${esc(session.filenamePattern)}" placeholder="Surat_Tagihan_{{Nama_Siswa}}_{{Kelas}}" />
            <div style="font-size:11px;color:#64748B;margin-top:4px;">
              Pratinjau nama file #1: <strong id="mm-oc-sample-name" style="color:#111827;font-family:Consolas,monospace;"></strong>
            </div>
          </div>
        </div>
        <div class="mm-modal-foot" style="justify-content:space-between;">
          <button type="button" class="mm-btn mm-btn-sm" id="mm-oc-save-outgoing">${uiIcon('sendOut', 13)} <span>Simpan ke Surat Keluar</span></button>
          <div style="display:flex;gap:8px;">
            <button type="button" class="mm-btn" id="mm-oc-cancel">Batal</button>
            <button type="button" class="mm-btn mm-btn-primary" id="mm-oc-run" ${units.length === 0 ? 'disabled' : ''}>${uiIcon('play', 13)} <span>Proses &amp; Hasilkan (${units.length})</span></button>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(overlay);
    const close = () => overlay.remove();
    overlay.addEventListener('click', e => { if (e.target === overlay) close(); });
    overlay.querySelector('#mm-oc-close').onclick = close;
    overlay.querySelector('#mm-oc-cancel').onclick = close;
    overlay.querySelectorAll('.mm-format-opt').forEach(opt => {
      opt.addEventListener('click', () => {
        selectedFormat = opt.dataset.fmt;
        overlay.querySelectorAll('.mm-format-opt').forEach(o => o.classList.toggle('is-selected', o === opt));
        const radio = opt.querySelector('input[type="radio"]');
        if (radio) radio.checked = true;
        updateFilenameSample();
      });
    });
    overlay.querySelector('#mm-oc-pattern').addEventListener('input', (e) => {
      session.filenamePattern = e.target.value;
      saveMailMergeUiPrefs({ filenamePattern: session.filenamePattern });
      updateFilenameSample();
    });
    overlay.querySelector('#mm-oc-sahkan-now')?.addEventListener('click', async () => {
      close();
      const ok = await runAuthorizeBatch();
      if (ok) openOutputConfigModal();
    });
    overlay.querySelector('#mm-oc-save-outgoing')?.addEventListener('click', () => {
      close();
      runSaveToOutgoing();
    });
    overlay.querySelector('#mm-oc-run')?.addEventListener('click', async () => {
      const pat = overlay.querySelector('#mm-oc-pattern')?.value || session.filenamePattern;
      session.filenamePattern = pat;
      saveMailMergeUiPrefs({ filenamePattern: pat });
      close();
      if (selectedFormat === 'combined-docx') await runExportCombinedDocx();
      else if (selectedFormat === 'zip-docx') await runExportZipDocx({ filenamePattern: pat });
      else if (selectedFormat === 'pdf') await runExportPdf();
      else if (selectedFormat === 'zip-pdf') await runExportZipPdf({ filenamePattern: pat });
      else if (selectedFormat === 'print') runPrintAll();
    });
    updateFilenameSample();
  };

  /* ========================================================================
     AI PREVIEW-BEFORE-APPLY HANDLER (PRIVASI & KONTROL PENUH PENGGUNA)
     ======================================================================== */
  const runAiMapPlaceholders = async () => {
    const sheet = getActiveSheet(session);
    if (!sheet.headers || sheet.headers.length === 0) {
      showToast('Unggah atau muat data Excel terlebih dahulu.', 'warning');
      return;
    }
    if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
    materializeStructuredPresetToCanvas(session);
    session.aiBusy = true;
    session.activeInspector = 'ai';
    saveMailMergeUiPrefs({ activeInspector: 'ai' });
    renderFull();
    try {
      const activeHtml = session.template.masterPages.map(p => stripEditorPlaceholderSpans(p.html || '')).join('\n<!-- PAGE BREAK -->\n');
      const res = await mapPlaceholdersToCanvasTemplateWithAi({
        masterHtml: activeHtml,
        headers: sheet.headers,
        sampleRows: sheet.records.slice(0, 3),
        userGoal: session.aiPrompt,
        currentTemplate: session.template
      });
      const splitPages = res.html.split(/\s*<!--\s*PAGE BREAK\s*-->\s*/i).map((h, i) => ({
        id: session.template.masterPages?.[i]?.id || `mm-ai-p-${i + 1}`,
        html: stripEditorPlaceholderSpans(h.trim() || '<p><br></p>')
      }));
      session.pendingAiPreview = {
        type: 'canvas_map',
        pages: splitPages,
        recipientField: res.recipientField,
        groupByField: res.groupByField,
        tableConfig: res.tableConfig,
        note: res.analysisNote || 'AI berhasil memetakan placeholder kolom Excel ke template dokumen.'
      };
      session.aiBusy = false;
      showToast('Usulan pemetaan AI siap ditinjau di panel Inspector AI.', 'info');
      renderFull();
    } catch (err) {
      session.aiBusy = false;
      showToast(`Pemetaan AI gagal: ${err.message}`, 'error');
      renderFull();
    }
  };

  const runAiAnalyzeExcel = async () => {
    const sheet = getActiveSheet(session);
    if (!sheet.headers || sheet.headers.length === 0 || sheet.records.length === 0) {
      showToast('Unggah atau muat data Excel terlebih dahulu.', 'warning');
      return;
    }
    if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
    // Jika pengguna SUDAH memiliki contoh tabel di kanvas, timpa langsung tabel yang ada (in-place)
    // agar AI tidak pernah membuat/mengganti dengan tabel baru!
    const currentCanvasHtml = (session.template?.masterPages || []).map(p => p?.html || '').join('\n');
    const existingDataTables = inspectCanvasTablesForAi(currentCanvasHtml);
    if (session.template?.masterMode === 'canvas_html' && existingDataTables.length > 0 && !/\[\[TABEL_MAIL_MERGE\]\]/i.test(currentCanvasHtml)) {
      await runAiMapPlaceholders();
      return;
    }
    session.aiBusy = true;
    session.activeInspector = 'ai';
    saveMailMergeUiPrefs({ activeInspector: 'ai' });
    renderFull();
    try {
      const st = store.getState();
      const result = await analyzeSpreadsheetForMailMergeWithAi({
        headers: sheet.headers,
        sampleRows: sheet.records.slice(0, 5),
        sheetName: sheet.name,
        totalRows: sheet.records.length,
        userGoal: session.aiPrompt,
        schoolProfile: st.schoolProfile || {},
        currentTemplate: session.template
      });
      session.pendingAiPreview = {
        type: 'full_template',
        template: result.template,
        note: result.analysisNote || 'AI selesai menganalisis struktur Excel & menyiapkan rancangan tabel/surat.'
      };
      session.aiBusy = false;
      showToast('Hasil analisis struktur Excel AI siap ditinjau sebelum diterapkan.', 'info');
      renderFull();
    } catch (err) {
      session.aiBusy = false;
      showToast(`Analisa AI gagal: ${err.message}`, 'error');
      renderFull();
    }
  };

  /* ========================================================================
     BUILD INSPECTOR DRAWER HTML (1 AKTIF PADA SATU WAKTU)
     ======================================================================== */
  const buildInspectorHtml = (sheet, validation, quality, units) => {
    const active = session.activeInspector;
    if (!active) return '';
    const tpl = session.template;
    const headers = sheet.headers || [];
    const pageSetup = normalizeTemplatePageSetup(tpl.pageSetup, store.getLetterOptions?.() || {});
    const sigCfg = normalizeSignatureConfig(tpl.signatureConfig);
    const tblCfg = tpl.tableConfig || {};
    const isAuthorized = isCurrentBatchAuthorized(session, units);
    const colOpts = (selected) => `<option value="">-- Pilih Kolom --</option>` + headers.map(h =>
      `<option value="${esc(h)}" ${selected === h ? 'selected' : ''}>${esc(h)}</option>`
    ).join('');

    const titles = {
      template: { icon: 'layoutTemplate', label: 'Template & Sumber Surat' },
      field: { icon: 'braces', label: 'Kelola Pemetaan Field' },
      page: { icon: 'doc', label: 'Pengaturan Halaman' },
      layout: { icon: 'table', label: 'Tata Letak & Tabel Dinamis' },
      numbering: { icon: 'hash', label: 'Penomoran & Tanggal Surat' },
      signature: { icon: 'signature', label: 'Tanda Tangan & QR Code' },
      ai: { icon: 'sparkle', label: 'AI Mail Merge & Validasi' },
      settings: { icon: 'settings', label: 'Pengaturan Workspace' }
    };
    const meta = titles[active] || titles.template;

    let bodyHtml = '';

    if (active === 'template') {
      bodyHtml = `
        <div class="mm-insp-group">
          <div class="mm-insp-label">Impor &amp; Penyimpanan</div>
          <div style="display:flex;flex-direction:column;gap:6px;">
            <button type="button" class="mm-btn mm-btn-sm mm-btn-soft-primary" id="mm-insp-imp-wordpro">${uiIcon('doc', 13)} <span>Ambil dari Word Pro Aktif</span></button>
            <button type="button" class="mm-btn mm-btn-sm" id="mm-insp-imp-canvas">${uiIcon('fileEdit', 13)} <span>Ambil dari Lembar Kerja Aktif</span></button>
            <button type="button" class="mm-btn mm-btn-sm" id="mm-insp-imp-vault">${uiIcon('vault', 13)} <span>Pilih dari Gudang Surat</span></button>
            <button type="button" class="mm-btn mm-btn-sm" id="mm-insp-save-vault">${uiIcon('save', 13)} <span>Simpan Template ke Gudang</span></button>
          </div>
        </div>
        <div class="mm-insp-group">
          <div class="mm-insp-label">Identitas Surat &amp; Unit</div>
          <div>
            <label class="mm-field-label">Judul Dokumen / Template</label>
            <input type="text" id="mm-insp-title" class="mm-input" value="${esc(tpl.letterTitle || tpl.sourceLabel || '')}" />
          </div>
          <div>
            <label class="mm-field-label">Perihal Default</label>
            <input type="text" id="mm-insp-hal" class="mm-input" value="${esc(tpl.halTemplate || '')}" />
          </div>
          <div>
            <label class="mm-field-label">Mode Unit Sekolah &amp; Kop</label>
            <select id="mm-insp-unit-mode" class="mm-select">
              <option value="auto" ${(tpl.unitMode || 'auto') === 'auto' ? 'selected' : ''}>Otomatis per Baris (Deteksi SMP / SMK)</option>
              <option value="smk" ${tpl.unitMode === 'smk' ? 'selected' : ''}>Paksa Semua SMK IT Al-Hawari</option>
              <option value="smp" ${tpl.unitMode === 'smp' ? 'selected' : ''}>Paksa Semua SMP IT Al-Hawari</option>
            </select>
          </div>
          <div style="display:flex;gap:6px;margin-top:2px;">
            <button type="button" class="mm-btn mm-btn-xs" id="mm-btn-adapt-smk" style="flex:1;" title="Adaptasi kop, pejabat, & isi surat ke unit SMK">${uiIcon('school', 12)} <span>Adaptasi ke SMK</span></button>
            <button type="button" class="mm-btn mm-btn-xs" id="mm-btn-adapt-smp" style="flex:1;" title="Adaptasi kop, pejabat, & isi surat ke unit SMP">${uiIcon('school', 12)} <span>Adaptasi ke SMP</span></button>
          </div>
        </div>
        <div class="mm-insp-group">
          <div class="mm-insp-label">Preset Cepat Mail Merge</div>
          <div class="mm-preset-list">
            ${Object.values(MAIL_MERGE_PRESETS).map(pr => `
              <button type="button" class="mm-preset-row-btn ${tpl.id === pr.id ? 'is-active' : ''}" data-insp-preset="${esc(pr.id)}">
                <strong>${esc(pr.name)}</strong>
                <small>${esc(pr.description)}</small>
              </button>
            `).join('')}
          </div>
        </div>
      `;
    } else if (active === 'field') {
      const fq = String(session.fieldSearchQuery || '').trim();
      const filteredMaps = !fq
        ? (session.fieldMappings || [])
        : smartSearchAndRank(session.fieldMappings || [], fq, m => [
            { value: m.placeholder || '', weight: 3.5, isPrimary: true },
            { value: m.column || '', weight: 3.0, isPrimary: true }
          ], { enableSevereFallback: false }).map(x => x.item);
      bodyHtml = `
        <div class="mm-insp-group">
          <div class="mm-insp-label">Status Validasi Variabel</div>
          <div class="mm-diag-item ${validation.isComplete ? 'is-ok' : 'is-warn'}">
            ${uiIcon(validation.isComplete ? 'checkCircle' : 'alertTriangle', 15)}
            <div>
              <strong>${validation.isComplete ? 'Semua placeholder terhubung' : `${validation.unmappedPlaceholders.length} placeholder belum dipetakan`}</strong>
              <div>${validation.mappedTemplateCount} dari ${validation.totalTemplateTokens} variabel dokumen tervalidasi.</div>
            </div>
          </div>
          <div style="display:flex;gap:6px;flex-wrap:wrap;">
            <button type="button" class="mm-btn mm-btn-sm mm-btn-soft-primary" id="mm-insp-automap">${uiIcon('wand', 13)} <span>Auto Map</span></button>
            <button type="button" class="mm-btn mm-btn-sm" id="mm-insp-aimap" ${session.aiBusy ? 'disabled' : ''}>${uiIcon('sparkle', 13)} <span>AI Map</span></button>
            <button type="button" class="mm-btn mm-btn-sm" id="mm-insp-resetmap">${uiIcon('reset', 13)} <span>Reset</span></button>
          </div>
        </div>
        <div class="mm-insp-group">
          <div class="mm-insp-label">Tambah Field Custom</div>
          <div style="display:flex;gap:5px;">
            <input type="text" id="mm-new-field-name" class="mm-input" placeholder="Nama variabel (mis. NAMA)" />
            <button type="button" class="mm-btn mm-btn-sm mm-btn-primary" id="mm-btn-add-field">${uiIcon('plus', 13)}</button>
          </div>
        </div>
        <div class="mm-insp-group">
          <div class="mm-insp-label">Daftar Pemetaan (${filteredMaps.length})</div>
          <div class="mm-search-wrap">
            ${uiIcon('search', 13)}
            <input type="search" id="mm-insp-field-search" class="mm-input mm-search-input" value="${esc(session.fieldSearchQuery || '')}" placeholder="Cari variabel atau kolom..." />
          </div>
          <div style="display:flex;flex-direction:column;gap:6px;margin-top:4px;">
            ${filteredMaps.map((m) => {
              const isUnmapped = !m.column || !headers.includes(m.column);
              return `
                <div style="display:grid;grid-template-columns:1fr 1fr auto;gap:5px;align-items:center;">
                  <button type="button" class="mm-map-token ${isUnmapped ? 'is-unmapped' : ''}" data-insert-tok="{{${esc(m.placeholder)}}}" title="Klik untuk sisipkan {{${esc(m.placeholder)}}} ke dokumen">
                    {{${esc(m.placeholder)}}}
                  </button>
                  <select class="mm-select mm-map-select ${isUnmapped ? 'is-unmapped' : ''}" data-map-ph="${esc(m.placeholder)}">
                    ${colOpts(m.column)}
                  </select>
                  <button type="button" class="mm-btn mm-btn-xs mm-btn-icon mm-del-field-btn" data-del-ph="${esc(m.placeholder)}" title="Hapus pemetaan" aria-label="Hapus pemetaan">${uiIcon('trash', 12)}</button>
                </div>
              `;
            }).join('')}
          </div>
        </div>
        <div class="mm-insp-group">
          <div class="mm-insp-label">Variabel Sistem (Otomatis)</div>
          <div class="mm-fp-chips">
            ${MM_SYSTEM_TOKENS.map(st => `
              <button type="button" class="mm-field-chip is-sys" data-insert-tok="{{${esc(st.token)}}}" title="${esc(st.label)}">{{${esc(st.token)}}}</button>
            `).join('')}
            <button type="button" class="mm-field-chip is-currency" data-insert-tok="[[TABEL_MAIL_MERGE]]" title="Posisi Tabel Dinamis">[[TABEL_MAIL_MERGE]]</button>
          </div>
        </div>
      `;
    } else if (active === 'page') {
      const m = pageSetup.margins || { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 };
      bodyHtml = `
        <div class="mm-insp-group">
          <div class="mm-insp-label">Ukuran &amp; Orientasi Kertas</div>
          <div class="mm-grid-2">
            <div>
              <label class="mm-field-label">Ukuran Kertas</label>
              <select id="mm-pg-paper" class="mm-select">
                <option value="a4" ${pageSetup.paperSize === 'a4' ? 'selected' : ''}>A4 (21 × 29.7 cm)</option>
                <option value="f4" ${pageSetup.paperSize === 'f4' ? 'selected' : ''}>F4 / Folio (21.5 × 33 cm)</option>
                <option value="letter" ${pageSetup.paperSize === 'letter' ? 'selected' : ''}>Letter (21.6 × 27.9 cm)</option>
                <option value="legal" ${pageSetup.paperSize === 'legal' ? 'selected' : ''}>Legal (21.6 × 35.6 cm)</option>
              </select>
            </div>
            <div>
              <label class="mm-field-label">Orientasi</label>
              <select id="mm-pg-orient" class="mm-select">
                <option value="portrait" ${(pageSetup.orientation || 'portrait') === 'portrait' ? 'selected' : ''}>Portrait (Tegak)</option>
                <option value="landscape" ${pageSetup.orientation === 'landscape' ? 'selected' : ''}>Landscape (Mendatar)</option>
              </select>
            </div>
          </div>
        </div>
        <div class="mm-insp-group">
          <div class="mm-insp-label">Margin Halaman (cm)</div>
          <div style="display:flex;gap:5px;flex-wrap:wrap;margin-bottom:4px;">
            <button type="button" class="mm-btn mm-btn-xs" data-margin-preset="2,2,2.5,2">Standar Dinas</button>
            <button type="button" class="mm-btn mm-btn-xs" data-margin-preset="1.5,1.5,1.8,1.5">Sempit</button>
            <button type="button" class="mm-btn mm-btn-xs" data-margin-preset="2.5,2.5,3,2.5">Lebar</button>
          </div>
          <div class="mm-grid-4">
            <div><label class="mm-field-label">Atas</label><input type="number" step="0.1" min="0.5" max="6" id="mm-pg-mt" class="mm-input" value="${m.top}" /></div>
            <div><label class="mm-field-label">Bawah</label><input type="number" step="0.1" min="0.5" max="6" id="mm-pg-mb" class="mm-input" value="${m.bottom}" /></div>
            <div><label class="mm-field-label">Kiri</label><input type="number" step="0.1" min="0.5" max="6" id="mm-pg-ml" class="mm-input" value="${m.left}" /></div>
            <div><label class="mm-field-label">Kanan</label><input type="number" step="0.1" min="0.5" max="6" id="mm-pg-mr" class="mm-input" value="${m.right}" /></div>
          </div>
        </div>
        <div class="mm-insp-group">
          <div class="mm-insp-label">Kop Surat &amp; Halaman</div>
          <label style="display:flex;align-items:center;gap:7px;font-size:12px;cursor:pointer;">
            <input type="checkbox" id="mm-pg-show-kop" ${pageSetup.showKop !== false ? 'checked' : ''} />
            <span>Tampilkan Kop Surat Sekolah pada halaman 1</span>
          </label>
          <div style="display:flex;gap:6px;margin-top:4px;">
            <button type="button" class="mm-btn mm-btn-sm" id="mm-pg-add-page">${uiIcon('filePlus', 13)} <span>Tambah Halaman</span></button>
            <button type="button" class="mm-btn mm-btn-sm" id="mm-pg-insert-break">${uiIcon('pageBreak', 13)} <span>Page Break</span></button>
          </div>
        </div>
      `;
    } else if (active === 'layout') {
      const mode = tblCfg.mode || 'breakdown_rows';
      const bkItems = tblCfg.breakdownItems || [];
      const cgCols = tblCfg.columns || [];
      const kvRows = tblCfg.identityRows || [];

      bodyHtml = `
        <div class="mm-insp-group">
          <div class="mm-insp-label">Penempatan Tabel di Dokumen</div>
          <button type="button" class="mm-btn mm-btn-sm mm-btn-soft-primary" id="mm-tbl-insert-marker">
            ${uiIcon('table', 13)} <span>Sisipkan [[TABEL_MAIL_MERGE]] di Kursor</span>
          </button>
          <p class="mm-sec-hint">Marker ini otomatis diganti tabel dinamis per siswa saat pratinjau &amp; cetak.</p>
        </div>
        <div class="mm-insp-group">
          <div class="mm-insp-label">Mode Tabel Dinamis</div>
          <div class="mm-grid-2">
            ${[
              { id: 'breakdown_rows', t: 'Rincian Tagihan' },
              { id: 'columns_grid', t: 'Grid Kolom' },
              { id: 'identity_kv', t: 'Biodata 2 Kolom' },
              { id: 'none', t: 'Tanpa Tabel' }
            ].map(o => `
              <button type="button" class="mm-btn mm-btn-sm ${mode === o.id ? 'mm-btn-soft-primary' : ''}" data-tbl-mode="${o.id}">${o.t}</button>
            `).join('')}
          </div>
          <div class="mm-grid-2" style="margin-top:4px;">
            <div>
              <label class="mm-field-label">Kolom Penerima</label>
              <select id="mm-tbl-recipient" class="mm-select">${colOpts(tpl.recipientField)}</select>
            </div>
            <div>
              <label class="mm-field-label">Gabung Baris (GroupBy)</label>
              <select id="mm-tbl-groupby" class="mm-select"><option value="">1 Baris = 1 Surat</option>${headers.map(h => `<option value="${esc(h)}" ${tpl.groupByField === h ? 'selected' : ''}>${esc(h)}</option>`).join('')}</select>
            </div>
          </div>
        </div>

        ${mode !== 'none' ? `
          <div class="mm-insp-group">
            <div class="mm-insp-label">Gaya &amp; Baris Total</div>
            <div class="mm-grid-2">
              <div>
                <label class="mm-field-label">Gaya Garis Tabel</label>
                <select id="mm-tbl-border" class="mm-select">
                  <option value="grid" ${(tblCfg.borderStyle || 'grid') === 'grid' ? 'selected' : ''}>Garis Penuh (Grid)</option>
                  <option value="horizontal" ${tblCfg.borderStyle === 'horizontal' ? 'selected' : ''}>Garis Horizontal</option>
                  <option value="clean" ${tblCfg.borderStyle === 'clean' ? 'selected' : ''}>Bersih Tanpa Garis</option>
                </select>
              </div>
              <div>
                <label class="mm-field-label">Kolom Total</label>
                <select id="mm-tbl-total-field" class="mm-select"><option value="">Hitung Otomatis</option>${headers.map(h => `<option value="${esc(h)}" ${tblCfg.totalField === h ? 'selected' : ''}>${esc(h)}</option>`).join('')}</select>
              </div>
            </div>
            <div style="display:flex;flex-direction:column;gap:5px;margin-top:4px;">
              <label style="display:flex;align-items:center;gap:6px;font-size:11.5px;cursor:pointer;">
                <input type="checkbox" id="mm-chk-total-row" ${tblCfg.showTotalRow !== false ? 'checked' : ''} />
                <span>Tampilkan Baris Jumlah Total</span>
              </label>
              <label style="display:flex;align-items:center;gap:6px;font-size:11.5px;cursor:pointer;">
                <input type="checkbox" id="mm-chk-skip-zero" ${tblCfg.skipZeroOrEmpty !== false ? 'checked' : ''} />
                <span>Sembunyikan baris bernilai 0 / kosong</span>
              </label>
            </div>
            ${tblCfg.showTotalRow !== false ? `
              <div>
                <label class="mm-field-label">Label Baris Total</label>
                <input type="text" id="mm-tbl-total-label" class="mm-input" value="${esc(tblCfg.totalLabel || 'JUMLAH TOTAL')}" />
              </div>
            ` : ''}
          </div>
        ` : ''}

        ${mode === 'breakdown_rows' ? `
          <div class="mm-insp-group">
            <div style="display:flex;align-items:center;justify-content:space-between;">
              <div class="mm-insp-label">Item Rincian (${bkItems.length})</div>
              <button type="button" class="mm-btn mm-btn-xs mm-btn-soft-primary" id="mm-btn-add-breakdown">${uiIcon('plus', 11)} <span>Tambah</span></button>
            </div>
            <div style="display:flex;flex-direction:column;gap:6px;">
              ${bkItems.map((it, i) => `
                <div class="mm-builder-row-card" data-bk-idx="${i}">
                  <div style="display:flex;gap:4px;">
                    <input type="text" class="mm-input mm-bk-label" value="${esc(it.label || '')}" placeholder="Label Uraian" />
                    <button type="button" class="mm-btn mm-btn-xs mm-btn-icon mm-bk-up" title="Naik">${uiIcon('arrowUp', 11)}</button>
                    <button type="button" class="mm-btn mm-btn-xs mm-btn-icon mm-bk-down" title="Turun">${uiIcon('arrowDown', 11)}</button>
                    <button type="button" class="mm-btn mm-btn-xs mm-btn-icon mm-bk-del" title="Hapus">${uiIcon('trash', 11)}</button>
                  </div>
                  <div class="mm-grid-2">
                    <select class="mm-select mm-bk-field">${colOpts(it.field)}</select>
                    <select class="mm-select mm-bk-format">
                      <option value="currency" ${(it.format || 'currency') === 'currency' ? 'selected' : ''}>Rupiah (Rp)</option>
                      <option value="number" ${it.format === 'number' ? 'selected' : ''}>Angka</option>
                      <option value="text" ${it.format === 'text' ? 'selected' : ''}>Teks</option>
                    </select>
                  </div>
                </div>
              `).join('')}
            </div>
          </div>
        ` : ''}

        ${mode === 'columns_grid' ? `
          <div class="mm-insp-group">
            <div style="display:flex;align-items:center;justify-content:space-between;">
              <div class="mm-insp-label">Kolom Grid (${cgCols.length})</div>
              <button type="button" class="mm-btn mm-btn-xs mm-btn-soft-primary" id="mm-btn-add-col">${uiIcon('plus', 11)} <span>Tambah</span></button>
            </div>
            <div style="display:flex;flex-direction:column;gap:6px;">
              ${cgCols.map((c, i) => `
                <div class="mm-builder-row-card" data-col-idx="${i}">
                  <div style="display:flex;gap:4px;">
                    <input type="text" class="mm-input mm-cg-header" value="${esc(c.header || '')}" placeholder="Header Kolom" />
                    <button type="button" class="mm-btn mm-btn-xs mm-btn-icon mm-cg-up">${uiIcon('arrowUp', 11)}</button>
                    <button type="button" class="mm-btn mm-btn-xs mm-btn-icon mm-cg-down">${uiIcon('arrowDown', 11)}</button>
                    <button type="button" class="mm-btn mm-btn-xs mm-btn-icon mm-cg-del">${uiIcon('trash', 11)}</button>
                  </div>
                  <input type="text" class="mm-input mm-cg-tpl" value="${esc(c.valueTemplate || '')}" placeholder="{{Nama_Kolom}}" />
                  <div class="mm-grid-2">
                    <select class="mm-select mm-cg-format">
                      <option value="text" ${(c.format || 'text') === 'text' ? 'selected' : ''}>Teks</option>
                      <option value="currency" ${c.format === 'currency' ? 'selected' : ''}>Rupiah (Rp)</option>
                      <option value="number" ${c.format === 'number' ? 'selected' : ''}>Angka</option>
                    </select>
                    <select class="mm-select mm-cg-align">
                      <option value="left" ${(c.align || 'left') === 'left' ? 'selected' : ''}>Kiri</option>
                      <option value="center" ${c.align === 'center' ? 'selected' : ''}>Tengah</option>
                      <option value="right" ${c.align === 'right' ? 'selected' : ''}>Kanan</option>
                    </select>
                  </div>
                </div>
              `).join('')}
            </div>
          </div>
        ` : ''}

        ${mode === 'identity_kv' ? `
          <div class="mm-insp-group">
            <div style="display:flex;align-items:center;justify-content:space-between;">
              <div class="mm-insp-label">Baris Biodata (${kvRows.length})</div>
              <button type="button" class="mm-btn mm-btn-xs mm-btn-soft-primary" id="mm-btn-add-kv">${uiIcon('plus', 11)} <span>Tambah</span></button>
            </div>
            <div style="display:flex;flex-direction:column;gap:6px;">
              ${kvRows.map((r, i) => `
                <div class="mm-builder-row-card" data-kv-idx="${i}">
                  <div style="display:flex;gap:4px;">
                    <input type="text" class="mm-input mm-kv-label" value="${esc(r.label || '')}" placeholder="Label" />
                    <button type="button" class="mm-btn mm-btn-xs mm-btn-icon mm-kv-up">${uiIcon('arrowUp', 11)}</button>
                    <button type="button" class="mm-btn mm-btn-xs mm-btn-icon mm-kv-down">${uiIcon('arrowDown', 11)}</button>
                    <button type="button" class="mm-btn mm-btn-xs mm-btn-icon mm-kv-del">${uiIcon('trash', 11)}</button>
                  </div>
                  <div class="mm-grid-2">
                    <input type="text" class="mm-input mm-kv-val" value="${esc(r.valueTemplate || '')}" placeholder="{{Field}}" />
                    <select class="mm-select mm-kv-fmt">
                      <option value="text" ${(r.format || 'text') === 'text' ? 'selected' : ''}>Teks</option>
                      <option value="currency" ${r.format === 'currency' ? 'selected' : ''}>Rupiah</option>
                    </select>
                  </div>
                </div>
              `).join('')}
            </div>
          </div>
        ` : ''}
      `;
    } else if (active === 'numbering') {
      const rootSchoolProfile = store.getState().schoolProfile || {};
      const kopGalleryList = store.getState().kopGallery || [];
      const activePreviewUnit = units[session.previewIndex] || units[0] || null;
      const targetUnit = tpl.unitMode === 'smp'
        ? 'smp'
        : (tpl.unitMode === 'smk'
          ? 'smk'
          : (activePreviewUnit
            ? resolveUnitForRecipient(activePreviewUnit, tpl, store.getActiveUnitId?.() || 'smk')
            : (store.getActiveUnitId?.() || 'smk')));
      const resolvedSchool = resolveSchoolProfileForUnit(targetUnit, rootSchoolProfile, kopGalleryList);
      const smkProf = resolveSchoolProfileForUnit('smk', rootSchoolProfile, kopGalleryList);
      const smpProf = resolveSchoolProfileForUnit('smp', rootSchoolProfile, kopGalleryList);
      const startNum = Math.max(1, Number(session.startSequence) || 1);
      const previewNumbers = [0, 1, 2].map(offset => buildOrderedNomorSurat({
        typeCode: tpl.kodeJenisSurat || 'PBR',
        sequenceNumber: startNum + offset,
        schoolCode: resolvedSchool.schoolCode || (targetUnit === 'smp' ? 'SMPITA' : 'SMKITA'),
        numberingPattern: resolvedSchool.numberingPattern || '',
        numberingPatternCustomized: Boolean(resolvedSchool.numberingPatternCustomized)
      }));
      bodyHtml = `
        <div class="mm-insp-group">
          <div class="mm-insp-label">Penomoran Otomatis</div>
          <div>
            <label class="mm-field-label">Kode Jenis Surat</label>
            <select id="mm-num-code" class="mm-select">
              ${Object.values(LETTER_TYPE_CODES).map(c => `<option value="${esc(c.code)}" ${(tpl.kodeJenisSurat || 'PBR') === c.code ? 'selected' : ''}>${esc(c.code)} — ${esc(c.label)}</option>`).join('')}
            </select>
          </div>
          <div class="mm-grid-2">
            <div>
              <label class="mm-field-label">Nomor Urut Awal</label>
              <input type="number" min="1" id="mm-num-start" class="mm-input" value="${startNum}" />
            </div>
            <div>
              <label class="mm-field-label">Tanggal Surat</label>
              <input type="text" id="mm-num-date" class="mm-input" value="${esc(session.letterDateText)}" />
            </div>
          </div>
        </div>
        <div class="mm-insp-group">
          <div class="mm-insp-label">Pola Aktif dari Profil &amp; Kop (${esc(targetUnit.toUpperCase())})</div>
          <div style="background:#EFF6FF;border:1px solid #BFDBFE;border-radius:5px;padding:7px 9px;font-size:11px;color:#1E3A8A;display:flex;flex-direction:column;gap:4px;">
            <div><strong>Aktif (${esc(resolvedSchool.schoolCode)}):</strong> <code style="word-break:break-all;">${esc(resolvedSchool.numberingPattern || '-')}</code></div>
            ${tpl.unitMode === 'auto' ? `
              <div style="font-size:10.5px;color:#3B82F6;border-top:1px dashed #BFDBFE;padding-top:3px;">
                SMK: <code>${esc(smkProf.numberingPattern || '-')}</code><br/>
                SMP: <code>${esc(smpProf.numberingPattern || '-')}</code>
              </div>
            ` : ''}
            <button type="button" class="mm-btn mm-btn-xs mm-btn-secondary" id="mm-btn-open-numbering-settings" style="margin-top:2px;align-self:flex-start;">
              ${uiIcon('sliders', 12)} <span>Ubah Pola di Profil &amp; Kop</span>
            </button>
          </div>
        </div>
        <div class="mm-insp-group">
          <div class="mm-insp-label">Pratinjau Urutan Nomor Surat</div>
          <div style="display:flex;flex-direction:column;gap:4px;font-family:Consolas,monospace;font-size:11.5px;background:#F8FAFC;border:1px solid #DDE2E8;border-radius:5px;padding:8px;">
            ${previewNumbers.map((no, i) => `<div><span style="color:#64748B;">#${i + 1}:</span> <strong>${esc(no)}</strong></div>`).join('')}
          </div>
        </div>
      `;
    } else if (active === 'signature') {
      bodyHtml = `
        <div class="mm-insp-group">
          <div class="mm-insp-label">Status Pengesahan Batch</div>
          <div class="mm-diag-item ${isAuthorized ? 'is-ok' : 'is-warn'}">
            ${uiIcon(isAuthorized ? 'shieldCheck' : 'shield', 15)}
            <div>
              <strong>${isAuthorized ? `Batch SAH (${units.length} Surat)` : 'Belum Disahkan'}</strong>
              <div>Mode: ${sigCfg.rightQrMode === 'qr' ? 'Barcode QR Unik' : (sigCfg.rightQrMode === 'digital' ? 'TTD Digital' : 'TTD Manual')}</div>
            </div>
          </div>
          <button type="button" class="mm-btn mm-btn-sm mm-btn-primary" id="mm-insp-sahkan" ${units.length === 0 ? 'disabled' : ''}>
            ${uiIcon('qrCode', 14)} <span>${isAuthorized ? 'Perbarui Pengesahan & QR' : `Sahkan & Buat QR (${units.length})`}</span>
          </button>
        </div>

        <div class="mm-insp-group">
          <div class="mm-insp-label">Penanda Tangan Kanan (Pejabat)</div>
          <label style="display:flex;align-items:center;gap:7px;font-size:12px;cursor:pointer;">
            <input type="checkbox" id="mm-sig-show-right" ${sigCfg.showRightKepsekSig ? 'checked' : ''} />
            <span>Tampilkan blok TTD Kanan</span>
          </label>
          <div class="mm-grid-2">
            <div>
              <label class="mm-field-label">Pejabat</label>
              <select id="mm-sig-signer-role" class="mm-select">
                <option value="kepala_sekolah" ${(tpl.signerRole || 'kepala_sekolah') === 'kepala_sekolah' ? 'selected' : ''}>Kepala Sekolah</option>
                <option value="tata_usaha" ${tpl.signerRole === 'tata_usaha' ? 'selected' : ''}>Kepala TU</option>
              </select>
            </div>
            <div>
              <label class="mm-field-label">Jenis Pengesahan</label>
              <select id="mm-quick-right-mode" class="mm-select">
                <option value="qr" ${sigCfg.rightQrMode === 'qr' ? 'selected' : ''}>Barcode QR Unik</option>
                <option value="digital" ${sigCfg.rightQrMode === 'digital' ? 'selected' : ''}>TTD Digital</option>
                <option value="manual" ${sigCfg.rightQrMode === 'manual' ? 'selected' : ''}>TTD Manual</option>
              </select>
            </div>
          </div>
        </div>

        <div class="mm-insp-group">
          <div class="mm-insp-label">TTD Admin / Keuangan (Kiri)</div>
          <label style="display:flex;align-items:center;gap:7px;font-size:12px;cursor:pointer;">
            <input type="checkbox" id="mm-quick-left-admin-toggle" ${sigCfg.showLeftAdminSig ? 'checked' : ''} />
            <span>Tampilkan TTD Admin Keuangan di kiri</span>
          </label>
          ${sigCfg.showLeftAdminSig ? `
            <div>
              <label class="mm-field-label">Jabatan Kiri</label>
              <input type="text" id="mm-sig-left-role" class="mm-input" value="${esc(sigCfg.leftTitle || 'Admin Keuangan')}" />
            </div>
            <div>
              <label class="mm-field-label">Nama Petugas Kiri</label>
              <input type="text" id="mm-sig-left-name" class="mm-input" value="${esc(sigCfg.leftName || '')}" />
            </div>
          ` : ''}
        </div>

        <div class="mm-insp-group">
          <div class="mm-insp-label">Penyesuaian Posisi &amp; Ukuran</div>
          <div>
            <label class="mm-field-label">Geser Posisi Kanan: <strong id="mm-val-gap">${sigCfg.sigGapPct}%</strong></label>
            <input type="range" id="mm-range-sig-gap" min="4" max="36" step="1" value="${sigCfg.sigGapPct}" style="width:100%;" />
          </div>
          <div>
            <label class="mm-field-label">Ukuran Barcode QR: <strong id="mm-val-qr">${sigCfg.qrSizeCm} cm</strong></label>
            <input type="range" id="mm-range-qr-size" min="1.6" max="3.8" step="0.1" value="${sigCfg.qrSizeCm}" style="width:100%;" />
          </div>
          <div>
            <label class="mm-field-label">Ukuran TTD Admin Kiri: <strong id="mm-val-admin-img">${sigCfg.adminSigWidthCm} cm</strong></label>
            <input type="range" id="mm-range-admin-img" data-compat-id="mm-tab-range-admin-img" min="1.8" max="5.0" step="0.1" value="${sigCfg.adminSigWidthCm}" style="width:100%;" />
          </div>
          <div>
            <label class="mm-field-label">Ukuran TTD Kepsek: <strong id="mm-val-kepsek-img">${sigCfg.kepsekSigWidthCm} cm</strong></label>
            <input type="range" id="mm-range-kepsek-img" data-compat-id="mm-tab-range-kepsek-img" min="1.8" max="5.0" step="0.1" value="${sigCfg.kepsekSigWidthCm}" style="width:100%;" />
          </div>
          <div style="display:flex;gap:6px;">
            <button type="button" class="mm-btn mm-btn-sm" id="mm-btn-reset-sig-layout">${uiIcon('reset', 13)} <span>Reset Posisi</span></button>
            <button type="button" class="mm-btn mm-btn-sm" id="mm-btn-goto-school">${uiIcon('school', 13)} <span>Profil &amp; Kop</span></button>
          </div>
        </div>
      `;
    } else if (active === 'ai') {
      bodyHtml = `
        <div class="mm-insp-group">
          <div class="mm-insp-label">Validasi &amp; Diagnostik Dataset (Lokal)</div>
          ${quality.warnings.length === 0 ? `
            <div class="mm-diag-item is-ok">
              ${uiIcon('checkCircle', 15)}
              <div><strong>Dataset &amp; pemetaan bersih</strong><div>Tidak ditemukan kolom kosong, placeholder tak terhubung, atau format nominal bermasalah.</div></div>
            </div>
          ` : quality.warnings.map(w => `
            <div class="mm-diag-item ${w.severity === 'warn' ? 'is-warn' : ''}">
              ${uiIcon(w.severity === 'warn' ? 'alertTriangle' : 'info', 15)}
              <div>
                <strong>${esc(w.title)}</strong>
                <div>${esc(w.detail)}</div>
              </div>
            </div>
          `).join('')}
        </div>

        <div class="mm-insp-group">
          <div class="mm-insp-label">Asisten AI Mail Merge</div>
          <p class="mm-sec-hint">Data hanya dikirim ke AI saat Anda menekan tombol aksi di bawah ini. Seluruh usulan AI ditampilkan untuk ditinjau sebelum diterapkan.</p>
          <textarea id="mm-ai-goal" class="mm-textarea" rows="3" placeholder="Instruksi opsional untuk AI (contoh: Buat surat tagihan SPP dengan tabel rincian dan batas pembayaran akhir bulan)...">${esc(session.aiPrompt || '')}</textarea>
          <div style="display:flex;flex-direction:column;gap:6px;">
            <button type="button" class="mm-btn mm-btn-sm mm-btn-primary" id="mm-insp-ai-map" ${session.aiBusy ? 'disabled' : ''}>
              ${uiIcon(session.aiBusy ? 'loader' : 'sparkle', 13, session.aiBusy ? 'spin-icon' : '')}
              <span>${session.aiBusy ? 'Memproses AI...' : 'AI Petakan Placeholder ke Kanvas'}</span>
            </button>
            <button type="button" class="mm-btn mm-btn-sm" id="mm-insp-ai-analyze" ${session.aiBusy ? 'disabled' : ''}>
              ${uiIcon('wand', 13)} <span>AI Analisis Struktur Excel &amp; Tabel</span>
            </button>
          </div>
          ${session.aiAnalysisNote ? `<div class="mm-diag-item">${uiIcon('info', 14)} <span>${esc(session.aiAnalysisNote)}</span></div>` : ''}
        </div>

        ${session.pendingAiPreview ? `
          <div class="mm-insp-group">
            <div class="mm-insp-label">Pratinjau Usulan AI (Belum Diterapkan)</div>
            <div class="mm-diag-item is-ok" style="flex-direction:column;gap:8px;">
              <div><strong>Siap Diterapkan</strong><div>${esc(session.pendingAiPreview.note)}</div></div>
              <div style="display:flex;gap:6px;width:100%;">
                <button type="button" class="mm-btn mm-btn-sm mm-btn-primary" id="mm-ai-apply-preview" style="flex:1;">${uiIcon('check', 13)} <span>Terapkan Perubahan</span></button>
                <button type="button" class="mm-btn mm-btn-sm" id="mm-ai-discard-preview">Batal</button>
              </div>
            </div>
          </div>
        ` : ''}
      `;
    } else if (active === 'settings') {
      bodyHtml = `
        <div class="mm-insp-group">
          <div class="mm-insp-label">Tampilan Kanvas Editor</div>
          <label style="display:flex;align-items:center;gap:7px;font-size:12px;cursor:pointer;">
            <input type="checkbox" id="mm-set-rulers" ${session.showRulers ? 'checked' : ''} />
            <span>Tampilkan penggaris CM horizontal &amp; vertikal</span>
          </label>
          <label style="display:flex;align-items:center;gap:7px;font-size:12px;cursor:pointer;">
            <input type="checkbox" id="mm-set-hide-zero" ${tpl.hideZeroTableRows !== false ? 'checked' : ''} />
            <span>Sembunyikan baris tabel bernilai Rp 0 saat ekspor</span>
          </label>
        </div>
        <div class="mm-insp-group">
          <div class="mm-insp-label">Pola Nama File Default</div>
          <input type="text" id="mm-set-pattern" class="mm-input" value="${esc(session.filenamePattern)}" />
          <p class="mm-sec-hint">Gunakan variabel seperti {{Nama_Siswa}}, {{Kelas}}, atau {{No_Urut}}.</p>
        </div>
        <div class="mm-insp-group">
          <div class="mm-insp-label">Tata Letak &amp; Navigasi Cepat</div>
          <div style="display:flex;flex-direction:column;gap:6px;">
            <button type="button" class="mm-btn mm-btn-sm" id="mm-set-reset-layout">${uiIcon('reset', 13)} <span>Reset Lebar Panel ke Default</span></button>
            <button type="button" class="mm-btn mm-btn-sm" id="mm-set-goto-school">${uiIcon('school', 13)} <span>Buka Pengaturan Profil &amp; Kop</span></button>
            <button type="button" class="mm-btn mm-btn-sm" id="mm-set-goto-outgoing">${uiIcon('sendOut', 13)} <span>Buka Arsip Surat Keluar</span></button>
          </div>
        </div>
      `;
    }

    return `
      <div class="mm-insp-header">
        <div class="mm-insp-title">${uiIcon(meta.icon, 15)} <span>${meta.label}</span></div>
        <button type="button" class="mm-btn mm-btn-xs mm-btn-icon" id="mm-insp-close" title="Tutup panel inspector" aria-label="Tutup panel inspector">${uiIcon('x', 13)}</button>
      </div>
      <div class="mm-insp-body">${bodyHtml}</div>
    `;
  };

  /* ========================================================================
     RENDER CENTER CANVAS / PREVIEW WORKSPACE
     ======================================================================== */
  const renderCenterDocumentStage = (sheet, validation) => {
    const scrollEl = container.querySelector('#mm-canvas-scroll');
    const hRulerEl = container.querySelector('#mm-h-ruler');
    const vRulerEl = container.querySelector('#mm-v-ruler');
    const zoomBoxEl = container.querySelector('#mm-zoom-box');
    const paperStackEl = container.querySelector('#mm-paper-stack');
    const previewNavBar = container.querySelector('#mm-preview-nav-bar');

    const aliasedRecords = getAliasedRecords(session, sheet);
    const units = buildRecipientUnits(aliasedRecords, session.template);
    const totalUnits = units.length;
    if (session.previewIndex >= totalUnits) session.previewIndex = Math.max(0, totalUnits - 1);

    const setup = normalizeTemplatePageSetup(session.template.pageSetup, store.getLetterOptions?.() || {});

    // Hitung zoom otomatis bila mode fit-width / fit-page
    if (scrollEl) {
      const availW = Math.max(320, scrollEl.clientWidth - (session.showRulers ? 82 : 56));
      const availH = Math.max(360, scrollEl.clientHeight - 40);
      const isLandscape = setup.orientation === 'landscape';
      const paperWcm = setup.paperSize === 'f4' ? (isLandscape ? 33.0 : 21.5) : (setup.paperSize === 'letter' || setup.paperSize === 'legal' ? (isLandscape ? 27.94 : 21.59) : (isLandscape ? 29.7 : 21.0));
      const paperHcm = setup.paperSize === 'f4' ? (isLandscape ? 21.5 : 33.0) : (isLandscape ? 21.0 : 29.7);
      const basePxW = paperWcm * 37.795;
      const basePxH = paperHcm * 37.795;
      if (session.zoomMode === 'fit-width') {
        session.canvasZoom = Math.max(0.5, Math.min(1.15, Number((availW / basePxW).toFixed(2))));
      } else if (session.zoomMode === 'fit-page') {
        session.canvasZoom = Math.max(0.5, Math.min(1.15, Number(Math.min(availW / basePxW, availH / basePxH).toFixed(2))));
      }
    }

    const zoomVal = Math.max(0.5, Math.min(1.5, Number(session.canvasZoom) || 0.85));
    const zoomSlider = container.querySelector('#mm-zoom-slider');
    const zoomPctBtn = container.querySelector('#mm-zoom-pct-btn');
    if (zoomSlider) zoomSlider.value = String(Math.round(zoomVal * 100));
    if (zoomPctBtn) zoomPctBtn.textContent = `${Math.round(zoomVal * 100)}%`;

    if (session.showRulers) {
      renderHorizontalCmRuler(hRulerEl, { paperSize: setup.paperSize, orientation: setup.orientation, margins: setup.margins, zoom: zoomVal });
      renderVerticalCmRuler(vRulerEl, { paperSize: setup.paperSize, orientation: setup.orientation, margins: setup.margins, zoom: zoomVal });
    }

    if (!paperStackEl) return;

    if (session.rightViewMode === 'canvas') {
      if (previewNavBar) previewNavBar.classList.add('hidden');
      materializeStructuredPresetToCanvas(session);
      const tpl = session.template;
      const st = store.getState();
      const targetUnit = tpl.unitMode === 'smp' ? 'smp' : (tpl.unitMode === 'smk' ? 'smk' : (tpl.sourceUnitId || store.getActiveUnitId?.() || 'smk'));
      const school = resolveSchoolProfileForUnit(targetUnit, st.schoolProfile || {}, st.kopGallery || []);
      const kopUrl = tpl.sourceKopImage || school.kopImage || DEFAULT_KOP_DATA_URL;
      const pages = Array.isArray(tpl.masterPages) && tpl.masterPages.length > 0
        ? tpl.masterPages
        : [{ id: 'mm-p-1', html: '<p><br></p>' }];
      const margins = setup.margins || { top: 2.0, bottom: 2.0, left: 2.5, right: 2.0 };
      const sheetStyle = `
        --margin-top: ${margins.top}cm;
        --margin-bottom: ${margins.bottom}cm;
        --margin-left: ${margins.left}cm;
        --margin-right: ${margins.right}cm;
        --doc-font: '${esc(setup.fontFamily)}', serif;
        --doc-font-size: ${esc(setup.fontSize)}pt;
        --doc-line-height: ${esc(setup.lineSpacing)};
      `.trim();

      paperStackEl.innerHTML = pages.map((p, idx) => {
        const pageHasOwnKop = /sheet-kop-container|sheet-kop-image/i.test(p.html || '');
        return `
        <div class="smart-page-wrapper" data-page-idx="${idx}" style="width:100%;">
          ${pages.length > 1 ? `
            <div class="mm-page-tag-bar no-print">
              <span>Halaman ${idx + 1} dari ${pages.length}</span>
              ${idx > 0 ? `<button type="button" class="mm-btn mm-btn-xs mm-btn-danger-ghost mm-ce-del-page" data-page-idx="${idx}">Hapus Halaman</button>` : ''}
            </div>
          ` : ''}
          <div class="paper-sheet smart-paper-sheet mm-master-page paper-${esc(setup.paperSize || 'a4')} orient-${esc(setup.orientation || 'portrait')}" style="${sheetStyle}">
            ${idx === 0 && setup.showKop !== false && !pageHasOwnKop ? `
              <div class="sheet-kop-container" contenteditable="false" style="user-select:none;">
                <img src="${esc(kopUrl)}" class="sheet-kop-image" alt="Kop Surat" style="width:100%;max-width:100%;height:auto;display:block;" />
              </div>
            ` : ''}
            <div class="smart-editable-page mm-canvas-editable mm-master-body" contenteditable="true" spellcheck="false" data-page-idx="${idx}">${decoratePlaceholdersForEditorHtml(sanitizeDocumentHtml(p.html || '<p><br></p>') || '<p><br></p>', validation.unmappedSet)}</div>
          </div>
        </div>
      `;
      }).join('');

      paperStackEl.style.transform = `scale(${zoomVal.toFixed(3)})`;
      syncZoomedPaperBox({ zoomBoxEl, stackEl: paperStackEl, paperSize: setup.paperSize, orientation: setup.orientation, zoom: zoomVal });

      // Bind contenteditable events + paste sanitizer + drag-and-drop placeholder drop target
      paperStackEl.querySelectorAll('.mm-canvas-editable').forEach(el => {
        el.addEventListener('mouseup', () => saveSelectionRange(el));
        el.addEventListener('keyup', () => saveSelectionRange(el));
        el.addEventListener('blur', () => {
          saveSelectionRange(el);
          syncMasterPagesFromDom();
        });
        el.addEventListener('input', () => {
          syncMasterPagesFromDom();
        });
        el.addEventListener('paste', (e) => {
          const html = e.clipboardData?.getData('text/html');
          const plain = e.clipboardData?.getData('text/plain');
          if (html) {
            e.preventDefault();
            const cleanHtml = e.shiftKey && plain ? '' : sanitizePastedHtml(html);
            if (cleanHtml) {
              document.execCommand('insertHTML', false, cleanHtml);
            } else if (plain) {
              document.execCommand('insertText', false, plain);
            }
            syncMasterPagesFromDom();
          }
        });
        el.addEventListener('dragover', (e) => {
          if (e.dataTransfer?.types?.includes('text/x-mm-token')) {
            e.preventDefault();
          }
        });
        el.addEventListener('drop', (e) => {
          const tok = e.dataTransfer?.getData('text/x-mm-token');
          if (tok) {
            e.preventDefault();
            el.focus();
            insertTokenAtCursor(tok);
          }
        });
      });

      paperStackEl.querySelectorAll('.mm-ce-del-page').forEach(btn => {
        btn.addEventListener('click', () => {
          syncMasterPagesFromDom();
          const idx = Number(btn.dataset.pageIdx);
          if (tpl.masterPages.length > 1 && idx > 0) {
            tpl.masterPages.splice(idx, 1);
            renderFull();
          }
        });
      });

      attachInteractiveImages(paperStackEl, {
        onMutate: () => syncMasterPagesFromDom()
      });
      attachInteractiveSignatureElements(paperStackEl, {
        onMutate: (_evt, detail) => {
          syncMasterPagesFromDom();
          if (detail?.role) {
            const cfg = normalizeSignatureConfig(session.template.signatureConfig);
            const r = detail.role;
            if (r === 'admin') {
              if (detail.wrapMode) cfg.adminWrapMode = detail.wrapMode;
              if (Number.isFinite(detail.oxCm)) cfg.adminOffsetXCm = detail.oxCm;
              if (Number.isFinite(detail.oyCm)) cfg.adminOffsetYCm = detail.oyCm;
              if (Number.isFinite(detail.widthCm)) cfg.adminSigWidthCm = detail.widthCm;
            } else if (r === 'kepsek') {
              if (detail.wrapMode) cfg.kepsekWrapMode = detail.wrapMode;
              if (Number.isFinite(detail.oxCm)) cfg.kepsekOffsetXCm = detail.oxCm;
              if (Number.isFinite(detail.oyCm)) cfg.kepsekOffsetYCm = detail.oyCm;
              if (Number.isFinite(detail.widthCm)) cfg.kepsekSigWidthCm = detail.widthCm;
            } else if (r === 'qr') {
              if (detail.wrapMode) cfg.qrWrapMode = detail.wrapMode;
              if (Number.isFinite(detail.oxCm)) cfg.qrOffsetXCm = detail.oxCm;
              if (Number.isFinite(detail.oyCm)) cfg.qrOffsetYCm = detail.oyCm;
              if (Number.isFinite(detail.widthCm)) cfg.qrSizeCm = detail.widthCm;
            }
            session.template.signatureConfig = cfg;
          }
        }
      });

      if (typeof cleanupFloatingToolbar === 'function') cleanupFloatingToolbar();
      cleanupFloatingToolbar = attachFloatingSelectionToolbar({
        scopeEl: paperStackEl,
        onCommand: (cmd, val) => {
          try { document.execCommand(cmd, false, val); } catch {}
          syncMasterPagesFromDom();
        },
        onAskAiSelection: (selectedText) => {
          session.aiPrompt = `Rapikan atau sesuaikan bagian berikut pada template Mail Merge: "${selectedText.slice(0, 180)}"`;
          session.activeInspector = 'ai';
          saveMailMergeUiPrefs({ activeInspector: 'ai' });
          renderFull();
        }
      });
      return;
    }

    // MODE: PRATINJAU HASIL
    if (previewNavBar) previewNavBar.classList.remove('hidden');
    if (typeof cleanupFloatingToolbar === 'function') {
      cleanupFloatingToolbar();
      cleanupFloatingToolbar = null;
    }

    const previewSelect = container.querySelector('#mm-select-preview-unit');
    const previewJump = container.querySelector('#mm-preview-jump');
    const previewMeta = container.querySelector('#mm-preview-meta-badges');
    const btnFirst = container.querySelector('#mm-btn-first-preview');
    const btnPrev = container.querySelector('#mm-btn-prev-preview');
    const btnNext = container.querySelector('#mm-btn-next-preview');
    const btnLast = container.querySelector('#mm-btn-last-preview');

    if (previewSelect) {
      previewSelect.innerHTML = totalUnits === 0
        ? '<option value="0">Belum ada penerima terpilih</option>'
        : units.map((u, idx) => {
            const labelName = session.template.recipientField
              ? (resolveRowValue(u.primaryRow, session.template.recipientField) || u.key)
              : u.key;
            const subHint = u.rows.length > 1 ? ` (${u.rows.length} baris)` : '';
            return `<option value="${idx}" ${idx === session.previewIndex ? 'selected' : ''}>${idx + 1}. ${esc(labelName)}${esc(subHint)}</option>`;
          }).join('');
    }
    if (previewJump) {
      previewJump.value = totalUnits > 0 ? String(session.previewIndex + 1) : '0';
      previewJump.max = String(Math.max(1, totalUnits));
    }
    if (btnFirst) btnFirst.disabled = totalUnits <= 1 || session.previewIndex <= 0;
    if (btnPrev) btnPrev.disabled = totalUnits <= 1 || session.previewIndex <= 0;
    if (btnNext) btnNext.disabled = totalUnits <= 1 || session.previewIndex >= totalUnits - 1;
    if (btnLast) btnLast.disabled = totalUnits <= 1 || session.previewIndex >= totalUnits - 1;

    if (totalUnits === 0) {
      if (previewMeta) previewMeta.innerHTML = '<span class="mm-status-pill is-warn">0 penerima dipilih</span>';
      paperStackEl.innerHTML = `
        <div style="background:#FFFFFF;border:1px solid #DDE2E8;border-radius:6px;padding:36px 28px;text-align:center;max-width:440px;margin:24px auto;">
          <div style="color:#64748B;margin-bottom:8px;">${uiIcon('users', 30)}</div>
          <strong style="display:block;font-size:14px;color:#111827;margin-bottom:4px;">Belum Ada Penerima yang Dipilih</strong>
          <p style="margin:0;font-size:12px;color:#64748B;">Centang minimal 1 siswa/penerima pada panel Daftar Penerima di sebelah kiri untuk melihat hasil penggabungan surat.</p>
        </div>
      `;
      paperStackEl.style.transform = 'none';
      return;
    }

    const isAuthorized = isCurrentBatchAuthorized(session, units);
    const opts = buildMergeOptions(session, { isAuthorized });
    const activeUnit = units[session.previewIndex];
    const built = buildRecipientPreviewEnvelope(session, activeUnit, session.previewIndex, {
      ...opts,
      isAuthorized
    });
    const unitBadge = (built.targetUnitId || 'smk').toUpperCase();
    const navSigCfg = normalizeSignatureConfig(session.template?.signatureConfig);
    const isQrActive = navSigCfg.showRightKepsekSig && navSigCfg.rightQrMode === 'qr';
    const isDigitalActive = navSigCfg.showRightKepsekSig && navSigCfg.rightQrMode === 'digital';
    const modeLabel = isQrActive
      ? (isAuthorized ? `SAH (${totalUnits} QR)` : 'Belum Disahkan (QR Terkunci)')
      : (isDigitalActive ? (isAuthorized ? 'SAH (TTD Digital)' : 'TTD Digital') : 'TTD Manual');
    const modeCls = isQrActive
      ? (isAuthorized ? 'is-success' : 'is-warn')
      : (isDigitalActive ? 'is-success' : '');

    if (previewMeta) {
      previewMeta.innerHTML = `
        <span class="mm-status-pill is-blue">Unit ${unitBadge}</span>
        <span class="mm-status-pill ${modeCls}">${modeLabel}</span>
        <span class="mm-status-pill" style="font-family:Consolas,monospace;color:#111827;">${esc(built.nomorSurat)}</span>
        <span style="font-size:11.5px;color:#64748B;font-weight:600;">${session.previewIndex + 1} / ${totalUnits}</span>
        ${isQrActive && !isAuthorized ? `<button type="button" class="mm-btn mm-btn-xs mm-btn-primary" id="mm-pnav-quick-sahkan">${uiIcon('qrCode', 12)} <span>Sahkan &amp; Terbitkan QR</span></button>` : ''}
      `;
      previewMeta.querySelector('#mm-pnav-quick-sahkan')?.addEventListener('click', runAuthorizeBatch);
    }

    paperStackEl.innerHTML = renderReadOnlyDocumentHtml(built.envelope, { signatureMode: 'manual', isForPrint: false });
    const outStack = paperStackEl.querySelector('.outgoing-preview-stack');
    if (outStack) outStack.style.setProperty('--prev-scale', '1');
    paperStackEl.style.transform = `scale(${zoomVal.toFixed(3)})`;
    syncZoomedPaperBox({ zoomBoxEl, stackEl: paperStackEl, paperSize: built.pageSetup.paperSize, orientation: built.pageSetup.orientation, zoom: zoomVal });
  };

  /* ========================================================================
     FULL WORKSPACE RENDER
     ======================================================================== */
  const renderFull = () => {
    cleanupGlobalHooks();
    const uiPrefs = getMailMergeUiPrefs();
    const sheet = getActiveSheet(session);
    const headers = sheet.headers || [];
    session.fieldMappings = syncFieldMappings(session.fieldMappings, session.template, headers);

    const validation = validateFieldMappings(session.template, session.fieldMappings, headers);
    const quality = analyzeMailMergeQuality(sheet, session.template, session.fieldMappings);
    const aliasedRecords = getAliasedRecords(session, sheet);
    const units = buildRecipientUnits(aliasedRecords, session.template);
    const filteredRows = getFilteredRecords(sheet);
    const selectedRowsCount = (sheet.records || []).filter(r => r._included !== false).length;
    const previewCols = pickSidebarPreviewColumns(headers, session.template);
    const categorizedFields = categorizeMergeFields(headers, session.fieldMappings);
    const pageSetup = normalizeTemplatePageSetup(session.template.pageSetup, store.getLetterOptions?.() || {});
    const pagesCount = Array.isArray(session.template.masterPages) ? Math.max(1, session.template.masterPages.length) : 1;
    const wordsCount = countWordsInTemplate(session.template);
    const templateLabel = session.template.letterTitle || session.template.sourceLabel || session.template.name || 'Tagihan Siswa';

    syncHeaderTitle('Tersimpan otomatis', 'saved');

    // Hitung status 4 langkah workflow bar
    const step1State = sheet.records.length > 0 ? (quality.emptyColumns.length > 0 ? 'is-warn' : 'is-done') : 'is-warn';
    const step2State = validation.isComplete && session.fieldMappings.length > 0 ? 'is-done' : 'is-warn';
    const step3State = session.rightViewMode === 'canvas' ? 'is-active' : 'is-done';
    const step4State = session.rightViewMode === 'preview' ? 'is-active' : '';

    // Quick merge field bar tokens (top 7 most relevant)
    const quickBarTokens = [];
    const seenQuick = new Set();
    const addQuick = (tok, isCurrency = false, isSys = false) => {
      const clean = String(tok || '').trim();
      if (!clean) return;
      const up = clean.toUpperCase();
      if (seenQuick.has(up)) return;
      seenQuick.add(up);
      quickBarTokens.push({ token: clean, isCurrency, isSys });
    };
    session.fieldMappings.slice(0, 7).forEach(m => {
      const isCur = /(spp|dsp|tagihan|jumlah|total|nominal|biaya)/i.test(m.placeholder);
      addQuick(m.placeholder, isCur, false);
    });
    headers.slice(0, 7).forEach(h => {
      if (quickBarTokens.length < 7) {
        const isCur = /(spp|dsp|tagihan|jumlah|total|nominal|biaya)/i.test(h);
        addQuick(h, isCur, false);
      }
    });
    addQuick('Tanggal_Surat', false, true);

    // Filter options for class & unit
    const clsCol = headers.find(h => /kelas|rombel/i.test(h));
    const unitCol = headers.find(h => /unit|jenjang/i.test(h));
    const distinctClasses = clsCol ? [...new Set(sheet.records.map(r => String(r?.[clsCol] || '').trim()).filter(Boolean))].sort() : [];
    const distinctUnits = unitCol ? [...new Set(sheet.records.map(r => String(r?.[unitCol] || '').trim()).filter(Boolean))].sort() : [];

    const showSecSource = session.leftSubTab === 'all' || session.leftSubTab === 'source';
    const showSecMapping = session.leftSubTab === 'all' || session.leftSubTab === 'mapping';
    const showSecRecipients = session.leftSubTab === 'all' || session.leftSubTab === 'recipients';
    const isInspectorOpen = Boolean(session.activeInspector);

    container.innerHTML = `
      <div class="mm-ent-workspace mm-shell-full ${session.focusMode ? 'is-focus-mode' : ''}" id="mm-ent-workspace">
        <!-- 1. MAIL MERGE WORKFLOW BAR -->
        <div class="mm-workflow-bar mm-top-commandbar no-print">
          <div class="mm-wf-brand">
            <div class="mm-wf-icon">${uiIcon('fileSpreadsheet', 18)}</div>
            <div class="mm-wf-titles">
              <h2 class="mm-wf-title">Mail Merge (Surat Massal)</h2>
              <p class="mm-wf-subtitle">Buat dan cetak banyak surat otomatis menggunakan data dari Excel/CSV atau SIMDIK.</p>
            </div>
          </div>

          <div class="mm-stepper" role="tablist" aria-label="Tahapan Mail Merge">
            <button type="button" class="mm-step-btn ${step1State}" data-wf-step="1" title="Tahap 1: Data Sumber">
              <span class="mm-step-dot">${step1State === 'is-done' ? uiIcon('check', 12) : '1'}</span>
              <span class="mm-step-label">Data Sumber</span>
            </button>
            <span class="mm-step-line ${step1State === 'is-done' ? 'is-done' : ''}"></span>
            <button type="button" class="mm-step-btn ${step2State}" data-wf-step="2" title="Tahap 2: Pemetaan Field">
              <span class="mm-step-dot">${step2State === 'is-done' ? uiIcon('check', 12) : '2'}</span>
              <span class="mm-step-label">Pemetaan Field</span>
            </button>
            <span class="mm-step-line ${step2State === 'is-done' ? 'is-done' : ''}"></span>
            <button type="button" class="mm-step-btn ${step3State}" data-wf-step="3" title="Tahap 3: Desain Template">
              <span class="mm-step-dot">${step3State === 'is-done' ? uiIcon('check', 12) : '3'}</span>
              <span class="mm-step-label">Desain Template</span>
            </button>
            <span class="mm-step-line ${step4State === 'is-active' ? 'is-done' : ''}"></span>
            <button type="button" class="mm-step-btn ${step4State}" data-wf-step="4" title="Tahap 4: Pratinjau & Cetak">
              <span class="mm-step-dot">4</span>
              <span class="mm-step-label">Pratinjau &amp; Cetak</span>
            </button>
          </div>

          <div class="mm-wf-actions">
            <button type="button" class="mm-btn mm-btn-preview-toggle ${session.rightViewMode === 'preview' ? 'is-active' : ''}" id="mm-btn-quick-preview" title="${session.rightViewMode === 'preview' ? 'Kembali ke Desain Template Master' : 'Lihat Pratinjau Hasil Penggabungan Per Penerima'}">
              ${uiIcon(session.rightViewMode === 'preview' ? 'fileEdit' : 'eye', 14)}
              <span>${session.rightViewMode === 'preview' ? 'Edit Template' : `Pratinjau Hasil (${units.length})`}</span>
            </button>
            <button type="button" class="mm-btn" id="mm-btn-save-template" title="Simpan template surat aktif ke Gudang Surat (Ctrl+S)">
              ${uiIcon('save', 14)} <span>Simpan Template</span>
            </button>
            <button type="button" class="mm-btn" id="mm-btn-open-template" title="Buka template dari Gudang Surat, Word Pro, atau Lembar Kerja">
              ${uiIcon('folderOpen', 14)} <span>Buka Template</span>
            </button>
            <div class="mm-split-btn-wrap" id="mm-run-split-wrap">
              <button type="button" class="mm-btn mm-btn-primary mm-split-main" id="mm-btn-run-dialog" title="Buka dialog konfigurasi dan jalankan Mail Merge massal">
                ${uiIcon('play', 13)} <span>Jalankan Mail Merge</span>
              </button>
              <button type="button" class="mm-btn mm-btn-primary mm-split-caret" id="mm-btn-run-caret" aria-haspopup="true" aria-expanded="false" aria-label="Menu ekspor cepat Mail Merge" title="Opsi ekspor cepat">
                ${uiIcon('chevronDown', 13)}
              </button>
              <div class="mm-dropdown-menu hidden" id="mm-run-dropdown" role="menu">
                <div class="mm-dd-header">Ekspor Massal (${units.length} Surat Aktif)</div>
                <button type="button" class="mm-dd-item is-primary" id="mm-btn-export-combined-docx">
                  ${uiIcon('download', 14)} <span>Unduh 1 File Word (.docx)</span>
                  <span class="mm-dd-item-meta">${units.length} surat</span>
                </button>
                <button type="button" class="mm-dd-item" id="mm-btn-export-zip">
                  ${uiIcon('packageZip', 14)} <span>Unduh ZIP (.docx Terpisah)</span>
                  <span class="mm-dd-item-meta">.zip</span>
                </button>
                <button type="button" class="mm-dd-item" id="mm-btn-export-pdf">
                  ${uiIcon('filePdf', 14)} <span>Unduh 1 File PDF Gabungan</span>
                  <span class="mm-dd-item-meta">.pdf</span>
                </button>
                <button type="button" class="mm-dd-item" id="mm-btn-export-zip-pdf">
                  ${uiIcon('packageZip', 14)} <span>Unduh ZIP (.pdf Terpisah)</span>
                  <span class="mm-dd-item-meta">.zip</span>
                </button>
                <button type="button" class="mm-dd-item" id="mm-btn-print-all">
                  ${uiIcon('printer', 14)} <span>Cetak Langsung (1 Hal/Siswa)</span>
                </button>
                <div class="mm-dd-sep"></div>
                <div class="mm-dd-header">Pengesahan &amp; Arsip</div>
                <button type="button" class="mm-dd-item" id="mm-btn-sahkan">
                  ${uiIcon('qrCode', 14)} <span>Sahkan Batch &amp; Buat QR Unik</span>
                </button>
                <button type="button" class="mm-dd-item" id="mm-btn-save-outgoing">
                  ${uiIcon('sendOut', 14)} <span>Simpan ke Surat Keluar</span>
                </button>
                <button type="button" class="mm-dd-item" id="mm-btn-open-wordpro">
                  ${uiIcon('externalLink', 14)} <span>Buka Surat Aktif di Word Pro</span>
                </button>
              </div>
            </div>
          </div>
        </div>

        <!-- 2. THREE-PANEL ADAPTIVE STAGE -->
        <div class="mm-stage">
          <!-- Collapsed Left Rail -->
          <div class="mm-left-collapsed-rail no-print ${uiPrefs.leftCollapsed ? '' : 'hidden'}" id="mm-left-collapsed-rail">
            <button type="button" class="mm-btn mm-btn-icon" id="mm-btn-expand-left" title="Buka Sidebar Data Workspace" aria-label="Buka Sidebar Data Workspace">
              ${uiIcon('panelLeftOpen', 16)}
            </button>
            <button type="button" class="mm-btn mm-btn-icon" data-quick-open-left="source" title="Data Sumber" aria-label="Data Sumber">
              ${uiIcon('database', 15)}
            </button>
            <button type="button" class="mm-btn mm-btn-icon" data-quick-open-left="mapping" title="Pemetaan Field" aria-label="Pemetaan Field">
              ${uiIcon('braces', 15)}
            </button>
            <button type="button" class="mm-btn mm-btn-icon" data-quick-open-left="recipients" title="Daftar Penerima" aria-label="Daftar Penerima">
              ${uiIcon('users', 15)}
            </button>
          </div>

          <!-- LEFT PANEL: DATA WORKSPACE SIDEBAR -->
          <aside class="mm-left-sidebar no-print ${uiPrefs.leftCollapsed ? 'hidden' : ''}" id="mm-left-sidebar" style="width:${uiPrefs.leftWidth}px;flex-basis:${uiPrefs.leftWidth}px;">
            <div class="mm-left-sidebar-head">
              <div class="mm-left-sidebar-tabs">
                <button type="button" class="mm-left-mode-tab ${session.leftSubTab === 'all' ? 'is-active' : ''}" data-left-tab="all">Semua</button>
                <button type="button" class="mm-left-mode-tab ${session.leftSubTab === 'source' ? 'is-active' : ''}" data-left-tab="source">Data</button>
                <button type="button" class="mm-left-mode-tab ${session.leftSubTab === 'mapping' ? 'is-active' : ''}" data-left-tab="mapping">Field</button>
                <button type="button" class="mm-left-mode-tab ${session.leftSubTab === 'recipients' ? 'is-active' : ''}" data-left-tab="recipients">Penerima</button>
              </div>
              <button type="button" class="mm-btn mm-btn-xs mm-btn-icon" id="mm-btn-collapse-left" title="Ciutkan Sidebar Kiri" aria-label="Ciutkan Sidebar Kiri">
                ${uiIcon('panelLeftClose', 14)}
              </button>
            </div>

            <div class="mm-left-scroll">
              <!-- SECTION 1: DATA SUMBER -->
              ${showSecSource ? `
                <section class="mm-side-section ${session.collapsedSections.source ? 'is-collapsed' : ''}" id="mm-sec-source">
                  <div class="mm-side-sec-head" data-toggle-sec="source">
                    <div class="mm-side-sec-title-wrap">
                      <span class="mm-sec-num ${sheet.records.length > 0 ? '' : 'is-warn'}">1</span>
                      <span class="mm-sec-title">Data Sumber</span>
                    </div>
                    <span class="mm-sec-badge ${quality.ok ? '' : 'is-warn'}">
                      ${quality.ok ? 'Valid' : `${quality.issueCount} catatan`}
                    </span>
                  </div>
                  <div class="mm-side-sec-body">
                    <div class="mm-file-summary-box" id="mm-dropzone" title="Seret & lepaskan file Excel (.xlsx/.csv) ke sini">
                      <div class="mm-file-xls-badge ${session.sourceType === 'simdik' ? 'is-simdik' : ''}">
                        ${uiIcon(session.sourceType === 'simdik' ? 'school' : 'fileSpreadsheet', 16)}
                      </div>
                      <div class="mm-file-meta">
                        <div class="mm-file-name" title="${esc(session.fileName)}">${esc(session.fileName)}</div>
                        <div class="mm-file-sub">${session.sheets.length > 1 ? `${session.sheets.length} sheet &bull; ` : ''}${headers.length} kolom &bull; ${sheet.records.length} baris</div>
                      </div>
                      <button type="button" class="mm-file-status-dot ${quality.ok ? '' : 'is-warn'}" id="mm-btn-open-diag" title="${quality.ok ? 'Dataset valid dan siap digabungkan' : `${quality.issueCount} catatan validasi — klik untuk melihat detail`}" style="border:0;cursor:pointer;">
                        ${uiIcon(quality.ok ? 'check' : 'alertTriangle', 11)}
                      </button>
                    </div>

                    ${session.sheets.length > 1 ? `
                      <div class="mm-sheet-select-row">
                        <span>Sheet:</span>
                        <select id="mm-select-sheet" class="mm-select" style="height:25px;font-size:11px;flex:1;min-width:0;">
                          ${session.sheets.map(s => `<option value="${esc(s.name)}" ${s.name === sheet.name ? 'selected' : ''}>${esc(s.name)} (${s.records.length})</option>`).join('')}
                        </select>
                        <button type="button" class="mm-btn mm-btn-xs" id="mm-btn-preview-sheets" title="Pratinjau isi seluruh sheet &amp; pilih sheet aktif">${uiIcon('eye', 11)} <span>Sheet</span></button>
                      </div>
                    ` : ''}

                    <div class="mm-file-actions-row">
                      <label class="mm-btn mm-btn-sm" style="cursor:pointer;" title="Unggah file Excel (.xlsx, .xls) atau CSV">
                        ${uiIcon('upload', 13)} <span>Ganti File</span>
                        <input type="file" id="mm-file-input" accept=".xlsx,.xls,.csv,.tsv,.txt,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv" class="hidden" />
                      </label>
                      <button type="button" class="mm-btn mm-btn-sm" id="mm-btn-view-full-data" title="Lihat seluruh kolom & baris data pada tabel besar">
                        ${uiIcon('spreadsheet', 13)} <span>Lihat Data</span>
                      </button>
                      <button type="button" class="mm-btn mm-btn-sm mm-btn-icon" id="mm-btn-source-more" title="Sumber data lainnya (SIMDIK, Paste, Contoh, Hapus)" aria-label="Sumber data lainnya">
                        ${uiIcon('moreVertical', 14)}
                      </button>
                      <div class="mm-dropdown-menu hidden" id="mm-source-dropdown">
                        <button type="button" class="mm-dd-item is-primary" id="mm-dd-simdik">${uiIcon('school', 14)} <span>Tarik Siswa SIMDIK (Live)</span></button>
                        <button type="button" class="mm-dd-item" id="mm-dd-paste">${uiIcon('clipboardPaste', 14)} <span>Tempel Data dari Excel</span></button>
                        <div class="mm-dd-sep"></div>
                        <button type="button" class="mm-dd-item" id="mm-dd-load-sample">${uiIcon('database', 14)} <span>Muat Contoh Tagihan</span></button>
                        <button type="button" class="mm-dd-item" id="mm-dd-dl-sample">${uiIcon('download', 14)} <span>Unduh File Contoh .xlsx</span></button>
                        <button type="button" class="mm-dd-item" id="mm-dd-refresh-data">${uiIcon('refresh', 14)} <span>Validasi &amp; Segarkan</span></button>
                        <div class="mm-dd-sep"></div>
                        <button type="button" class="mm-dd-item is-danger" id="mm-dd-clear-data">${uiIcon('trash', 14)} <span>Hapus Data Sumber</span></button>
                      </div>
                    </div>
                  </div>
                </section>
              ` : ''}

              <!-- SECTION 2: PEMETAAN FIELD (VARIABEL) -->
              ${showSecMapping ? `
                <section class="mm-side-section ${session.collapsedSections.mapping ? 'is-collapsed' : ''}" id="mm-sec-mapping">
                  <div class="mm-side-sec-head" data-toggle-sec="mapping">
                    <div class="mm-side-sec-title-wrap">
                      <span class="mm-sec-num ${validation.isComplete ? '' : 'is-warn'}">2</span>
                      <span class="mm-sec-title">Pemetaan Field (Variabel)</span>
                    </div>
                    <span class="mm-sec-badge ${validation.isComplete ? '' : 'is-warn'}">
                      ${validation.isComplete ? `${validation.activeMappingsCount} field aktif` : `${validation.unmappedPlaceholders.length} belum`}
                    </span>
                  </div>
                  <div class="mm-side-sec-body">
                    <p class="mm-sec-hint">Hubungkan kolom data dengan variabel di dokumen. Klik variabel untuk menyisipkan ke kanvas.</p>
                    <div class="mm-map-list">
                      ${session.fieldMappings.slice(0, session.leftSubTab === 'mapping' ? 50 : 6).map(m => {
                        const isUnmapped = !m.column || !headers.includes(m.column);
                        return `
                          <div class="mm-map-row">
                            <button type="button" class="mm-map-token ${isUnmapped ? 'is-unmapped' : ''}" draggable="true" data-insert-tok="{{${esc(m.placeholder)}}}" title="Klik atau seret {{${esc(m.placeholder)}}} ke dokumen">
                              ${uiIcon('database', 11)} <span>{{${esc(m.placeholder)}}}</span>
                            </button>
                            <select class="mm-select mm-map-select ${isUnmapped ? 'is-unmapped' : ''}" data-map-ph="${esc(m.placeholder)}" aria-label="Kolom untuk ${esc(m.placeholder)}">
                              <option value="">-- Pilih Kolom --</option>
                              ${headers.map(h => `<option value="${esc(h)}" ${m.column === h ? 'selected' : ''}>${esc(h)}</option>`).join('')}
                            </select>
                          </div>
                        `;
                      }).join('')}
                    </div>
                    <div class="mm-map-footer-row">
                      <button type="button" class="mm-btn mm-btn-sm" id="mm-btn-manage-fields" style="flex:1;" title="Buka pengelola pemetaan field lengkap di panel kanan">
                        ${uiIcon('settings', 13)} <span>Kelola Field</span>
                      </button>
                      <button type="button" class="mm-btn mm-btn-sm mm-btn-icon" id="mm-btn-quick-automap" title="Auto-mapping seluruh variabel ke kolom Excel" aria-label="Auto-mapping field">
                        ${uiIcon('wand', 13)}
                      </button>
                      <button type="button" class="mm-btn mm-btn-sm mm-btn-icon" id="mm-btn-quick-aimap" title="Pemetaan placeholder cerdas dengan AI" aria-label="AI Mapping">
                        ${uiIcon('sparkle', 13)}
                      </button>
                    </div>
                  </div>
                </section>
              ` : ''}

              <!-- SECTION 3: DAFTAR PENERIMA (PREVIEW DATA) -->
              ${showSecRecipients ? `
                <section class="mm-side-section is-recipients-flex ${session.collapsedSections.recipients ? 'is-collapsed' : ''}" id="mm-sec-recipients">
                  <div class="mm-side-sec-head" data-toggle-sec="recipients">
                    <div class="mm-side-sec-title-wrap">
                      <span class="mm-sec-num">3</span>
                      <span class="mm-sec-title">Daftar Penerima (Preview Data)</span>
                    </div>
                    <span class="mm-sec-badge">${sheet.records.length} data</span>
                  </div>
                  <div class="mm-side-sec-body">
                    <div class="mm-search-wrap">
                      ${uiIcon('search', 13)}
                      <input type="search" id="mm-search-rows" class="mm-input mm-search-input" value="${esc(session.rowSearchQuery)}" placeholder="Cari nama siswa, NIS, atau kelas..." />
                    </div>

                    <div class="mm-recipient-table-wrap" style="${session.leftSubTab === 'recipients' ? 'max-height:460px;' : ''}">
                      <table class="mm-recipient-table">
                        <thead>
                          <tr>
                            <th style="width:24px;text-align:center;">
                              <input type="checkbox" id="mm-chk-master-all" ${selectedRowsCount > 0 && selectedRowsCount === sheet.records.length ? 'checked' : ''} title="Pilih / Batalkan semua" />
                            </th>
                            <th style="width:28px;">No</th>
                            ${previewCols.map(c => `<th title="${esc(c)}">${esc(c.replace(/_/g, ' '))}</th>`).join('')}
                          </tr>
                        </thead>
                        <tbody>
                          ${filteredRows.length === 0 ? `
                            <tr><td colspan="${previewCols.length + 2}" style="text-align:center;padding:16px;color:#64748B;">Tidak ada baris yang cocok.</td></tr>
                          ` : filteredRows.slice(0, 120).map((row, idx) => {
                            const isSelectedPreview = session.rightViewMode === 'preview' && idx === session.previewIndex;
                            return `
                              <tr class="${row._included === false ? 'is-unchecked' : ''} ${isSelectedPreview ? 'is-active-row' : ''}" data-rec-idx="${idx}" data-rowid="${esc(row._rowId)}">
                                <td style="text-align:center;" onclick="event.stopPropagation()">
                                  <input type="checkbox" class="mm-row-chk" data-rowid="${esc(row._rowId)}" ${row._included !== false ? 'checked' : ''} />
                                </td>
                                <td style="color:#64748B;">${row._rowNum || (idx + 1)}</td>
                                ${previewCols.map(c => `<td title="${esc(row[c] ?? '')}">${esc(row[c] ?? '')}</td>`).join('')}
                              </tr>
                            `;
                          }).join('')}
                        </tbody>
                      </table>
                    </div>

                    <div class="mm-recipient-footer">
                      <span class="mm-recipient-count-text" id="mm-selected-count-label">${selectedRowsCount} dipilih</span>
                      <div class="mm-recipient-footer-btns">
                        <button type="button" class="mm-btn mm-btn-xs" id="mm-btn-check-all" title="Pilih semua baris yang tampil">${uiIcon('checkSquare', 11)} <span>Semua</span></button>
                        <button type="button" class="mm-btn mm-btn-xs" id="mm-btn-uncheck-all" title="Batalkan pilihan baris yang tampil">${uiIcon('x', 11)} <span>Batal</span></button>
                        <button type="button" class="mm-btn mm-btn-xs ${(session.filterClass || session.filterUnit || session.sortByCol) ? 'mm-btn-soft-primary' : ''}" id="mm-btn-filter-pop" title="Filter Kelas/Unit & Urutkan data">
                          ${uiIcon('filter', 11)} <span>Filter</span>
                        </button>
                        <div class="mm-dropdown-menu hidden" id="mm-filter-dropdown" style="bottom:calc(100% + 4px);top:auto;min-width:230px;padding:10px;gap:8px;">
                          <div class="mm-insp-label">Filter &amp; Urutkan Penerima</div>
                          ${distinctClasses.length > 0 ? `
                            <div>
                              <label class="mm-field-label">Kelas / Rombel</label>
                              <select id="mm-flt-class" class="mm-select">
                                <option value="">Semua Kelas</option>
                                ${distinctClasses.map(c => `<option value="${esc(c)}" ${session.filterClass === c ? 'selected' : ''}>${esc(c)}</option>`).join('')}
                              </select>
                            </div>
                          ` : ''}
                          ${distinctUnits.length > 0 ? `
                            <div>
                              <label class="mm-field-label">Unit Sekolah</label>
                              <select id="mm-flt-unit" class="mm-select">
                                <option value="">Semua Unit</option>
                                ${distinctUnits.map(u => `<option value="${esc(u)}" ${session.filterUnit === u ? 'selected' : ''}>${esc(u)}</option>`).join('')}
                              </select>
                            </div>
                          ` : ''}
                          <div>
                            <label class="mm-field-label">Urutkan Berdasarkan</label>
                            <div class="mm-grid-2">
                              <select id="mm-flt-sort-col" class="mm-select">
                                <option value="">Urutan Asli</option>
                                ${headers.map(h => `<option value="${esc(h)}" ${session.sortByCol === h ? 'selected' : ''}>${esc(h)}</option>`).join('')}
                              </select>
                              <select id="mm-flt-sort-dir" class="mm-select">
                                <option value="asc" ${session.sortDir === 'asc' ? 'selected' : ''}>A → Z</option>
                                <option value="desc" ${session.sortDir === 'desc' ? 'selected' : ''}>Z → A</option>
                              </select>
                            </div>
                          </div>
                          <button type="button" class="mm-btn mm-btn-xs" id="mm-flt-reset">Reset Filter</button>
                        </div>
                      </div>
                    </div>
                  </div>
                </section>
              ` : ''}
            </div>
          </aside>

          <!-- Left Drag Resizer -->
          <div class="mm-resizer mm-left-resizer no-print ${uiPrefs.leftCollapsed ? 'hidden' : ''}" id="mm-left-resizer" title="Seret untuk mengatur lebar sidebar data"></div>

          <!-- CENTER PANEL: MAIN DOCUMENT EDITOR -->
          <section class="mm-center-workspace" aria-label="Editor Dokumen Mail Merge">
            <!-- Mode Tabs Bar -->
            <div class="mm-mode-bar no-print">
              <div class="mm-mode-tabs" role="tablist">
                <button type="button" class="mm-mode-tab ${session.rightViewMode === 'canvas' ? 'is-active' : ''}" data-mm-rmode="canvas" role="tab" aria-selected="${session.rightViewMode === 'canvas'}">
                  ${uiIcon('fileEdit', 14)} <span>Desain Template</span>
                </button>
                <button type="button" class="mm-mode-tab ${session.rightViewMode === 'preview' ? 'is-active' : ''}" data-mm-rmode="preview" role="tab" aria-selected="${session.rightViewMode === 'preview'}">
                  ${uiIcon('eye', 14)} <span>Pratinjau Hasil</span>
                  <span class="mm-mode-tab-pill">${units.length}</span>
                </button>
              </div>
              <div class="mm-mode-bar-right">
                ${session.rightViewMode === 'canvas' ? `
                  <button type="button" class="mm-btn mm-btn-xs mm-btn-icon" id="mm-btn-toggle-ribbon" title="${session.ribbonCollapsed ? 'Tampilkan Toolbar Format' : 'Sembunyikan Toolbar Format'}" aria-label="Toggle Toolbar Format">
                    ${uiIcon(session.ribbonCollapsed ? 'chevronDown' : 'chevronUp', 14)}
                  </button>
                ` : ''}
                <button type="button" class="mm-btn mm-btn-xs mm-btn-icon ${session.focusMode ? 'mm-btn-soft-primary' : ''}" id="mm-btn-focus-mode" title="Mode Fokus (sembunyikan panel samping)" aria-label="Mode Fokus">
                  ${uiIcon('focus', 14)}
                </button>
                <button type="button" class="mm-btn mm-btn-xs mm-btn-icon" id="mm-btn-fullscreen" title="Layar Penuh" aria-label="Layar Penuh">
                  ${uiIcon('maximize', 14)}
                </button>
              </div>
            </div>

            <!-- Compact Contextual Formatting Ribbon (Design Mode Only) -->
            <div class="mm-ribbon no-print ${session.rightViewMode !== 'canvas' || session.ribbonCollapsed ? 'hidden' : ''}" id="mm-ribbon">
              <!-- Clipboard & Undo -->
              <div class="mm-rib-group">
                <button type="button" class="mm-rib-big-btn" id="mm-rib-paste" title="Tempel (Ctrl+V)" aria-label="Tempel">
                  ${uiIcon('clipboardPaste', 17)} <span>Tempel</span>
                </button>
                <div class="mm-rib-stack">
                  <div class="mm-rib-row">
                    <button type="button" class="mm-rib-btn" data-ce-cmd="cut" title="Potong (Ctrl+X)" aria-label="Potong">${uiIcon('scissors', 14)}</button>
                    <button type="button" class="mm-rib-btn" data-ce-cmd="copy" title="Salin (Ctrl+C)" aria-label="Salin">${uiIcon('copy', 14)}</button>
                  </div>
                  <div class="mm-rib-row">
                    <button type="button" class="mm-rib-btn" data-ce-cmd="undo" title="Urungkan (Ctrl+Z)" aria-label="Undo">${uiIcon('undo', 14)}</button>
                    <button type="button" class="mm-rib-btn" data-ce-cmd="redo" title="Ulangi (Ctrl+Y)" aria-label="Redo">${uiIcon('redo', 14)}</button>
                  </div>
                </div>
              </div>

              <!-- Font -->
              <div class="mm-rib-group">
                <div class="mm-rib-stack">
                  <div class="mm-rib-row">
                    <select id="mm-ce-font-family" class="mm-rib-select" style="width:128px;" title="Jenis Huruf Dokumen">
                      ${['Times New Roman', 'Arial', 'Calibri', 'Georgia', 'Tahoma', 'Segoe UI'].map(f =>
                        `<option value="${f}" ${pageSetup.fontFamily === f ? 'selected' : ''}>${f}</option>`
                      ).join('')}
                    </select>
                    <select id="mm-ce-font-size" class="mm-rib-select" style="width:50px;" title="Ukuran Huruf (pt)">
                      ${['8', '9', '10', '11', '12', '13', '14', '16', '18', '20'].map(sz =>
                        `<option value="${sz}" ${String(pageSetup.fontSize) === sz ? 'selected' : ''}>${sz}</option>`
                      ).join('')}
                    </select>
                    <button type="button" class="mm-rib-btn" id="mm-ce-font-inc" title="Perbesar Ukuran Huruf" aria-label="Perbesar Huruf">A<sup>+</sup></button>
                    <button type="button" class="mm-rib-btn" id="mm-ce-font-dec" title="Perkecil Ukuran Huruf" aria-label="Perkecil Huruf">A<sup>-</sup></button>
                  </div>
                  <div class="mm-rib-row">
                    <button type="button" class="mm-rib-btn" data-ce-cmd="bold" title="Tebal (Ctrl+B)" aria-label="Tebal"><strong>B</strong></button>
                    <button type="button" class="mm-rib-btn" data-ce-cmd="italic" title="Miring (Ctrl+I)" aria-label="Miring"><em>I</em></button>
                    <button type="button" class="mm-rib-btn" data-ce-cmd="underline" title="Garis Bawah (Ctrl+U)" aria-label="Garis Bawah"><u>U</u></button>
                    <button type="button" class="mm-rib-btn" data-ce-cmd="strikeThrough" title="Coret" aria-label="Coret"><s>S</s></button>
                    <button type="button" class="mm-rib-btn" data-ce-cmd="subscript" title="Subskrip" aria-label="Subskrip">x<sub>2</sub></button>
                    <button type="button" class="mm-rib-btn" data-ce-cmd="superscript" title="Superskrip" aria-label="Superskrip">x<sup>2</sup></button>
                    <label class="mm-rib-color-wrap" title="Warna Teks">
                      <span style="font-weight:700;font-size:12px;border-bottom:2px solid #DC2626;line-height:1;">A</span>
                      <input type="color" id="mm-ce-forecolor" value="#111827" />
                    </label>
                    <label class="mm-rib-color-wrap" title="Warna Sorotan">
                      <span style="font-size:11px;font-weight:700;background:#FEF08A;padding:0 3px;border-radius:2px;">ab</span>
                      <input type="color" id="mm-ce-hilite" value="#fef08a" />
                    </label>
                    <button type="button" class="mm-rib-btn" data-ce-cmd="removeFormat" title="Bersihkan Format" aria-label="Bersihkan Format">${uiIcon('eraser', 13)}</button>
                  </div>
                </div>
              </div>

              <!-- Paragraph -->
              <div class="mm-rib-group">
                <div class="mm-rib-stack">
                  <div class="mm-rib-row">
                    <button type="button" class="mm-rib-btn" data-ce-cmd="insertUnorderedList" title="Daftar Poin" aria-label="Daftar Poin">${uiIcon('list', 14)}</button>
                    <button type="button" class="mm-rib-btn" data-ce-cmd="insertOrderedList" title="Daftar Bernomor" aria-label="Daftar Bernomor">${uiIcon('hash', 13)}</button>
                    <button type="button" class="mm-rib-btn" data-ce-cmd="outdent" title="Kurangi Indentasi" aria-label="Kurangi Indentasi">${uiIcon('chevronsLeft', 14)}</button>
                    <button type="button" class="mm-rib-btn" data-ce-cmd="indent" title="Tambah Indentasi" aria-label="Tambah Indentasi">${uiIcon('chevronsRight', 14)}</button>
                    <select id="mm-ce-linespacing" class="mm-rib-select" style="width:54px;" title="Spasi Baris">
                      ${['1.0', '1.15', '1.25', '1.5', '1.75', '2.0'].map(sp =>
                        `<option value="${sp}" ${String(pageSetup.lineSpacing) === sp ? 'selected' : ''}>${sp}</option>`
                      ).join('')}
                    </select>
                  </div>
                  <div class="mm-rib-row">
                    <button type="button" class="mm-rib-btn" data-ce-cmd="justifyLeft" title="Rata Kiri" aria-label="Rata Kiri">${uiIcon('alignLeft', 14)}</button>
                    <button type="button" class="mm-rib-btn" data-ce-cmd="justifyCenter" title="Rata Tengah" aria-label="Rata Tengah">${uiIcon('alignCenter', 14)}</button>
                    <button type="button" class="mm-rib-btn" data-ce-cmd="justifyRight" title="Rata Kanan" aria-label="Rata Kanan">${uiIcon('alignRight', 14)}</button>
                    <button type="button" class="mm-rib-btn" data-ce-cmd="justifyFull" title="Rata Kiri-Kanan" aria-label="Rata Kiri-Kanan">${uiIcon('alignJustify', 14)}</button>
                    <button type="button" class="mm-rib-btn" id="mm-ce-add-row" title="Tambah Baris Tabel" aria-label="Tambah Baris Tabel">+Baris</button>
                    <button type="button" class="mm-rib-btn" id="mm-ce-del-row" title="Hapus Baris Tabel" aria-label="Hapus Baris Tabel">-Baris</button>
                  </div>
                </div>
              </div>

              <!-- Insert Actions (Matching Reference!) -->
              <div class="mm-rib-group">
                <button type="button" class="mm-rib-big-btn" id="mm-ce-insert-table" title="Sisipkan Tabel Manual / Dinamis" aria-label="Sisipkan Tabel">
                  ${uiIcon('table', 17)} <span>Tabel</span>
                </button>
                <label class="mm-rib-big-btn" style="cursor:pointer;" title="Sisipkan Gambar ke Dokumen">
                  ${uiIcon('image', 17)} <span>Gambar</span>
                  <input type="file" id="mm-ce-img-input" accept="image/*" class="hidden" />
                </label>
                <button type="button" class="mm-rib-big-btn" id="mm-ce-insert-link" title="Sisipkan Tautan" aria-label="Sisipkan Tautan">
                  ${uiIcon('link', 17)} <span>Tautan</span>
                </button>
                <button type="button" class="mm-rib-big-btn" id="mm-ce-open-sig" title="Atur Tanda Tangan & Pengesahan" aria-label="Tanda Tangan">
                  ${uiIcon('signature', 17)} <span>Tanda Tangan</span>
                </button>
                <button type="button" class="mm-rib-big-btn" id="mm-ce-open-qr" title="Atur QR Code Verifikasi Unik" aria-label="QR Code">
                  ${uiIcon('qrCode', 17)} <span>QR Code</span>
                </button>
                <button type="button" class="mm-rib-big-btn" id="mm-ce-insert-marker" title="Sisipkan Marker Tabel Dinamis [[TABEL_MAIL_MERGE]]" aria-label="Tabel Dinamis">
                  ${uiIcon('layoutGrid', 17)} <span>Tabel Data</span>
                </button>
                <button type="button" class="mm-rib-big-btn" id="mm-ce-add-page" title="Tambah Halaman Baru" aria-label="Tambah Halaman">
                  ${uiIcon('pageBreak', 17)} <span>Halaman</span>
                </button>
              </div>
            </div>

            <!-- Smart Merge Field Bar (Single Horizontal Compact Row — Design Mode) -->
            <div class="mm-field-bar no-print ${session.rightViewMode !== 'canvas' ? 'hidden' : ''}" id="mm-field-bar">
              <span class="mm-field-bar-label">Field Merge:</span>
              <div class="mm-field-chips-track">
                ${quickBarTokens.map(it => `
                  <button type="button" class="mm-field-chip ${it.isCurrency ? 'is-currency' : (it.isSys ? 'is-sys' : '')}" draggable="true" data-insert-tok="{{${esc(it.token)}}}" title="Klik atau seret untuk sisipkan {{${esc(it.token)}}}">
                    {{${esc(it.token)}}}
                  </button>
                `).join('')}
              </div>
              <div class="mm-field-bar-actions">
                <button type="button" class="mm-btn mm-btn-xs" id="mm-btn-all-fields-pop" title="Pilih dari semua field (dikelompokkan per kategori)">
                  ${uiIcon('plus', 12)} <span>Tambah Field</span>
                </button>
                <button type="button" class="mm-btn mm-btn-xs mm-btn-soft-primary" id="mm-btn-bar-aimap" ${session.aiBusy ? 'disabled' : ''} title="Petakan placeholder ke dokumen secara otomatis dengan AI">
                  ${uiIcon(session.aiBusy ? 'loader' : 'sparkle', 12, session.aiBusy ? 'spin-icon' : '')} <span>AI Petakan</span>
                </button>

                <!-- Categorized Searchable Field Picker Popover -->
                <div class="mm-field-picker-pop hidden" id="mm-field-picker-pop">
                  <div style="padding:8px;border-bottom:1px solid #DDE2E8;background:#F8FAFC;">
                    <div class="mm-search-wrap">
                      ${uiIcon('search', 13)}
                      <input type="search" id="mm-fp-search" class="mm-input mm-search-input" placeholder="Cari field merge..." />
                    </div>
                  </div>
                  <div class="mm-fp-body" id="mm-fp-body">
                    ${Object.entries(categorizedFields).filter(([, list]) => list.length > 0).map(([cat, list]) => `
                      <div class="mm-fp-cat" data-fp-cat="${esc(cat)}">
                        <div class="mm-fp-cat-title">${esc(cat)}</div>
                        <div class="mm-fp-chips">
                          ${list.map(it => `
                            <button type="button" class="mm-field-chip ${it.isCurrency ? 'is-currency' : (it.isSys ? 'is-sys' : '')}" data-insert-tok="{{${esc(it.token)}}}" data-fp-label="${esc(it.token.toLowerCase())} ${esc(it.desc.toLowerCase())}" title="${esc(it.desc)}">
                              {{${esc(it.token)}}}
                            </button>
                          `).join('')}
                        </div>
                      </div>
                    `).join('')}
                  </div>
                </div>
              </div>
            </div>

            <!-- Preview Recipient Navigator Bar (Preview Mode Only) -->
            <div class="mm-preview-nav-bar no-print ${session.rightViewMode === 'preview' ? '' : 'hidden'}" id="mm-preview-nav-bar">
              <div class="mm-pnav-group">
                ${session.sheets.length > 1 ? `
                  <select id="mm-select-preview-sheet" class="mm-select mm-pnav-sheet" title="Pilih Sheet Excel untuk pratinjau surat" aria-label="Pilih sheet Excel pratinjau">
                    ${session.sheets.map(s => `<option value="${esc(s.name)}" ${s.name === sheet.name ? 'selected' : ''}>Sheet: ${esc(s.name)} (${s.records.length})</option>`).join('')}
                  </select>
                ` : ''}
                <button type="button" class="mm-btn mm-btn-xs mm-btn-icon" id="mm-btn-first-preview" title="Penerima Pertama" aria-label="Penerima Pertama">${uiIcon('chevronsLeft', 13)}</button>
                <button type="button" class="mm-btn mm-btn-xs mm-btn-icon" id="mm-btn-prev-preview" title="Penerima Sebelumnya" aria-label="Sebelumnya">${uiIcon('chevronLeft', 13)}</button>
                <input type="number" id="mm-preview-jump" class="mm-input mm-pnav-jump" min="1" max="${Math.max(1, units.length)}" value="${units.length > 0 ? session.previewIndex + 1 : 0}" title="Lompat ke nomor penerima" />
                <button type="button" class="mm-btn mm-btn-xs mm-btn-icon" id="mm-btn-next-preview" title="Penerima Berikutnya" aria-label="Berikutnya">${uiIcon('chevronRight', 13)}</button>
                <button type="button" class="mm-btn mm-btn-xs mm-btn-icon" id="mm-btn-last-preview" title="Penerima Terakhir" aria-label="Penerima Terakhir">${uiIcon('chevronsRight', 13)}</button>
                <select id="mm-select-preview-unit" class="mm-select mm-pnav-select" aria-label="Pilih penerima pratinjau"></select>
              </div>
              <div class="mm-pnav-meta" id="mm-preview-meta-badges"></div>
            </div>

            <!-- Horizontal CM Ruler -->
            <div class="mm-canvas-ruler-top no-print ${session.showRulers ? '' : 'hidden'}" id="mm-h-ruler-wrap">
              <div class="word-cm-ruler" id="mm-h-ruler"></div>
            </div>

            <!-- Main Document Paper Canvas Scroll Area -->
            <div class="mm-canvas-scroll" id="mm-canvas-scroll">
              <div class="mm-canvas-frame-row">
                <div class="mm-v-ruler-col no-print ${session.showRulers ? '' : 'hidden'}">
                  <div class="word-cm-vruler" id="mm-v-ruler" title="Penggaris vertikal dokumen (cm) &amp; margin atas-bawah"></div>
                </div>
                <div class="mm-zoom-box" id="mm-zoom-box">
                  <div class="mm-paper-stack" id="mm-paper-stack"></div>
                </div>
              </div>
            </div>

            <!-- Compact Bottom Status Bar (30px) -->
            <div class="mm-status-bar no-print">
              <div class="mm-sb-left">
                <span class="mm-sb-item">Halaman 1 dari ${pagesCount}</span>
                <span class="mm-sb-sep"></span>
                <span class="mm-sb-item">Kata: <strong id="mm-sb-words">${wordsCount}</strong></span>
                <span class="mm-sb-sep"></span>
                <span class="mm-sb-item">Bahasa: Indonesia</span>
                <span class="mm-sb-sep"></span>
                <span class="mm-sb-item" title="${esc(templateLabel)}">Template: <strong>${esc(templateLabel)}</strong></span>
                <span class="mm-sb-sep"></span>
                <span class="mm-sb-item">Penerima: <strong>${selectedRowsCount}/${sheet.records.length}</strong></span>
                <span class="mm-sb-sep"></span>
                <span class="mm-sb-item" style="color:${validation.isComplete ? '#15803D' : '#B45309'};font-weight:600;">
                  ${uiIcon(validation.isComplete ? 'checkCircle' : 'alertTriangle', 12)}
                  <span>${validation.isComplete ? 'Pemetaan Lengkap' : `${validation.unmappedPlaceholders.length} Belum Dipetakan`}</span>
                </span>
                <span class="mm-sb-sep"></span>
                <button type="button" class="mm-sb-btn" id="mm-btn-autorecover" title="Buka AutoRecover &amp; Riwayat Versi Template Mail Merge (IndexedDB)">AutoRecover</button>
              </div>
              <div class="mm-sb-right">
                <button type="button" class="mm-sb-btn ${session.rightViewMode === 'canvas' ? 'is-active' : ''}" data-mm-rmode="canvas" title="Mode Desain Template" aria-label="Mode Desain Template">${uiIcon('fileEdit', 13)}</button>
                <button type="button" class="mm-sb-btn ${session.rightViewMode === 'preview' ? 'is-active' : ''}" data-mm-rmode="preview" title="Mode Pratinjau Hasil" aria-label="Mode Pratinjau Hasil">${uiIcon('eye', 13)}</button>
                <button type="button" class="mm-sb-btn ${session.focusMode ? 'is-active' : ''}" id="mm-sb-focus" title="Mode Fokus" aria-label="Mode Fokus">${uiIcon('focus', 13)}</button>
                <span class="mm-sb-sep"></span>
                <button type="button" class="mm-sb-btn" id="mm-zoom-out" title="Perkecil Zoom" aria-label="Perkecil Zoom">${uiIcon('minus', 12)}</button>
                <input type="range" id="mm-zoom-slider" class="mm-zoom-slider" min="50" max="150" step="5" value="${Math.round((Number(session.canvasZoom) || 0.85) * 100)}" aria-label="Zoom kanvas" />
                <button type="button" class="mm-sb-btn" id="mm-zoom-in" title="Perbesar Zoom" aria-label="Perbesar Zoom">${uiIcon('plus', 12)}</button>
                <button type="button" class="mm-sb-btn" id="mm-zoom-pct-btn" title="Klik untuk reset ke 100%">${Math.round((Number(session.canvasZoom) || 0.85) * 100)}%</button>
                <button type="button" class="mm-sb-btn ${session.zoomMode === 'fit-width' ? 'is-active' : ''}" id="mm-zoom-fit-width" title="Pas Lebar Kertas" aria-label="Pas Lebar">${uiIcon('fitWidth', 13)}</button>
                <button type="button" class="mm-sb-btn ${session.zoomMode === 'fit-page' ? 'is-active' : ''}" id="mm-zoom-fit-page" title="Pas Satu Halaman" aria-label="Pas Halaman">${uiIcon('fitPage', 13)}</button>
                <button type="button" class="mm-sb-btn" id="mm-sb-fullscreen" title="Layar Penuh" aria-label="Layar Penuh">${uiIcon('maximize', 13)}</button>
              </div>
            </div>
          </section>

          <!-- Right Drag Resizer -->
          <div class="mm-resizer mm-right-resizer no-print ${isInspectorOpen ? '' : 'hidden'}" id="mm-right-resizer" title="Seret untuk mengatur lebar inspector"></div>

          <!-- RIGHT CONTEXTUAL INSPECTOR DRAWER (ON-DEMAND, MAX 1 ACTIVE) -->
          <aside class="mm-right-inspector-drawer no-print ${isInspectorOpen ? '' : 'hidden'}" id="mm-right-inspector-drawer" style="width:${uiPrefs.inspectorWidth}px;flex-basis:${uiPrefs.inspectorWidth}px;">
            ${isInspectorOpen ? buildInspectorHtml(sheet, validation, quality, units) : ''}
          </aside>

          <!-- RIGHT COMPACT UTILITY ICON RAIL (ALWAYS VISIBLE LIKE REFERENCE) -->
          <nav class="mm-right-icon-rail no-print" aria-label="Panel Inspector Kontekstual">
            ${[
              { id: 'template', icon: 'layoutTemplate', label: 'Template' },
              { id: 'field', icon: 'braces', label: 'Field', warn: !validation.isComplete },
              { id: 'page', icon: 'doc', label: 'Halaman' },
              { id: 'layout', icon: 'table', label: 'Tata Letak' },
              { id: 'numbering', icon: 'hash', label: 'Nomor' },
              { id: 'signature', icon: 'signature', label: 'TTD & QR' },
              { id: 'ai', icon: 'sparkle', label: 'AI', warn: quality.issueCount > 0 },
              { id: 'settings', icon: 'settings', label: 'Pengaturan' }
            ].map(item => `
              <button type="button" class="mm-rail-btn ${session.activeInspector === item.id ? 'is-active' : ''}" data-rail-insp="${item.id}" title="${item.label}" aria-label="${item.label}" aria-pressed="${session.activeInspector === item.id}">
                ${uiIcon(item.icon, 18)}
                <span>${item.label}</span>
                ${item.warn ? '<i class="mm-rail-dot" aria-hidden="true"></i>' : ''}
              </button>
            `).join('')}
          </nav>
        </div>
      </div>
    `;

    bindWorkspaceEvents(sheet, validation, units);
    renderCenterDocumentStage(sheet, validation);
  };

  /* ========================================================================
     EVENT BINDING
     ======================================================================== */
  const bindWorkspaceEvents = (sheet, validation, units) => {
    const closeAllPopovers = () => {
      container.querySelectorAll('.mm-dropdown-menu, .mm-field-picker-pop').forEach(el => el.classList.add('hidden'));
      container.querySelector('#mm-btn-run-caret')?.setAttribute('aria-expanded', 'false');
    };

    globalOutsideClickHandler = (e) => {
      if (!container.isConnected || !container.querySelector('.mm-workspace')) {
        cleanupGlobalHooks();
        return;
      }
      if (!e.target.closest('#mm-run-split-wrap') && !e.target.closest('.mm-file-actions-row') && !e.target.closest('.mm-recipient-footer-btns') && !e.target.closest('.mm-field-bar-actions')) {
        closeAllPopovers();
      }
    };
    document.addEventListener('click', globalOutsideClickHandler);

    // Drag Resizers
    attachPanelResizer({
      handleEl: container.querySelector('#mm-left-resizer'),
      panelEl: container.querySelector('#mm-left-sidebar'),
      side: 'left',
      minWidth: 260,
      maxWidth: 460,
      storageKey: MM_STORAGE_KEYS.leftWidth,
      onResize: () => {
        if (session.zoomMode !== 'manual') renderCenterDocumentStage(sheet, validation);
      }
    });
    attachPanelResizer({
      handleEl: container.querySelector('#mm-right-resizer'),
      panelEl: container.querySelector('#mm-right-inspector-drawer'),
      side: 'right',
      minWidth: 260,
      maxWidth: 440,
      storageKey: MM_STORAGE_KEYS.inspectorWidth,
      onResize: () => {
        if (session.zoomMode !== 'manual') renderCenterDocumentStage(sheet, validation);
      }
    });

    // Workflow Bar Stepper
    container.querySelectorAll('[data-wf-step]').forEach(btn => {
      btn.addEventListener('click', () => {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        const step = btn.dataset.wfStep;
        if (step === '1') {
          saveMailMergeUiPrefs({ leftCollapsed: false });
          session.leftSubTab = 'all';
          session.collapsedSections.source = false;
          renderFull();
          container.querySelector('#mm-sec-source')?.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
        } else if (step === '2') {
          saveMailMergeUiPrefs({ leftCollapsed: false });
          session.leftSubTab = 'all';
          session.collapsedSections.mapping = false;
          session.activeInspector = 'field';
          saveMailMergeUiPrefs({ activeInspector: 'field' });
          renderFull();
        } else if (step === '3') {
          session.rightViewMode = 'canvas';
          renderFull();
        } else if (step === '4') {
          session.rightViewMode = 'preview';
          renderFull();
        }
      });
    });

    // Workflow Bar Buttons
    container.querySelector('#mm-btn-quick-preview')?.addEventListener('click', () => {
      if (session.rightViewMode === 'canvas') {
        syncMasterPagesFromDom();
        session.rightViewMode = 'preview';
      } else {
        session.rightViewMode = 'canvas';
      }
      renderFull();
    });
    container.querySelector('#mm-btn-save-template')?.addEventListener('click', openSaveTemplateModal);
    if (typeof window !== 'undefined') {
      window.__mmAutoRecoverCtrl?.dispose?.();
      const mmAutoRecoverCtrl = createAutoRecoverController({
        docKey: 'mail-merge-active',
        intervalMs: 30000,
        captureSnapshot: () => {
          if (!container.isConnected) return null;
          if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
          const pages = Array.isArray(session.template?.masterPages) ? session.template.masterPages : [];
          if (pages.length === 0) return null;
          return {
            title: session.template?.letterTitle || session.template?.sourceLabel || 'Template Mail Merge',
            wordCount: countWordsInTemplate(session.template),
            pageCount: pages.length,
            pages: pages.map(p => ({ id: p.id, html: stripEditorPlaceholderSpans(p.html || ''), isManualBreak: Boolean(p.isManualBreak) }))
          };
        }
      });
      window.__mmAutoRecoverCtrl = mmAutoRecoverCtrl;
      container.querySelector('#mm-btn-autorecover')?.addEventListener('click', () => {
        openAutoRecoverModal({
          docKey: 'mail-merge-active',
          docLabel: 'Mail Merge',
          onCaptureNow: () => mmAutoRecoverCtrl.saveNow('manual', true),
          onRestore: (snap) => {
            if (Array.isArray(snap?.pages) && snap.pages.length > 0) {
              session.template.masterMode = 'canvas_html';
              session.template.masterPages = snap.pages;
              session.authorizedBatchKey = '';
              renderFull();
            }
          }
        });
      });
    }
    container.querySelector('#mm-btn-open-template')?.addEventListener('click', openTemplatePickerModal);
    container.querySelector('#mm-btn-run-dialog')?.addEventListener('click', openOutputConfigModal);
    container.querySelector('#mm-btn-run-caret')?.addEventListener('click', (e) => {
      e.stopPropagation();
      const dd = container.querySelector('#mm-run-dropdown');
      const willOpen = dd?.classList.contains('hidden');
      closeAllPopovers();
      if (willOpen && dd) {
        dd.classList.remove('hidden');
        container.querySelector('#mm-btn-run-caret')?.setAttribute('aria-expanded', 'true');
      }
    });

    // Batch Export & Cloud Menu Items (IDs preserved for Global Header hooks!)
    container.querySelector('#mm-btn-export-combined-docx')?.addEventListener('click', () => { closeAllPopovers(); runExportCombinedDocx(); });
    container.querySelector('#mm-btn-export-zip')?.addEventListener('click', () => { closeAllPopovers(); runExportZipDocx(); });
    container.querySelector('#mm-btn-export-pdf')?.addEventListener('click', () => { closeAllPopovers(); runExportPdf(); });
    container.querySelector('#mm-btn-export-zip-pdf')?.addEventListener('click', () => { closeAllPopovers(); runExportZipPdf(); });
    container.querySelector('#mm-btn-print-all')?.addEventListener('click', () => { closeAllPopovers(); runPrintAll(); });
    container.querySelector('#mm-btn-sahkan')?.addEventListener('click', () => { closeAllPopovers(); runAuthorizeBatch(); });
    container.querySelector('#mm-btn-save-outgoing')?.addEventListener('click', () => { closeAllPopovers(); runSaveToOutgoing(); });
    container.querySelector('#mm-btn-open-wordpro')?.addEventListener('click', () => { closeAllPopovers(); runOpenInWordPro(); });

    // Left Sidebar Collapse / Expand & Sub-tabs
    container.querySelector('#mm-btn-collapse-left')?.addEventListener('click', () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      saveMailMergeUiPrefs({ leftCollapsed: true });
      renderFull();
    });
    container.querySelector('#mm-btn-expand-left')?.addEventListener('click', () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      saveMailMergeUiPrefs({ leftCollapsed: false });
      renderFull();
    });
    container.querySelectorAll('[data-quick-open-left]').forEach(btn => {
      btn.addEventListener('click', () => {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        saveMailMergeUiPrefs({ leftCollapsed: false });
        session.leftSubTab = btn.dataset.quickOpenLeft;
        renderFull();
      });
    });
    container.querySelectorAll('[data-left-tab]').forEach(btn => {
      btn.addEventListener('click', () => {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        session.leftSubTab = btn.dataset.leftTab;
        renderFull();
      });
    });
    container.querySelectorAll('[data-toggle-sec]').forEach(head => {
      head.addEventListener('click', () => {
        const key = head.dataset.toggleSec;
        session.collapsedSections[key] = !session.collapsedSections[key];
        head.closest('.mm-side-section')?.classList.toggle('is-collapsed', session.collapsedSections[key]);
      });
    });

    // Section 1: Data Source Actions
    const handleSpreadsheetFile = async (file) => {
      if (!file) return;
      try {
        const { parsed } = await runParseSpreadsheetInWorker({ file, fileName: file.name });
        applyNewSpreadsheet(parsed, { autoAnalyze: true });
        const loaded = getActiveSheet(session);
        const sheetTotal = Array.isArray(parsed?.sheets) ? parsed.sheets.length : 1;
        if (sheetTotal > 1) {
          showToast(
            `File "${file.name}" terbaca (${sheetTotal} sheet terdeteksi). Sheet aktif: "${loaded.name}" (${loaded.records.length} baris). Klik "Lihat Data" untuk pratinjau sheet lain.`,
            'success'
          );
        } else {
          showToast(`File "${file.name}" terbaca (${loaded.records.length} baris, ${loaded.headers.length} kolom).`, 'success');
        }
        renderFull();
      } catch (err) {
        showToast(err.message || 'Gagal membaca file Excel/CSV.', 'error');
      }
    };

    container.querySelector('#mm-file-input')?.addEventListener('change', (e) => {
      const f = e.target.files?.[0];
      if (f) handleSpreadsheetFile(f);
    });
    const dropzone = container.querySelector('#mm-dropzone');
    if (dropzone) {
      dropzone.addEventListener('dragover', (e) => { e.preventDefault(); dropzone.classList.add('is-dragover'); });
      dropzone.addEventListener('dragleave', () => dropzone.classList.remove('is-dragover'));
      dropzone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropzone.classList.remove('is-dragover');
        const f = e.dataTransfer?.files?.[0];
        if (f) handleSpreadsheetFile(f);
      });
    }

    container.querySelector('#mm-btn-open-diag')?.addEventListener('click', () => {
      session.activeInspector = 'ai';
      saveMailMergeUiPrefs({ activeInspector: 'ai' });
      renderFull();
    });
    container.querySelector('#mm-btn-view-full-data')?.addEventListener('click', openFullDataGridModal);
    container.querySelector('#mm-btn-preview-sheets')?.addEventListener('click', openFullDataGridModal);
    container.querySelector('#mm-btn-source-more')?.addEventListener('click', (e) => {
      e.stopPropagation();
      const dd = container.querySelector('#mm-source-dropdown');
      const willOpen = dd?.classList.contains('hidden');
      closeAllPopovers();
      if (willOpen && dd) dd.classList.remove('hidden');
    });
    container.querySelector('#mm-dd-simdik')?.addEventListener('click', () => { closeAllPopovers(); openSimdikSyncModal(); });
    container.querySelector('#mm-dd-paste')?.addEventListener('click', () => { closeAllPopovers(); openPasteDataModal(); });
    container.querySelector('#mm-dd-load-sample')?.addEventListener('click', () => {
      closeAllPopovers();
      const sampleRecords = SAMPLE_TAGIHAN_ROWS.map((row, idx) => ({
        _rowId: `sample_${idx + 1}`,
        _rowNum: idx + 1,
        _included: true,
        ...row
      }));
      applyNewSpreadsheet({
        sourceType: 'sample',
        fileName: 'Data_Tagihan_Siswa.xlsx',
        activeSheetName: 'Tagihan_Keuangan',
        sheets: [{ name: 'Tagihan_Keuangan', headers: Object.keys(SAMPLE_TAGIHAN_ROWS[0]), records: sampleRecords }]
      }, { autoAnalyze: false });
      showToast('Data contoh Tagihan Siswa dimuat.', 'success');
      renderFull();
    });
    container.querySelector('#mm-dd-dl-sample')?.addEventListener('click', async () => {
      closeAllPopovers();
      try {
        const bytes = await buildSampleXlsxBytes(SAMPLE_TAGIHAN_ROWS, 'blob');
        downloadFile(bytes, 'Contoh_MailMerge_Tagihan_Siswa.xlsx');
        showToast('File contoh .xlsx berhasil diunduh.', 'success');
      } catch (err) {
        showToast(`Gagal membuat file contoh: ${err.message}`, 'error');
      }
    });
    container.querySelector('#mm-dd-refresh-data')?.addEventListener('click', () => {
      closeAllPopovers();
      session.fieldMappings = syncFieldMappings(session.fieldMappings, session.template, sheet.headers || []);
      showToast('Data dan pemetaan field disegarkan.', 'info');
      renderFull();
    });
    container.querySelector('#mm-dd-clear-data')?.addEventListener('click', () => {
      closeAllPopovers();
      if (!confirm('Hapus seluruh data penerima dari sesi Mail Merge saat ini?')) return;
      applyNewSpreadsheet({
        sourceType: 'empty',
        fileName: 'Belum_Ada_Data.xlsx',
        activeSheetName: 'Sheet1',
        sheets: [{ name: 'Sheet1', headers: [], records: [] }]
      }, { autoAnalyze: false });
      showToast('Data sumber Mail Merge telah dikosongkan.', 'info');
      renderFull();
    });

    container.querySelector('#mm-select-sheet')?.addEventListener('change', (e) => {
      if (switchActiveSpreadsheetSheet(e.target.value)) {
        const loaded = getActiveSheet(session);
        showToast(`Sheet aktif diganti ke "${loaded.name}" (${loaded.records.length} baris).`, 'info');
        renderFull();
      }
    });
    container.querySelector('#mm-select-preview-sheet')?.addEventListener('change', (e) => {
      if (switchActiveSpreadsheetSheet(e.target.value, { switchToPreview: true })) {
        const loaded = getActiveSheet(session);
        showToast(`Menampilkan pratinjau sheet "${loaded.name}" (${loaded.records.length} baris).`, 'info');
        renderFull();
      }
    });

    // Section 2 & Inspector: Field Mapping Select + Insert Token + Drag Start
    container.querySelectorAll('[data-map-ph]').forEach(sel => {
      sel.addEventListener('change', () => {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        const ph = sel.dataset.mapPh;
        const item = session.fieldMappings.find(m => m.placeholder === ph);
        if (item) item.column = sel.value;
        session.authorizedBatchKey = '';
        renderFull();
      });
    });

    container.querySelectorAll('[data-insert-tok]').forEach(chip => {
      chip.addEventListener('mousedown', e => e.preventDefault());
      chip.addEventListener('click', () => {
        closeAllPopovers();
        insertTokenAtCursor(chip.dataset.insertTok);
      });
      chip.addEventListener('dragstart', (e) => {
        e.dataTransfer?.setData('text/x-mm-token', chip.dataset.insertTok);
      });
    });

    container.querySelector('#mm-btn-manage-fields')?.addEventListener('click', () => {
      session.activeInspector = 'field';
      saveMailMergeUiPrefs({ activeInspector: 'field' });
      renderFull();
    });
    container.querySelector('#mm-btn-quick-automap')?.addEventListener('click', () => {
      session.fieldMappings = autoMapAllFields(session.fieldMappings, sheet.headers || []);
      showToast('Auto-mapping selesai dijalankan.', 'success');
      renderFull();
    });
    container.querySelector('#mm-btn-quick-aimap')?.addEventListener('click', runAiMapPlaceholders);
    container.querySelector('#mm-btn-bar-aimap')?.addEventListener('click', runAiMapPlaceholders);

    // Section 3: Recipients Grid
    const searchInput = container.querySelector('#mm-search-rows');
    searchInput?.addEventListener('input', (e) => {
      session.rowSearchQuery = e.target.value;
      const pos = e.target.selectionStart || 0;
      renderFull();
      const nextInp = container.querySelector('#mm-search-rows');
      if (nextInp) { nextInp.focus(); nextInp.setSelectionRange(pos, pos); }
    });

    container.querySelector('#mm-chk-master-all')?.addEventListener('change', (e) => {
      getFilteredRecords(sheet).forEach(r => { r._included = e.target.checked; });
      renderFull();
    });
    container.querySelector('#mm-btn-check-all')?.addEventListener('click', () => {
      getFilteredRecords(sheet).forEach(r => { r._included = true; });
      renderFull();
    });
    container.querySelector('#mm-btn-uncheck-all')?.addEventListener('click', () => {
      getFilteredRecords(sheet).forEach(r => { r._included = false; });
      renderFull();
    });
    container.querySelectorAll('.mm-row-chk').forEach(chk => {
      chk.addEventListener('change', () => {
        const target = sheet.records.find(r => r._rowId === chk.dataset.rowid);
        if (target) target._included = chk.checked;
        chk.closest('tr')?.classList.toggle('is-unchecked', !chk.checked);
        const cnt = sheet.records.filter(r => r._included !== false).length;
        const lbl = container.querySelector('#mm-selected-count-label');
        if (lbl) lbl.textContent = `${cnt} dipilih`;
        if (session.rightViewMode === 'preview') renderCenterDocumentStage(sheet, validation);
      });
    });
    container.querySelectorAll('.mm-recipient-table tbody tr[data-rec-idx]').forEach(tr => {
      tr.addEventListener('click', () => {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        const rowId = tr.dataset.rowid;
        const activeList = buildRecipientUnits(getAliasedRecords(session, sheet), session.template);
        const foundIdx = activeList.findIndex(u => u.primaryRow?._rowId === rowId || u.rows?.some(r => r._rowId === rowId));
        if (foundIdx >= 0) session.previewIndex = foundIdx;
        session.rightViewMode = 'preview';
        renderFull();
      });
    });

    // Filter Popover
    container.querySelector('#mm-btn-filter-pop')?.addEventListener('click', (e) => {
      e.stopPropagation();
      const dd = container.querySelector('#mm-filter-dropdown');
      const willOpen = dd?.classList.contains('hidden');
      closeAllPopovers();
      if (willOpen && dd) dd.classList.remove('hidden');
    });
    container.querySelector('#mm-flt-class')?.addEventListener('change', (e) => { session.filterClass = e.target.value; renderFull(); });
    container.querySelector('#mm-flt-unit')?.addEventListener('change', (e) => { session.filterUnit = e.target.value; renderFull(); });
    container.querySelector('#mm-flt-sort-col')?.addEventListener('change', (e) => { session.sortByCol = e.target.value; renderFull(); });
    container.querySelector('#mm-flt-sort-dir')?.addEventListener('change', (e) => { session.sortDir = e.target.value; renderFull(); });
    container.querySelector('#mm-flt-reset')?.addEventListener('click', () => {
      session.filterClass = '';
      session.filterUnit = '';
      session.sortByCol = '';
      session.sortDir = 'asc';
      renderFull();
    });

    // Mode Tabs (Desain Template | Pratinjau Hasil) & Focus/Fullscreen/Ribbon
    container.querySelectorAll('[data-mm-rmode]').forEach(btn => {
      btn.addEventListener('click', () => {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        session.rightViewMode = btn.dataset.mmRmode;
        renderFull();
      });
    });
    container.querySelector('#mm-btn-toggle-ribbon')?.addEventListener('click', () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      session.ribbonCollapsed = !session.ribbonCollapsed;
      saveMailMergeUiPrefs({ ribbonCollapsed: session.ribbonCollapsed });
      renderFull();
    });
    const toggleFocus = () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      session.focusMode = !session.focusMode;
      renderFull();
    };
    container.querySelector('#mm-btn-focus-mode')?.addEventListener('click', toggleFocus);
    container.querySelector('#mm-sb-focus')?.addEventListener('click', toggleFocus);
    container.querySelector('#mm-btn-fullscreen')?.addEventListener('click', toggleAppFullscreen);
    container.querySelector('#mm-sb-fullscreen')?.addEventListener('click', toggleAppFullscreen);

    // Compact Ribbon Formatting Commands
    container.querySelectorAll('[data-ce-cmd]').forEach(btn => {
      btn.addEventListener('mousedown', e => e.preventDefault());
      btn.addEventListener('click', () => {
        restoreSelectionAndFocus();
        try { document.execCommand(btn.dataset.ceCmd, false, null); } catch {}
        syncMasterPagesFromDom();
      });
    });
    container.querySelector('#mm-rib-paste')?.addEventListener('click', async () => {
      restoreSelectionAndFocus();
      try {
        const text = await navigator.clipboard.readText();
        if (text) document.execCommand('insertText', false, text);
        syncMasterPagesFromDom();
      } catch {
        showToast('Gunakan Ctrl+V untuk menempel teks langsung di kanvas.', 'info');
      }
    });
    container.querySelector('#mm-ce-font-family')?.addEventListener('change', (e) => {
      syncMasterPagesFromDom();
      session.template.pageSetup.fontFamily = e.target.value;
      session.template.fontFamily = e.target.value;
      renderCenterDocumentStage(sheet, validation);
    });
    container.querySelector('#mm-ce-font-size')?.addEventListener('change', (e) => {
      syncMasterPagesFromDom();
      session.template.pageSetup.fontSize = e.target.value;
      session.template.fontSize = e.target.value;
      renderCenterDocumentStage(sheet, validation);
    });
    container.querySelector('#mm-ce-font-inc')?.addEventListener('click', () => {
      syncMasterPagesFromDom();
      const cur = Number(session.template.pageSetup.fontSize) || 12;
      session.template.pageSetup.fontSize = String(Math.min(24, cur + 1));
      renderFull();
    });
    container.querySelector('#mm-ce-font-dec')?.addEventListener('click', () => {
      syncMasterPagesFromDom();
      const cur = Number(session.template.pageSetup.fontSize) || 12;
      session.template.pageSetup.fontSize = String(Math.max(8, cur - 1));
      renderFull();
    });
    container.querySelector('#mm-ce-linespacing')?.addEventListener('change', (e) => {
      syncMasterPagesFromDom();
      session.template.pageSetup.lineSpacing = e.target.value;
      renderCenterDocumentStage(sheet, validation);
    });
    container.querySelector('#mm-ce-forecolor')?.addEventListener('input', (e) => {
      restoreSelectionAndFocus();
      try { document.execCommand('foreColor', false, e.target.value); } catch {}
      syncMasterPagesFromDom();
    });
    container.querySelector('#mm-ce-hilite')?.addEventListener('input', (e) => {
      restoreSelectionAndFocus();
      try { document.execCommand('hiliteColor', false, e.target.value); } catch {}
      syncMasterPagesFromDom();
    });

    // Ribbon Insert Actions
    container.querySelector('#mm-ce-insert-table')?.addEventListener('mousedown', e => e.preventDefault());
    container.querySelector('#mm-ce-insert-table')?.addEventListener('click', () => {
      const sampleTbl = `
        <table class="smart-word-table" data-col-widths="8,58,34">
          <colgroup><col style="width:8%;"><col style="width:58%;"><col style="width:34%;"></colgroup>
          <thead><tr data-header="true"><th style="text-align:center;">No</th><th style="text-align:center;">Uraian / Jenis</th><th style="text-align:center;">Nominal</th></tr></thead>
          <tbody>
            <tr><td style="text-align:center;">1</td><td>Uraian</td><td style="text-align:right;">Rp 0</td></tr>
          </tbody>
        </table><p><br></p>
      `.trim();
      insertHtmlAtCursor(sampleTbl);
    });
    container.querySelector('#mm-ce-img-input')?.addEventListener('change', (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        if (typeof reader.result === 'string') {
          insertHtmlAtCursor(`<img src="${reader.result}" style="max-width:65%;height:auto;" alt="Gambar Dokumen" />`);
          renderCenterDocumentStage(sheet, validation);
        }
      };
      reader.readAsDataURL(file);
    });
    container.querySelector('#mm-ce-insert-link')?.addEventListener('click', () => {
      const url = prompt('Masukkan alamat tautan (URL):', 'https://');
      if (url && /^https?:\/\//i.test(url.trim())) {
        restoreSelectionAndFocus();
        try { document.execCommand('createLink', false, url.trim()); } catch {}
        syncMasterPagesFromDom();
      }
    });
    container.querySelector('#mm-ce-open-sig')?.addEventListener('click', () => {
      session.activeInspector = 'signature';
      saveMailMergeUiPrefs({ activeInspector: 'signature' });
      renderFull();
    });
    container.querySelector('#mm-ce-open-qr')?.addEventListener('click', () => {
      session.activeInspector = 'signature';
      saveMailMergeUiPrefs({ activeInspector: 'signature' });
      renderFull();
    });
    container.querySelector('#mm-ce-insert-marker')?.addEventListener('mousedown', e => e.preventDefault());
    container.querySelector('#mm-ce-insert-marker')?.addEventListener('click', () => {
      insertTokenAtCursor('[[TABEL_MAIL_MERGE]]');
    });
    container.querySelector('#mm-ce-add-page')?.addEventListener('click', () => {
      syncMasterPagesFromDom();
      session.template.masterPages.push({ id: `mm-page-${Date.now()}`, html: '<p><br></p>' });
      renderFull();
    });

    const getSelectedTableRow = () => {
      const sel = window.getSelection();
      let node = sel?.anchorNode || session.lastSavedRange?.startContainer;
      if (node && node.nodeType === 3) node = node.parentNode;
      return node?.closest ? node.closest('tr') : null;
    };
    container.querySelector('#mm-ce-add-row')?.addEventListener('mousedown', e => e.preventDefault());
    container.querySelector('#mm-ce-add-row')?.addEventListener('click', () => {
      restoreSelectionAndFocus();
      const tr = getSelectedTableRow();
      if (!tr) { showToast('Klik di dalam baris tabel terlebih dahulu.', 'warning'); return; }
      const newTr = tr.cloneNode(true);
      newTr.removeAttribute('data-header');
      newTr.querySelectorAll('td,th').forEach(c => {
        const td = document.createElement('td');
        td.innerHTML = '-';
        c.replaceWith(td);
      });
      tr.parentNode?.insertBefore(newTr, tr.nextSibling);
      syncMasterPagesFromDom();
    });
    container.querySelector('#mm-ce-del-row')?.addEventListener('mousedown', e => e.preventDefault());
    container.querySelector('#mm-ce-del-row')?.addEventListener('click', () => {
      restoreSelectionAndFocus();
      const tr = getSelectedTableRow();
      if (!tr) { showToast('Klik di dalam baris tabel terlebih dahulu.', 'warning'); return; }
      const tbody = tr.closest('tbody');
      if (tbody && tbody.querySelectorAll('tr').length <= 1) { showToast('Minimal 1 baris harus tersisa di tabel.', 'warning'); return; }
      tr.remove();
      syncMasterPagesFromDom();
    });

    // Field Picker Categorized Popover
    container.querySelector('#mm-btn-all-fields-pop')?.addEventListener('click', (e) => {
      e.stopPropagation();
      const pop = container.querySelector('#mm-field-picker-pop');
      const willOpen = pop?.classList.contains('hidden');
      closeAllPopovers();
      if (willOpen && pop) {
        pop.classList.remove('hidden');
        pop.querySelector('#mm-fp-search')?.focus();
      }
    });
    container.querySelector('#mm-fp-search')?.addEventListener('input', (e) => {
      const q = e.target.value.trim();
      container.querySelectorAll('#mm-fp-body .mm-fp-cat').forEach(catEl => {
        let visibleCount = 0;
        catEl.querySelectorAll('[data-fp-label]').forEach(chip => {
          const match = !q || matchesSmartQuery(chip.dataset.fpLabel || '', q) > 0;
          chip.style.display = match ? '' : 'none';
          if (match) visibleCount++;
        });
        catEl.style.display = visibleCount > 0 ? '' : 'none';
      });
    });

    // Preview Navigation Controls
    const jumpToPreview = (idx) => {
      const total = buildRecipientUnits(getAliasedRecords(session, sheet), session.template).length;
      if (total === 0) return;
      session.previewIndex = Math.max(0, Math.min(total - 1, idx));
      renderCenterDocumentStage(sheet, validation);
    };
    container.querySelector('#mm-btn-first-preview')?.addEventListener('click', () => jumpToPreview(0));
    container.querySelector('#mm-btn-prev-preview')?.addEventListener('click', () => jumpToPreview(session.previewIndex - 1));
    container.querySelector('#mm-btn-next-preview')?.addEventListener('click', () => jumpToPreview(session.previewIndex + 1));
    container.querySelector('#mm-btn-last-preview')?.addEventListener('click', () => jumpToPreview(Number.MAX_SAFE_INTEGER));
    container.querySelector('#mm-select-preview-unit')?.addEventListener('change', (e) => jumpToPreview(Number(e.target.value) || 0));
    container.querySelector('#mm-preview-jump')?.addEventListener('change', (e) => jumpToPreview((Number(e.target.value) || 1) - 1));

    // Bottom Status Bar Zoom Controls
    const applyManualZoom = (nextPct) => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      session.zoomMode = 'manual';
      session.canvasZoom = Math.max(0.5, Math.min(1.5, nextPct / 100));
      renderCenterDocumentStage(sheet, validation);
      container.querySelector('#mm-zoom-fit-width')?.classList.remove('is-active');
      container.querySelector('#mm-zoom-fit-page')?.classList.remove('is-active');
    };
    container.querySelector('#mm-zoom-slider')?.addEventListener('input', (e) => applyManualZoom(Number(e.target.value) || 100));
    container.querySelector('#mm-zoom-out')?.addEventListener('click', () => applyManualZoom(Math.round((Number(session.canvasZoom) || 0.85) * 100) - 10));
    container.querySelector('#mm-zoom-in')?.addEventListener('click', () => applyManualZoom(Math.round((Number(session.canvasZoom) || 0.85) * 100) + 10));
    container.querySelector('#mm-zoom-pct-btn')?.addEventListener('click', () => applyManualZoom(100));
    container.querySelector('#mm-zoom-fit-width')?.addEventListener('click', () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      session.zoomMode = 'fit-width';
      renderFull();
    });
    container.querySelector('#mm-zoom-fit-page')?.addEventListener('click', () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      session.zoomMode = 'fit-page';
      renderFull();
    });

    // Right Contextual Utility Icon Rail
    container.querySelectorAll('[data-rail-insp]').forEach(btn => {
      btn.addEventListener('click', () => {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        const target = btn.dataset.railInsp;
        session.activeInspector = session.activeInspector === target ? '' : target;
        saveMailMergeUiPrefs({ activeInspector: session.activeInspector });
        renderFull();
      });
    });
    container.querySelector('#mm-insp-close')?.addEventListener('click', () => {
      if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
      session.activeInspector = '';
      saveMailMergeUiPrefs({ activeInspector: '' });
      renderFull();
    });

    // Inspector Panel Specific Bindings
    bindInspectorEvents(sheet, validation);
  };

  const bindInspectorEvents = (sheet, validation) => {
    const active = session.activeInspector;
    if (!active) return;

    if (active === 'template') {
      container.querySelector('#mm-insp-imp-wordpro')?.addEventListener('click', () => {
        try {
          importDocumentToMailMergeSession({ sourceType: 'wordpro' });
          showToast('Dokumen Word Pro aktif berhasil dimuat.', 'success');
          renderFull();
        } catch (err) { showToast(err.message || 'Buka dokumen di Word Pro terlebih dahulu.', 'warning'); }
      });
      container.querySelector('#mm-insp-imp-canvas')?.addEventListener('click', () => {
        try {
          importDocumentToMailMergeSession({ sourceType: 'canvas' });
          showToast('Dokumen Lembar Kerja aktif berhasil dimuat.', 'success');
          renderFull();
        } catch (err) { showToast(err.message || 'Isi Lembar Kerja terlebih dahulu.', 'warning'); }
      });
      container.querySelector('#mm-insp-imp-vault')?.addEventListener('click', openTemplatePickerModal);
      container.querySelector('#mm-insp-save-vault')?.addEventListener('click', openSaveTemplateModal);
      container.querySelector('#mm-insp-title')?.addEventListener('input', (e) => {
        session.template.letterTitle = e.target.value;
        session.template.sourceLabel = e.target.value;
        syncHeaderTitle('Tersimpan otomatis', 'saved');
      });
      container.querySelector('#mm-insp-hal')?.addEventListener('input', (e) => { session.template.halTemplate = e.target.value; });
      container.querySelector('#mm-insp-unit-mode')?.addEventListener('change', (e) => {
        session.template.unitMode = e.target.value;
        session.authorizedBatchKey = '';
        syncMasterCanvasSignature(session, { preserveLayout: true });
        renderFull();
      });
      const runAdaptUnit = (targetUnit) => {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        const st = store.getState();
        const adapted = adaptMailMergeSessionToUnit(session, targetUnit, {
          schoolProfile: st.schoolProfile || {},
          kopGallery: st.kopGallery || [],
          renderSignatureTableHtmlFn: renderSignatureTableHtml
        });
        session.template = adapted.template;
        session.authorizedBatchKey = '';
        showToast(`Template & kop berhasil diadaptasi ke unit ${targetUnit.toUpperCase()}.`, 'success');
        renderFull();
      };
      container.querySelector('#mm-btn-adapt-smk')?.addEventListener('click', () => runAdaptUnit('smk'));
      container.querySelector('#mm-btn-adapt-smp')?.addEventListener('click', () => runAdaptUnit('smp'));
      container.querySelectorAll('[data-insp-preset]').forEach(btn => {
        btn.addEventListener('click', () => {
          const base = MAIL_MERGE_PRESETS[btn.dataset.inspPreset];
          if (!base) return;
          const next = cloneMailMergeTemplate(base);
          next.pageSetup = normalizeTemplatePageSetup(session.template.pageSetup, store.getLetterOptions?.() || {});
          next.paperSize = next.pageSetup.paperSize;
          next.signatureConfig = normalizeSignatureConfig(session.template.signatureConfig);
          next.masterMode = 'structured';
          session.template = next;
          materializeStructuredPresetToCanvas(session);
          session.fieldMappings = syncFieldMappings([], session.template, sheet.headers || []);
          session.authorizedBatchKey = '';
          showToast(`Preset "${next.name}" diterapkan.`, 'success');
          renderFull();
        });
      });
    } else if (active === 'field') {
      container.querySelector('#mm-insp-automap')?.addEventListener('click', () => {
        session.fieldMappings = autoMapAllFields(session.fieldMappings, sheet.headers || []);
        showToast('Seluruh variabel dicocokkan otomatis ke kolom Excel.', 'success');
        renderFull();
      });
      container.querySelector('#mm-insp-aimap')?.addEventListener('click', runAiMapPlaceholders);
      container.querySelector('#mm-insp-resetmap')?.addEventListener('click', () => {
        session.fieldMappings = syncFieldMappings([], session.template, sheet.headers || []);
        showToast('Pemetaan field dikembalikan ke kondisi awal.', 'info');
        renderFull();
      });
      container.querySelector('#mm-btn-add-field')?.addEventListener('click', () => {
        const inp = container.querySelector('#mm-new-field-name');
        const raw = (inp?.value || '').trim().replace(/[{}\[\]]/g, '').trim();
        if (!raw) { showToast('Masukkan nama variabel baru.', 'warning'); return; }
        if (!session.fieldMappings.some(m => m.placeholder.toUpperCase() === raw.toUpperCase())) {
          session.fieldMappings.unshift({ placeholder: raw, column: '', custom: true });
        }
        showToast(`Field {{${raw}}} ditambahkan. Hubungkan ke kolom Excel lalu klik untuk menyisipkan.`, 'success');
        renderFull();
      });
      container.querySelectorAll('.mm-del-field-btn').forEach(btn => {
        btn.addEventListener('click', () => {
          const ph = btn.dataset.delPh;
          session.fieldMappings = session.fieldMappings.filter(m => m.placeholder !== ph);
          renderFull();
        });
      });
      const fSearch = container.querySelector('#mm-insp-field-search');
      fSearch?.addEventListener('input', (e) => {
        session.fieldSearchQuery = e.target.value;
        const pos = e.target.selectionStart || 0;
        renderFull();
        const nextInp = container.querySelector('#mm-insp-field-search');
        if (nextInp) { nextInp.focus(); nextInp.setSelectionRange(pos, pos); }
      });
    } else if (active === 'page') {
      const updatePageSetup = (patch) => {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        session.template.pageSetup = normalizeTemplatePageSetup({ ...session.template.pageSetup, ...patch }, store.getLetterOptions?.() || {});
        session.template.paperSize = session.template.pageSetup.paperSize;
        renderFull();
      };
      container.querySelector('#mm-pg-paper')?.addEventListener('change', e => updatePageSetup({ paperSize: e.target.value }));
      container.querySelector('#mm-pg-orient')?.addEventListener('change', e => updatePageSetup({ orientation: e.target.value }));
      container.querySelector('#mm-pg-show-kop')?.addEventListener('change', e => updatePageSetup({ showKop: e.target.checked }));
      const bindMargin = (id, key) => {
        container.querySelector(id)?.addEventListener('change', (e) => {
          const val = Math.max(0.5, Math.min(6, Number(e.target.value) || 2));
          updatePageSetup({ margins: { ...(session.template.pageSetup?.margins || {}), [key]: val } });
        });
      };
      bindMargin('#mm-pg-mt', 'top');
      bindMargin('#mm-pg-mb', 'bottom');
      bindMargin('#mm-pg-ml', 'left');
      bindMargin('#mm-pg-mr', 'right');
      container.querySelectorAll('[data-margin-preset]').forEach(btn => {
        btn.addEventListener('click', () => {
          const [top, bottom, left, right] = btn.dataset.marginPreset.split(',').map(Number);
          updatePageSetup({ margins: { top, bottom, left, right } });
        });
      });
      container.querySelector('#mm-pg-add-page')?.addEventListener('click', () => {
        syncMasterPagesFromDom();
        session.template.masterPages.push({ id: `mm-page-${Date.now()}`, html: '<p><br></p>' });
        renderFull();
      });
      container.querySelector('#mm-pg-insert-break')?.addEventListener('click', () => {
        syncMasterPagesFromDom();
        session.template.masterPages.push({ id: `mm-page-${Date.now()}`, html: '<p><br></p>' });
        showToast('Halaman baru ditambahkan pada template.', 'success');
        renderFull();
      });
    } else if (active === 'layout') {
      const cfg = session.template.tableConfig || (session.template.tableConfig = {});
      container.querySelector('#mm-tbl-insert-marker')?.addEventListener('click', () => insertTokenAtCursor('[[TABEL_MAIL_MERGE]]'));
      container.querySelectorAll('[data-tbl-mode]').forEach(btn => {
        btn.addEventListener('click', () => {
          const nextMode = btn.dataset.tblMode;
          cfg.mode = nextMode;
          if (nextMode === 'columns_grid' && (!cfg.columns || cfg.columns.length === 0)) {
            cfg.columns = (sheet.headers || []).slice(0, 4).map(h => ({
              header: h.replace(/_/g, ' '), field: h, valueTemplate: `{{${h}}}`,
              format: /spp|uang|biaya|total|tagihan|nominal/i.test(h) ? 'currency' : 'text',
              align: /spp|uang|biaya|total|tagihan|nominal/i.test(h) ? 'right' : 'left'
            }));
          }
          if (nextMode === 'identity_kv' && (!cfg.identityRows || cfg.identityRows.length === 0)) {
            cfg.identityRows = (sheet.headers || []).slice(0, 6).map(h => ({
              label: h.replace(/_/g, ' '), valueTemplate: `{{${h}}}`,
              format: /spp|uang|biaya|total|tagihan|nominal/i.test(h) ? 'currency' : 'text'
            }));
          }
          if (nextMode === 'breakdown_rows' && (!cfg.breakdownItems || cfg.breakdownItems.length === 0)) {
            cfg.breakdownItems = (sheet.headers || []).slice(0, 3).map(h => ({
              label: h.replace(/_/g, ' '), field: h,
              format: /spp|uang|biaya|total|tagihan|nominal/i.test(h) ? 'currency' : 'text', note: ''
            }));
          }
          renderFull();
        });
      });
      container.querySelector('#mm-tbl-recipient')?.addEventListener('change', e => { session.template.recipientField = e.target.value; renderFull(); });
      container.querySelector('#mm-tbl-groupby')?.addEventListener('change', e => {
        session.template.groupByField = e.target.value;
        cfg.sourceMode = e.target.value ? 'grouped_rows' : 'columns';
        session.previewIndex = 0;
        renderFull();
      });
      container.querySelector('#mm-tbl-border')?.addEventListener('change', e => { cfg.borderStyle = e.target.value; renderCenterDocumentStage(sheet, validation); });
      container.querySelector('#mm-tbl-total-field')?.addEventListener('change', e => { cfg.totalField = e.target.value; renderCenterDocumentStage(sheet, validation); });
      container.querySelector('#mm-chk-total-row')?.addEventListener('change', e => { cfg.showTotalRow = e.target.checked; renderFull(); });
      container.querySelector('#mm-chk-skip-zero')?.addEventListener('change', e => { cfg.skipZeroOrEmpty = e.target.checked; renderCenterDocumentStage(sheet, validation); });
      container.querySelector('#mm-tbl-total-label')?.addEventListener('input', e => { cfg.totalLabel = e.target.value; });

      container.querySelector('#mm-btn-add-breakdown')?.addEventListener('click', () => {
        cfg.breakdownItems = cfg.breakdownItems || [];
        cfg.breakdownItems.push({ label: 'Item Biaya Baru', field: sheet.headers[0] || '', format: 'currency', note: '' });
        renderFull();
      });
      container.querySelectorAll('[data-bk-idx]').forEach(rowEl => {
        const idx = Number(rowEl.dataset.bkIdx);
        const list = cfg.breakdownItems;
        rowEl.querySelector('.mm-bk-label')?.addEventListener('input', e => { list[idx].label = e.target.value; });
        rowEl.querySelector('.mm-bk-field')?.addEventListener('change', e => { list[idx].field = e.target.value; });
        rowEl.querySelector('.mm-bk-format')?.addEventListener('change', e => { list[idx].format = e.target.value; });
        rowEl.querySelector('.mm-bk-up')?.addEventListener('click', () => { if (idx > 0) { [list[idx - 1], list[idx]] = [list[idx], list[idx - 1]]; renderFull(); } });
        rowEl.querySelector('.mm-bk-down')?.addEventListener('click', () => { if (idx < list.length - 1) { [list[idx], list[idx + 1]] = [list[idx + 1], list[idx]]; renderFull(); } });
        rowEl.querySelector('.mm-bk-del')?.addEventListener('click', () => { list.splice(idx, 1); renderFull(); });
      });

      container.querySelector('#mm-btn-add-col')?.addEventListener('click', () => {
        cfg.columns = cfg.columns || [];
        const col = sheet.headers[0] || 'Kolom';
        cfg.columns.push({ header: col.replace(/_/g, ' '), field: col, valueTemplate: `{{${col}}}`, format: 'text', align: 'left' });
        renderFull();
      });
      container.querySelectorAll('[data-col-idx]').forEach(rowEl => {
        const idx = Number(rowEl.dataset.colIdx);
        const list = cfg.columns;
        rowEl.querySelector('.mm-cg-header')?.addEventListener('input', e => { list[idx].header = e.target.value; });
        rowEl.querySelector('.mm-cg-tpl')?.addEventListener('input', e => { list[idx].valueTemplate = e.target.value; });
        rowEl.querySelector('.mm-cg-format')?.addEventListener('change', e => { list[idx].format = e.target.value; });
        rowEl.querySelector('.mm-cg-align')?.addEventListener('change', e => { list[idx].align = e.target.value; });
        rowEl.querySelector('.mm-cg-up')?.addEventListener('click', () => { if (idx > 0) { [list[idx - 1], list[idx]] = [list[idx], list[idx - 1]]; renderFull(); } });
        rowEl.querySelector('.mm-cg-down')?.addEventListener('click', () => { if (idx < list.length - 1) { [list[idx], list[idx + 1]] = [list[idx + 1], list[idx]]; renderFull(); } });
        rowEl.querySelector('.mm-cg-del')?.addEventListener('click', () => { list.splice(idx, 1); renderFull(); });
      });

      container.querySelector('#mm-btn-add-kv')?.addEventListener('click', () => {
        cfg.identityRows = cfg.identityRows || [];
        cfg.identityRows.push({ label: 'Keterangan', valueTemplate: '-', format: 'text' });
        renderFull();
      });
      container.querySelectorAll('[data-kv-idx]').forEach(rowEl => {
        const idx = Number(rowEl.dataset.kvIdx);
        const list = cfg.identityRows;
        rowEl.querySelector('.mm-kv-label')?.addEventListener('input', e => { list[idx].label = e.target.value; });
        rowEl.querySelector('.mm-kv-val')?.addEventListener('input', e => { list[idx].valueTemplate = e.target.value; });
        rowEl.querySelector('.mm-kv-fmt')?.addEventListener('change', e => { list[idx].format = e.target.value; });
        rowEl.querySelector('.mm-kv-up')?.addEventListener('click', () => { if (idx > 0) { [list[idx - 1], list[idx]] = [list[idx], list[idx - 1]]; renderFull(); } });
        rowEl.querySelector('.mm-kv-down')?.addEventListener('click', () => { if (idx < list.length - 1) { [list[idx], list[idx + 1]] = [list[idx + 1], list[idx]]; renderFull(); } });
        rowEl.querySelector('.mm-kv-del')?.addEventListener('click', () => { list.splice(idx, 1); renderFull(); });
      });
    } else if (active === 'numbering') {
      container.querySelector('#mm-num-code')?.addEventListener('change', (e) => {
        session.template.kodeJenisSurat = e.target.value;
        session.authorizedBatchKey = '';
        renderFull();
      });
      container.querySelector('#mm-num-start')?.addEventListener('change', (e) => {
        session.startSequence = Math.max(1, Number(e.target.value) || 1);
        session.authorizedBatchKey = '';
        renderFull();
      });
      container.querySelector('#mm-num-date')?.addEventListener('change', (e) => {
        session.letterDateText = e.target.value;
        session.authorizedBatchKey = '';
        syncMasterCanvasSignature(session, { preserveLayout: true });
        renderFull();
      });
      container.querySelector('#mm-btn-open-numbering-settings')?.addEventListener('click', () => {
        if (typeof onNavigateTab === 'function') onNavigateTab('school');
        else document.querySelector('.nav-tab[data-tab="school"]')?.click();
      });
    } else if (active === 'signature') {
      const ensureSig = () => {
        session.template.signatureConfig = normalizeSignatureConfig(session.template.signatureConfig);
        return session.template.signatureConfig;
      };
      container.querySelector('#mm-insp-sahkan')?.addEventListener('click', runAuthorizeBatch);
      container.querySelector('#mm-sig-show-right')?.addEventListener('change', (e) => {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        ensureSig().showRightKepsekSig = e.target.checked;
        session.authorizedBatchKey = '';
        syncMasterCanvasSignature(session, { preserveLayout: true });
        renderFull();
      });
      container.querySelector('#mm-sig-signer-role')?.addEventListener('change', (e) => {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        session.template.signerRole = e.target.value;
        session.authorizedBatchKey = '';
        syncMasterCanvasSignature(session, { preserveLayout: true });
        renderFull();
      });
      container.querySelector('#mm-quick-right-mode')?.addEventListener('change', (e) => {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        ensureSig().rightQrMode = e.target.value;
        session.authorizedBatchKey = '';
        syncMasterCanvasSignature(session, { preserveLayout: true });
        renderFull();
      });
      container.querySelector('#mm-quick-left-admin-toggle')?.addEventListener('change', (e) => {
        if (session.rightViewMode === 'canvas') syncMasterPagesFromDom();
        ensureSig().showLeftAdminSig = e.target.checked;
        syncMasterCanvasSignature(session, { preserveLayout: true });
        renderFull();
      });
      container.querySelector('#mm-sig-left-role')?.addEventListener('change', (e) => {
        ensureSig().leftTitle = e.target.value;
        syncMasterCanvasSignature(session, { preserveLayout: true });
        renderCenterDocumentStage(sheet, validation);
      });
      container.querySelector('#mm-sig-left-name')?.addEventListener('change', (e) => {
        const cfg = ensureSig();
        cfg.leftName = e.target.value;
        cfg.leftNameCustom = true;
        syncMasterCanvasSignature(session, { preserveLayout: true });
        renderCenterDocumentStage(sheet, validation);
      });

      const wireSlider = (selId, valId, key, suffix) => {
        container.querySelector(selId)?.addEventListener('input', (e) => {
          const val = Number(e.target.value);
          ensureSig()[key] = val;
          const vEl = container.querySelector(valId);
          if (vEl) vEl.textContent = `${val}${suffix}`;
          syncMasterCanvasSignature(session, { preserveLayout: true });
          renderCenterDocumentStage(sheet, validation);
        });
      };
      wireSlider('#mm-range-sig-gap', '#mm-val-gap', 'sigGapPct', '%');
      wireSlider('#mm-range-qr-size', '#mm-val-qr', 'qrSizeCm', ' cm');
      wireSlider('#mm-range-admin-img', '#mm-val-admin-img', 'adminSigWidthCm', ' cm');
      wireSlider('#mm-range-kepsek-img', '#mm-val-kepsek-img', 'kepsekSigWidthCm', ' cm');

      container.querySelector('#mm-btn-reset-sig-layout')?.addEventListener('click', () => {
        const cfg = ensureSig();
        Object.assign(cfg, {
          sigGapPct: 18, leftColPct: 38, qrSizeCm: 2.4, sigImgWidthCm: 3.1,
          adminSigWidthCm: 3.1, kepsekSigWidthCm: 3.1,
          adminWrapMode: 'in_line', adminOffsetXCm: 0, adminOffsetYCm: 0,
          kepsekWrapMode: 'in_line', kepsekOffsetXCm: 0, kepsekOffsetYCm: 0,
          qrWrapMode: 'in_line', qrOffsetXCm: 0, qrOffsetYCm: 0,
          leftNameCustom: false
        });
        syncMasterCanvasSignature(session, { preserveLayout: false });
        showToast('Tata letak TTD & QR dikembalikan ke posisi standar.', 'success');
        renderFull();
      });
      container.querySelector('#mm-btn-goto-school')?.addEventListener('click', () => {
        if (typeof onNavigateTab === 'function') onNavigateTab('school');
        else document.querySelector('.nav-tab[data-tab="school"]')?.click();
      });
    } else if (active === 'ai') {
      container.querySelector('#mm-ai-goal')?.addEventListener('input', (e) => { session.aiPrompt = e.target.value; });
      container.querySelector('#mm-insp-ai-map')?.addEventListener('click', runAiMapPlaceholders);
      container.querySelector('#mm-insp-ai-analyze')?.addEventListener('click', runAiAnalyzeExcel);
      container.querySelector('#mm-ai-discard-preview')?.addEventListener('click', () => {
        session.pendingAiPreview = null;
        renderFull();
      });
      container.querySelector('#mm-ai-apply-preview')?.addEventListener('click', () => {
        const prev = session.pendingAiPreview;
        if (!prev) return;
        if (prev.type === 'canvas_map') {
          session.template.masterPages = prev.pages;
          if (prev.recipientField) session.template.recipientField = prev.recipientField;
          if (prev.groupByField !== undefined) session.template.groupByField = prev.groupByField;
          if (prev.tableConfig) session.template.tableConfig = prev.tableConfig;
          syncMasterCanvasSignature(session, { preserveLayout: true });
        } else if (prev.type === 'full_template' && prev.template) {
          prev.template.pageSetup = normalizeTemplatePageSetup(session.template.pageSetup, store.getLetterOptions?.() || {});
          prev.template.paperSize = prev.template.pageSetup.paperSize;
          session.template = prev.template;
          materializeStructuredPresetToCanvas(session);
        }
        session.aiAnalysisNote = prev.note;
        session.pendingAiPreview = null;
        session.fieldMappings = syncFieldMappings(session.fieldMappings, session.template, sheet.headers || []);
        session.previewIndex = 0;
        // Langsung tampilkan Pratinjau Hasil agar pengguna bisa mengecek hasil pemetaan tiap siswa
        session.rightViewMode = 'preview';
        showToast('Pemetaan AI diterapkan langsung ke tabel & membuka Pratinjau Hasil.', 'success');
        renderFull();
      });
    } else if (active === 'settings') {
      container.querySelector('#mm-set-rulers')?.addEventListener('change', (e) => {
        session.showRulers = e.target.checked;
        saveMailMergeUiPrefs({ showRulers: session.showRulers });
        renderFull();
      });
      container.querySelector('#mm-set-hide-zero')?.addEventListener('change', (e) => {
        session.template.hideZeroTableRows = e.target.checked;
        renderCenterDocumentStage(sheet, validation);
      });
      container.querySelector('#mm-set-pattern')?.addEventListener('input', (e) => {
        session.filenamePattern = e.target.value;
        saveMailMergeUiPrefs({ filenamePattern: session.filenamePattern });
      });
      container.querySelector('#mm-set-reset-layout')?.addEventListener('click', () => {
        resetMailMergeUiPrefs();
        session.activeInspector = '';
        session.ribbonCollapsed = false;
        session.showRulers = true;
        session.focusMode = false;
        showToast('Tata letak panel Mail Merge dikembalikan ke standar.', 'success');
        renderFull();
      });
      container.querySelector('#mm-set-goto-school')?.addEventListener('click', () => {
        if (typeof onNavigateTab === 'function') onNavigateTab('school');
        else document.querySelector('.nav-tab[data-tab="school"]')?.click();
      });
      container.querySelector('#mm-set-goto-outgoing')?.addEventListener('click', () => {
        if (typeof onNavigateTab === 'function') onNavigateTab('outgoing');
        else document.querySelector('.nav-tab[data-tab="outgoing"]')?.click();
      });
    }
  };

  renderFull();

  // Muat daftar Rombel SIMDIK secara asinkron di latar belakang bila sudah login
  if (session.simdikRombels === null && getStoredAuthToken()) {
    session.simdikRombels = [];
    fetchSimdikRombelsCloud({ activeOnly: 'true' }).then((res) => {
      if (res?.ok && Array.isArray(res.rombels)) {
        session.simdikRombels = res.rombels;
      }
    }).catch(() => {});
  }
}
